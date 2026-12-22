#requires -Version 5.1
<#
Move individually verified, positively journalled copies to the default Deleted Items of the SAME store.
No permanent deletion, no folder deletion, no automatic emptying, no modification of source journals.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string[]]$JournalPaths,
    [Parameter(Mandatory=$true)][string]$PlanPath,
    [string]$EquivalentReportPath,
    [string[]]$ProtectedJournalPaths,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [ValidateRange(0,2147483647)][int]$MaxMoves=10,
    [switch]$PassThru
)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'Interaction.ps1')
. (Join-Path $PSScriptRoot 'OutlookSnapshot.ps1')
. (Join-Path $PSScriptRoot 'CleanupCore.ps1')
. (Join-Path $PSScriptRoot 'OutlookMoveRecovery.ps1')
. (Join-Path $PSScriptRoot 'OutlookRelocationAudit.ps1')
. (Join-Path $PSScriptRoot 'FinalizationCore.ps1')
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }

. (Join-Path $PSScriptRoot 'OutlookCleanupScope.ps1')

# Keep the Outlook table alive while resolving its native IDs. Only the exact
# canonical identity and parent recorded in the journal/locator are accepted.
function Get-CleanupTableItem($Namespace,$Reference,[string]$FolderID,$Tables) {
    $key=Get-CleanupIdentityKey $Reference.StoreID $FolderID
    if (-not $Tables.ContainsKey($key)) {
        $folder=$null; $table=$null; $columns=$null; $column=$null; $items=$null; $success=$false
        try {
            $folder=Get-ExactFolder $Namespace $FolderID $Reference.StoreID $Reference.Folder
            $items=$folder.Items
            $count=[int]$items.Count
            $table=$folder.GetTable('',0)
            $columns=$table.Columns; [void]$columns.RemoveAll(); $column=$columns.Add('EntryID')
            if ([int]$columns.Count -ne 1 -or [int]$table.GetRowCount() -ne $count) { throw 'Количество строк таблицы Outlook не совпало.' }
            $rawIDs=@()
            if ($count -gt 0) { $rawIDs=@(Convert-EntryIDTableArray ($table.GetArray($count)) $count) }
            $map=[System.Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
            $ambiguous=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            $n=0; $unresolved=0
            Write-Host "Читаем актуальные ID: $($Reference.Folder), $count элементов..." -ForegroundColor Cyan
            foreach ($raw in $rawIDs) {
                $obj=$null; $parent=$null; $n++
                try {
                    $obj=$Namespace.GetItemFromID($raw,$Reference.StoreID)
                    if ($null -eq $obj) { throw 'No item.' }
                    $parent=$obj.Parent
                    $id=[string]$obj.EntryID
                    if (-not $id -or [string]$parent.EntryID -cne $FolderID -or [string]$parent.StoreID -cne $Reference.StoreID -or [string]$parent.FolderPath -cne $Reference.Folder) { throw 'Wrong item or folder.' }
                    if ($ambiguous.Contains($id)) { continue }
                    if ($map.ContainsKey($id)) { [void]$map.Remove($id); [void]$ambiguous.Add($id) }
                    else { $map.Add($id,$raw) }
                } catch { $unresolved++ } finally { Release-Com $parent; Release-Com $obj }
                if ($n % 500 -eq 0) { Write-Host "  ID: $n / $count" -ForegroundColor Cyan }
            }
            if ([int]$table.GetRowCount() -ne $count -or [int]$items.Count -ne $count) { throw 'Папка изменилась во время чтения таблицы.' }
            Write-Host "  ID подтверждены: $($map.Count); не разрешены: $unresolved; неоднозначны: $($ambiguous.Count)." -ForegroundColor Cyan
            $Tables.Add($key,[pscustomobject]@{ Folder=$folder; Table=$table; Map=$map; Path=$Reference.Folder })
            $success=$true
        } finally {
            Release-Com $column; Release-Com $columns; Release-Com $items
            if (-not $success) { Release-Com $table; Release-Com $folder }
        }
    }
    $index=$Tables[$key]
    if ($index.Path -cne $Reference.Folder -or -not $index.Map.ContainsKey([string]$Reference.EntryID)) { throw 'Точный ID не подтверждён актуальной таблицей Outlook.' }
    $live=$null; $parent=$null; $owned=$false
    try {
        $live=$Namespace.GetItemFromID($index.Map[[string]$Reference.EntryID],$Reference.StoreID)
        if ($null -eq $live -or [string]$live.EntryID -cne $Reference.EntryID) { throw 'Табличный ID больше не соответствует письму.' }
        $parent=$live.Parent
        if ([string]$parent.EntryID -cne $FolderID -or [string]$parent.StoreID -cne $Reference.StoreID -or [string]$parent.FolderPath -cne $Reference.Folder) { throw 'Табличный ID больше не соответствует папке.' }
        $owned=$true
        return $live
    } finally { Release-Com $parent; if (-not $owned) { Release-Com $live } }
}
# A failed attachment read may be caused by the provider's permanent-ID view.
# Retry READ ONLY via a live table; never retry the Move, never skip SHA-256.
function Get-CleanupSnapshot($Namespace,[ref]$Item,$Reference,[string]$FolderID,[string]$SnapshotDirectory,$Tables,$PreferTable,[switch]$AllowQuarantine) {
    $key=Get-CleanupIdentityKey $Reference.StoreID $FolderID
    $useTable=$PreferTable.Contains($key)
    for ($attempt=0; $attempt -lt 2; $attempt++) {
        if ($useTable) {
            Release-Com $Item.Value; $Item.Value=$null
            try { $Item.Value=Get-CleanupTableItem $Namespace $Reference $FolderID $Tables }
            catch { throw "ATTACHMENT_TABLE: $($_.Exception.Message)" }
        }
        try {
            return Get-Snapshot $Item.Value $Reference -TempDirectory $SnapshotDirectory -AllowQuarantine:$AllowQuarantine
        } catch {
            if ($useTable -or $_.Exception.Message -notlike 'ATTACHMENT_SAVE:*') { throw }
            [void]$PreferTable.Add($key)
            $useTable=$true
            Write-Host 'Outlook не сохранил вложение через сохранённый ID. Проверяем тот же ID через актуальную таблицу (без переноса)...' -ForegroundColor Yellow
        }
    }
    throw 'Не удалось прочитать письмо.'
}
# Check the actual folder of each lookup before accepting it. A saved ID can
# resolve successfully yet be in Trash/quarantine, especially after mail moves.
# Such an item is never a keeper; try a safe locator instead.
function Get-CleanupKeeperCandidate($Namespace,$PlanRow,$JournalRow,$Scope,$LocatorMap,[switch]$ReturnOriginalTrash) {
    if ($ReturnOriginalTrash -and -not (Test-CleanupTrashReturn $PlanRow $JournalRow $Scope)) {
        throw 'Исторический возврат в исходную корзину не подтверждён.'
    }
    $reasons=[System.Collections.Generic.List[string]]::new()
    $probes=@(Get-CleanupKeeperProbes $PlanRow $JournalRow $Scope $LocatorMap)
    if ($ReturnOriginalTrash) { $probes=@($probes | Where-Object { $_.Source -ceq 'Direct' }) }
    foreach ($probe in $probes) {
        $keeper=$null; $parent=$null; $pa=$null; $owned=$false
        try {
            $keeper=$Namespace.GetItemFromID($probe.EntryID,$PlanRow.StoreID)
            if ($null -eq $keeper -or [string]$keeper.EntryID -cne $probe.EntryID) { throw 'Точный ID оригинала недоступен.' }
            $parent=$keeper.Parent
            $path=[string]$parent.FolderPath; $folderID=[string]$parent.EntryID; $id=[string]$keeper.EntryID
            if ($ReturnOriginalTrash) {
                if ($id -cne $PlanRow.KeepEntryID -or $id -ceq $JournalRow.NewEntryID -or
                    [string]$parent.StoreID -cne $Scope.StoreID -or $folderID -cne $Scope.DestinationID -or $path -cne $Scope.DestinationPath) {
                    throw 'Точный оригинал не подтверждён в исходной корзине.'
                }
            } elseif ($id -ceq $JournalRow.NewEntryID -or -not (Test-CleanupKeeperFolder $path $folderID ([string]$parent.StoreID) $Scope)) {
                throw "Оригинал в исключённой или неподходящей папке: $path"
            }
            if ($probe.Source -ceq 'Equivalent' -and ($path -cne $probe.Folder -or $folderID -cne $probe.FolderID)) {
                throw "Эквивалент изменил папку: $path"
            }
            $pa=$parent.PropertyAccessor
            if ([int]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x36010003') -ne 1) { throw 'Папка оригинала не подтверждена как физическая.' }
            $ref=[pscustomobject]@{ EntryID=$id; StoreID=$PlanRow.StoreID; Folder=$path; MessageID=$PlanRow.MessageID }
            $owned=$true
            return [pscustomobject]@{ Item=$keeper; Reference=$ref; FolderID=$folderID; Source=$probe.Source }
        } catch { $reasons.Add("$($probe.Source): $($_.Exception.Message)") }
        finally { Release-Com $pa; Release-Com $parent; if (-not $owned) { Release-Com $keeper } }
    }
    throw "KEEPER_LOOKUP: подходящий оригинал не подтверждён. $($reasons -join ' | ')"
}
function Get-LiveCleanupKeeper($Namespace,$PlanRow,$JournalRow,$Scope,$LocatorMap,[string]$SnapshotDirectory,$Tables,$PreferTable,[switch]$ReturnOriginalTrash) {
    $keeper=$null
    try {
        $candidate=Get-CleanupKeeperCandidate $Namespace $PlanRow $JournalRow $Scope $LocatorMap -ReturnOriginalTrash:$ReturnOriginalTrash
        $keeper=$candidate.Item
        $ref=$candidate.Reference; $folderID=$candidate.FolderID
        $snapshot=Get-CleanupSnapshot $Namespace ([ref]$keeper) $ref $folderID $SnapshotDirectory $Tables $PreferTable
        if ($snapshot.FolderID -cne $folderID -or $snapshot.Fingerprint -cne $PlanRow.Fingerprint) { throw 'Отпечаток сохраняемого письма изменился.' }
        return $snapshot
    } finally { Release-Com $keeper }
}

$mutex=$null; $locked=$false; $inputLocks=[System.Collections.Generic.List[object]]::new()
$scopes=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
$outlook=$null; $ns=$null; $tempDir=$null; $moved=0; $skipped=0; $protected=0; $previous=0
$tables=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
$preferTable=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
$consecutiveAttachmentErrors=0; $attachmentErrors=0; $halted=$false; $trashReturned=0; $trashDeclined=0
function New-CleanupOutcome([string]$State) {
    if ($PassThru) { return [pscustomobject]@{ State=$State; Moved=$moved; Skipped=$skipped } }
}
try {
    $mutex=[Threading.Mutex]::new($false,'Local\OutlookDuplicateAuditor.Cleanup')
    try { $locked=$mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $locked=$true; throw 'Предыдущая очистка была прервана. Сначала проверьте её журнал.' }
    if (-not $locked) { throw 'Другой процесс очистки уже запущен.' }
    $PlanPath=(Resolve-Path -LiteralPath $PlanPath).ProviderPath
    $inputLocks.Add([IO.File]::Open($PlanPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
    $plan=@(Read-VerifiedMovePlan -Path $PlanPath)
    $allRows=[System.Collections.Generic.List[object]]::new()
    $pending=[System.Collections.Generic.List[object]]::new()
    $records=[System.Collections.Generic.List[object]]::new()
    $journals=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $destinations=[System.Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    $targetIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($path in $JournalPaths) {
        $full=(Resolve-Path -LiteralPath $path).ProviderPath
        if (-not $journals.Add($full)) { throw 'Журнал выбран дважды.' }
        $inputLocks.Add([IO.File]::Open($full,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        $j=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
        $finalization=Read-FinalizationState $full $j
        if ($null -ne $finalization.Pending) { throw "Незавершённое завершение карантина: $($finalization.Path). Очистка остановлена." }
        foreach ($r in @(@($j.Completed)+@($j.CopyOnly)+@($j.Pending))) {
            $destKey=Get-CleanupIdentityKey $r.StoreID $r.QuarantineFolderID
            if ($destinations.ContainsKey($destKey) -and $destinations[$destKey] -cne $full) { throw 'Один карантин описан несколькими журналами.' }
            $destinations[$destKey]=$full
            $allRows.Add($r)
        }
        foreach ($r in $j.Pending) { $pending.Add($r) }
        $known=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($r in $j.Completed) {
            $key=Get-CleanupIdentityKey $r.StoreID $r.NewEntryID
            if (-not $targetIDs.Add($key)) { throw 'Повторяющийся ID карантина в журналах.' }
            $known.Add($key,$r)
        }
        $ledgerPath=$full+'.cleanup.csv'
        $ledger=Read-CleanupLedger -Path $ledgerPath -Known $known -SourceJournal $full
        if ($ledger.Pending) { throw "Незавершённая предыдущая очистка: $ledgerPath. Не повторяйте её без ручной проверки." }
        foreach ($r in $j.Completed) {
            $key=Get-CleanupIdentityKey $r.StoreID $r.NewEntryID
            $records.Add([pscustomobject]@{ Row=$r; Journal=$full; Ledger=$ledgerPath; PreviouslyAttempted=$ledger.Attempted.Contains($key) })
        }
    }
    # Pending identities in independent plans have no comparable Group number.
    # Hold the original journals open read-only until cleanup has finished.
    $externalPending=[System.Collections.Generic.List[object]]::new()
    foreach ($path in $ProtectedJournalPaths) {
        $full=(Resolve-Path -LiteralPath $path).ProviderPath
        if ($journals.Contains($full)) { continue }
        $inputLocks.Add([IO.File]::Open($full,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        $other=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
        foreach ($r in $other.Pending) { $externalPending.Add($r) }
    }
    $partition=Get-CrossRunPlanPartition -Plan $plan -Pending ($externalPending.ToArray())
    $deferredKeys=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $partition.Deferred) { [void]$deferredKeys.Add((Get-CleanupIdentityKey $p.StoreID $p.EntryID)) }
    $bindings=@(Get-QuarantineVerificationBindings -PlanRows $plan -MovedRows @($records | ForEach-Object { $_.Row }))
    $bound=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($b in $bindings) { $bound.Add((Get-CleanupIdentityKey $b.JournalRow.StoreID $b.JournalRow.NewEntryID),$b.PlanRow) }
    $eligible=[System.Collections.Generic.List[object]]::new()
    $protectedRows=[System.Collections.Generic.List[object]]::new()
    foreach ($e in $records) {
        if ($e.PreviouslyAttempted) { $previous++; continue }
        $p=$bound[(Get-CleanupIdentityKey $e.Row.StoreID $e.Row.NewEntryID)]
        if ($deferredKeys.Contains((Get-CleanupIdentityKey $p.StoreID $p.EntryID)) -or (Test-CleanupProtectedPlanRow $p ($pending.ToArray()))) {
            $protected++; $protectedRows.Add($p); continue
        }
        # The current quarantine ID could also belong to a prior pending move.
        if (Test-CrossRunProtectedRow ([pscustomobject]@{ StoreID=$e.Row.StoreID; MessageID=$e.Row.MessageID; EntryID=$e.Row.NewEntryID; KeepEntryID=$p.KeepEntryID }) ($externalPending.ToArray())) {
            $protected++; $protectedRows.Add($p); continue
        }
        $eligible.Add($e)
    }
    $locators=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($EquivalentReportPath) {
        $EquivalentReportPath=(Resolve-Path -LiteralPath $EquivalentReportPath).ProviderPath
        $inputLocks.Add([IO.File]::Open($EquivalentReportPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        foreach ($loc in @(Import-Csv -LiteralPath $EquivalentReportPath -Delimiter ';' -Encoding UTF8)) {
            if ($loc.State -cne 'EquivalentFound' -or -not $loc.FoundEntryID -or -not $loc.FoundFolderID -or -not $loc.FoundFolder) { continue }
            $key=Get-CleanupIdentityKey $loc.StoreID $loc.QuarantineEntryID
            if (-not $locators.ContainsKey($key)) { $locators.Add($key,[System.Collections.Generic.List[object]]::new()) }
            $locators[$key].Add($loc)
        }
    }
    if ($protected) {
        New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
        $protectedRows | Select-Object Group,StoreID,EntryID,KeepEntryID,MessageID,@{N='Reason';E={'PendingGroup'}} |
            Export-Csv -LiteralPath (Join-Path $OutputDirectory 'protected-excluded.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        Write-Warning "Отложено копий, связанных с незавершёнными операциями: $protected."
    }
    if (-not $eligible.Count) { Write-Host 'Нет подходящих записей для очистки.'; return (New-CleanupOutcome 'NoEligible') }
    $cap=if ($MaxMoves -eq 0) { $eligible.Count } else { [Math]::Min($MaxMoves,$eligible.Count) }
    $outlook=New-Object -ComObject Outlook.Application
    $ns=$outlook.GetNamespace('MAPI')
    foreach ($e in $eligible) {
        $storeID=$e.Row.StoreID
        if (-not $scopes.ContainsKey($storeID)) {
            $scope=New-CleanupStoreScope $ns $storeID ($allRows.ToArray())
            $scopes.Add($storeID,$scope)
            Write-Host "Назначение: $($scope.DestinationPath)" -ForegroundColor Cyan
        }
    }
    $trashKeys=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($e in $eligible) {
        $r=$e.Row; $key=Get-CleanupIdentityKey $r.StoreID $r.NewEntryID
        if (Test-CleanupTrashReturn $bound[$key] $r $scopes[$r.StoreID]) { [void]$trashKeys.Add($key) }
    }
    Write-Host "Учтённых Moved: $($records.Count); ранее обработанных: $previous; исключено из-за незавершённых групп: $protected."
    Write-Host 'Отдельные журналы очистки (не удаляйте их):'
    $eligible | ForEach-Object { $_.Ledger } | Sort-Object -Unique | ForEach-Object { Write-Host "  $_" }
    Write-Host "Подходящих записей: $($eligible.Count). Будет перемещено в «Удалённые» не более $cap писем." -ForegroundColor Yellow
    Write-Host 'Обычная очистка требует полного совпадения с экземпляром в разрешённой папке вне карантина и «Удалённых».'
    Write-Host 'Неучтённые письма, CopyOnly и незавершённые операции не трогаем. Скрипт не очищает «Удалённые»; Outlook или сервер могут иметь собственную политику хранения.' -ForegroundColor Yellow
    Write-Host 'Убедитесь, что есть резервная копия и другие процессы не изменяют почту.'
    if ($trashKeys.Count) {
        Write-Host "Из них $($trashKeys.Count) писем первоначально были в «Удалённых» (точный ID папки и исходные журналы совпадают)." -ForegroundColor Yellow
        Write-Host 'Это отдельный возврат ранее удалённых копий в их исходную корзину, не подтверждение сохранности оригинала вне корзины.'
        Write-Host 'Для возврата должны совпасть отпечатки карантинной копии и точного исходного экземпляра, который всё ещё в той же корзине.'
        if (-not (Confirm-AuditAction 'Разрешить возврат только ранее удалённых копий в их исходную корзину?')) {
            $trashDeclined=$trashKeys.Count
            $eligible=@($eligible | Where-Object { -not $trashKeys.Contains((Get-CleanupIdentityKey $_.Row.StoreID $_.Row.NewEntryID)) })
            $trashKeys.Clear()
            Write-Host "Возврат не разрешён: $trashDeclined писем останутся в карантине."
            if (-not $eligible.Count) { Write-Host 'Нет других подходящих записей. Письма не изменены.'; return (New-CleanupOutcome 'Cancelled') }
        }
        $cap=if ($MaxMoves -eq 0) { $eligible.Count } else { [Math]::Min($MaxMoves,$eligible.Count) }
    }
    # Historical Trash return has its own confirmation. Ordinary cleanup remains
    # independently confirmed whenever ordinary records are present.
    if ($eligible.Count -gt $trashKeys.Count) {
        if (-not (Confirm-AuditAction 'Перенести подтверждённые копии из карантина в «Удалённые»?')) { Write-Host 'Отменено. Письма не изменены.'; return (New-CleanupOutcome 'Cancelled') }
    }
    if (-not $protected) { New-Item -ItemType Directory -Path $OutputDirectory | Out-Null }
    $tempDir=[IO.Path]::Combine([IO.Path]::GetTempPath(), ('ODA-'+[Guid]::NewGuid().ToString('N').Substring(0,12)))
    [void][IO.Directory]::CreateDirectory($tempDir)
    $probe=[IO.Path]::Combine($tempDir,'probe.bin')
    [IO.File]::WriteAllBytes($probe,[byte[]]@(1,2,3))
    if ((Get-Item -LiteralPath $probe).Length -ne 3) { throw 'Проверка записи во временную папку не прошла.' }
    [IO.File]::Delete($probe)
    Write-Host 'Временная папка для вложений проверена: запись и чтение доступны.' -ForegroundColor Green
    $runLog=Join-Path $OutputDirectory 'cleanup-journal.csv'
    $skipPath=Join-Path $OutputDirectory 'skipped.csv'
    $requests=[System.Collections.Generic.List[object]]::new()
    $preflightCount=0; $foundCount=0
    $ordinaryCount=$eligible.Count-$trashKeys.Count
    if ($ordinaryCount) { Write-Host 'Проверяем расположение сохраняемых экземпляров. Содержимое пока не меняем...' -ForegroundColor Cyan }
    foreach ($e in $eligible) {
        $r=$e.Row; $key=Get-CleanupIdentityKey $r.StoreID $r.NewEntryID
        $p=$bound[$key]; $scope=$scopes[$r.StoreID]; $candidate=$null
        if ($trashKeys.Contains($key)) { continue }
        $preflightCount++
        if ($preflightCount -eq 1 -or $preflightCount % 250 -eq 0 -or $preflightCount -eq $ordinaryCount) {
            Write-Host "  Расположение: $preflightCount / $ordinaryCount; нужен поиск: $($requests.Count)"
        }
        try { $candidate=Get-CleanupKeeperCandidate $ns $p $r $scope $locators }
        catch {
            $requests.Add([pscustomobject]@{
                PlanRow=$p; QuarantineEntryID=$r.NewEntryID; StoreID=$r.StoreID; LookupReason=$_.Exception.Message
                Found=$false; FoundEntryID=''; FoundFolder=''; FoundFolderID=''
            })
        } finally { if ($null -ne $candidate) { Release-Com $candidate.Item } }
    }
    if ($requests.Count) {
        Write-Host "Ищем подтверждённые по содержимому эквиваленты только для $($requests.Count) записей; в «Удалённые» и карантины не заглядываем." -ForegroundColor Cyan
        $search=Find-EquivalentKeepers -Namespace $ns -Requests ($requests.ToArray()) -CleanupScopes $scopes -TempDirectory $tempDir
        $unresolved=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $searchRows=[System.Collections.Generic.List[object]]::new()
        foreach ($request in $requests) {
            $key=Get-CleanupIdentityKey $request.StoreID $request.QuarantineEntryID
            $p=$request.PlanRow
            if ($request.Found -and $request.FoundEntryID -cne $request.QuarantineEntryID -and
                (Test-CleanupKeeperFolder $request.FoundFolder $request.FoundFolderID $request.StoreID $scopes[$request.StoreID])) {
                # Replace stale locator only in memory. The found item will still be freshly
                # opened and fingerprinted in the normal per-item move gate.
                $locators[$key]=@([pscustomobject]@{
                    StoreID=$request.StoreID; OldKeepEntryID=$p.KeepEntryID; FoundEntryID=$request.FoundEntryID
                    FoundFolder=$request.FoundFolder; FoundFolderID=$request.FoundFolderID
                })
                $foundCount++
                $state='EquivalentFound'
            } else {
                [void]$unresolved.Add($key)
                $state='NotConfirmed'
            }
            $searchRows.Add([pscustomobject][ordered]@{
                State=$state; StoreID=$request.StoreID; QuarantineEntryID=$request.QuarantineEntryID; OldKeepEntryID=$p.KeepEntryID
                FoundEntryID=$request.FoundEntryID; FoundFolder=(Safe-Cell $request.FoundFolder); FoundFolderID=$request.FoundFolderID
                Reason=(Safe-Cell $request.LookupReason)
            })
        }
        $searchRows | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'keeper-search.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        if ($search.Issues.Count) {
            $search.Issues | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'keeper-search-errors.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        }
        Write-Host "Найдено эквивалентов: $foundCount / $($requests.Count); не подтверждено: $($unresolved.Count). Не подтверждённые письма останутся в карантине." -ForegroundColor Cyan
    } else { $unresolved=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
    $i=0
    foreach ($e in $eligible) {
        if ($moved -ge $cap) { break }
        $i++
        $r=$e.Row; $key=Get-CleanupIdentityKey $r.StoreID $r.NewEntryID; $p=$bound[$key]; $scope=$scopes[$r.StoreID]
        if ($unresolved.Contains($key)) {
            $skipped++
            [pscustomobject][ordered]@{ StoreID=$r.StoreID; QuarantineEntryID=$r.NewEntryID; Group=$r.Group; Stage='Поиск оригинала'; Reason='Нет подтверждённого эквивалента в разрешённых папках. См. keeper-search.csv.' } |
                Export-Csv -LiteralPath $skipPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append
            continue
        }
        $item=$null; $parent=$null; $newItem=$null; $newParent=$null
        Write-Progress -Activity 'Проверка и очистка карантина' -Status "Кандидат $i / $($eligible.Count); перемещено $moved / $cap" -PercentComplete ([int](100*$i/[Math]::Max(1,$eligible.Count)))
        try {
            try {
                $stage='Карантин: открытие'
                $item=$ns.GetItemFromID($r.NewEntryID,$r.StoreID)
                if ($null -eq $item -or [string]$item.EntryID -cne $r.NewEntryID) { throw 'Точный ID карантинного письма недоступен.' }
                $parent=$item.Parent
                if ([string]$parent.EntryID -cne $r.QuarantineFolderID -or [string]$parent.StoreID -cne $r.StoreID -or
                    [string]$parent.FolderPath -cne $r.Quarantine -or -not (Test-QuarantinePath -FolderPath ([string]$parent.FolderPath))) { throw 'Письмо не находится в точном карантине.' }
                $ref=[pscustomobject]@{ EntryID=$r.NewEntryID; StoreID=$r.StoreID; Folder=$r.Quarantine; MessageID=$r.MessageID }
                $stage='Карантин: содержимое'
                $snapshot=Get-CleanupSnapshot $ns ([ref]$item) $ref $r.QuarantineFolderID $tempDir $tables $preferTable -AllowQuarantine
                if ($snapshot.FolderID -cne $r.QuarantineFolderID -or $snapshot.Fingerprint -cne $p.Fingerprint) { throw 'Отпечаток карантина изменился.' }
                $stage='Сохраняемый оригинал'
                $returnTrash=$trashKeys.Contains($key)
                $keeper=Get-LiveCleanupKeeper $ns $p $r $scope $locators $tempDir $tables $preferTable -ReturnOriginalTrash:$returnTrash
                if (Test-CrossRunProtectedRow ([pscustomobject]@{ StoreID=$r.StoreID; MessageID=$r.MessageID; EntryID=$r.NewEntryID; KeepEntryID=$keeper.EntryID }) ($externalPending.ToArray())) { throw 'Сохраняемый экземпляр связан с незавершённой операцией другого запуска.' }
                $stage='Назначение и повторная проверка ID'
                if ([string]$scope.Destination.EntryID -cne $scope.DestinationID -or [string]$scope.Destination.StoreID -cne $r.StoreID -or
                    [string]$scope.Destination.FolderPath -cne $scope.DestinationPath) { throw 'Папка назначения изменилась.' }
                Release-Com $parent; $parent=$null; $parent=$item.Parent
                if ([string]$item.EntryID -cne $r.NewEntryID -or [string]$parent.EntryID -cne $r.QuarantineFolderID -or
                    [string]$parent.StoreID -cne $r.StoreID -or [string]$parent.FolderPath -cne $r.Quarantine) { throw 'Карантинное письмо изменило местоположение перед переносом.' }
            } catch {
                $skipped++
                [pscustomobject][ordered]@{ StoreID=$r.StoreID; QuarantineEntryID=$r.NewEntryID; Group=$r.Group; Stage=$stage; Reason=(Safe-Cell $_.Exception.Message) } |
                    Export-Csv -LiteralPath $skipPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append
                if ($skipped -le 5 -or $skipped % 50 -eq 0) { Write-Warning "${stage}: $($_.Exception.Message)" }
                if ($_.Exception.Message -like 'ATTACHMENT_*') { $consecutiveAttachmentErrors++; $attachmentErrors++ } else { $consecutiveAttachmentErrors=0 }
                if ($consecutiveAttachmentErrors -ge 5 -or $attachmentErrors -ge 20) {
                    Write-Warning 'Достигнут предел ошибок чтения вложений (5 подряд или 20 всего). Останавливаемся, чтобы не повторять ошибку на тысячах писем.' 
                    $halted=$true; break
                }
                continue
            }
            $consecutiveAttachmentErrors=0
            $entry=[ordered]@{
                Time=(Get-Date).ToString('o'); State='BeforeCleanup'; Group=$r.Group; StoreID=$r.StoreID; SourceJournal=$e.Journal
                Quarantine=$r.Quarantine; QuarantineFolderID=$r.QuarantineFolderID; QuarantineEntryID=$r.NewEntryID
                KeeperEntryID=$keeper.EntryID; KeeperFolderID=$keeper.FolderID; KeeperFolder=$keeper.Folder
                DestinationFolderID=$scope.DestinationID; DestinationFolder=$scope.DestinationPath; DeletedEntryID=''
                MessageID=$r.MessageID; Fingerprint=$p.Fingerprint
            }
            Write-DurableCleanupRow ([pscustomobject]$entry) $e.Ledger
            Write-DurableCleanupRow ([pscustomobject]$entry) $runLog
            try {
                $newItem=$item.Move($scope.Destination)
                if ($null -eq $newItem -or [string]::IsNullOrWhiteSpace([string]$newItem.EntryID)) { throw 'Outlook не вернул новый ID.' }
                $newParent=$newItem.Parent
                if ([string]$newParent.EntryID -cne $scope.DestinationID -or [string]$newParent.StoreID -cne $r.StoreID -or
                    [string]$newParent.FolderPath -cne $scope.DestinationPath -or (Get-MessageID $newItem) -cne $r.MessageID) { throw 'Результат переноса не подтверждён.' }
                $entry.State='MovedToDeleted'; $entry.Time=(Get-Date).ToString('o'); $entry.DeletedEntryID=[string]$newItem.EntryID
                Write-DurableCleanupRow ([pscustomobject]$entry) $e.Ledger
                Write-DurableCleanupRow ([pscustomobject]$entry) $runLog
                $moved++
                if ($returnTrash) { $trashReturned++ }
            } catch { throw "Очистка остановлена. Не повторяйте перенос; проверьте $($e.Ledger) и «Удалённые». $($_.Exception.Message)" }
        } finally { Release-Com $newParent; Release-Com $newItem; Release-Com $parent; Release-Com $item }
    }
    Write-Progress -Activity 'Проверка и очистка карантина' -Completed
    @(
        "Перемещено в «Удалённые»: $moved"
        "Из них возвращено в исходные «Удалённые»: $trashReturned"
        "Возврат в исходные «Удалённые» не разрешён: $trashDeclined"
        "Пропущено при повторной проверке: $skipped"
        "Проверено кандидатов: $i / $($eligible.Count)"
        "Записей, для которых потребовался поиск оригинала: $($requests.Count)"
        "Найдено подтверждённых эквивалентов: $foundCount"
        "Не подтверждено при поиске: $($unresolved.Count)"
        "Ошибок чтения вложений после повторной попытки: $attachmentErrors"
        "Остановка из-за повторных ошибок вложений: $halted"
        "Ранее обработанные записи: $previous"
        "Исключено из-за незавершённых групп: $protected"
        'Неучтённые письма, CopyOnly и незавершённые операции не перемещались. Карантины сохранены.'
        'Окончательного удаления нет. Исходные журналы не изменены; отдельные журналы *.cleanup.csv защищают от повторных попыток.'
        "Отчёты: $OutputDirectory"
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'result.txt') | ForEach-Object { Write-Host $_ }
    $resultState=if ($halted) { 'Halted' } else { 'Completed' }
    return (New-CleanupOutcome $resultState)
} finally {
    foreach ($index in $tables.Values) { Release-Com $index.Table; Release-Com $index.Folder }
    foreach ($scope in $scopes.Values) { Release-Com $scope.Destination }
    Release-Com $ns; Release-Com $outlook
    foreach ($inputLock in $inputLocks) { $inputLock.Dispose() }
    if ($tempDir -and (Test-Path -LiteralPath $tempDir)) { Remove-Item -LiteralPath $tempDir -Recurse -Force }
    if ($locked) { $mutex.ReleaseMutex() }
    if ($null -ne $mutex) { $mutex.Dispose() }
}
