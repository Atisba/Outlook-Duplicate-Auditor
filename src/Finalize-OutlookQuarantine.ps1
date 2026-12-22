#requires -Version 5.1
<#
Review unjournalled quarantine copies using a fresh read-only audit, then
optionally move proven equivalents to same-store Deleted Items. Retire only
empty root quarantines with no pending or outstanding historical operations.
Never modify an original journal or permanently delete anything.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string[]]$JournalPaths,
    [Parameter(Mandatory=$true)][string]$PlanPath,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [ValidateRange(0,2147483647)][int]$MaxMoves=10,
    [switch]$FoldersOnly,
    [switch]$AfterCleanup,
    [string[]]$ProtectedJournalPaths
)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'Interaction.ps1')
. (Join-Path $PSScriptRoot 'OutlookSnapshot.ps1')
. (Join-Path $PSScriptRoot 'CleanupCore.ps1')
. (Join-Path $PSScriptRoot 'OutlookMoveRecovery.ps1')
. (Join-Path $PSScriptRoot 'FinalizationCore.ps1')
. (Join-Path $PSScriptRoot 'OutlookFinalizationLive.ps1')
. (Join-Path $PSScriptRoot 'OutlookCleanupScope.ps1')
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }
$mutex=$null; $locked=$false; $ns=$null; $outlook=$null; $tempDir=$null
$inputLocks=[System.Collections.Generic.List[object]]::new()
$states=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
$scopes=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
$allRows=[System.Collections.Generic.List[object]]::new()
$pending=[System.Collections.Generic.List[object]]::new()
$folderOwners=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$moved=0; $skipped=0; $retired=0
function Assert-FinalizationInputs($Context) {
    if (-not (Test-CleanupAuditStateUnchanged $Context.Cleanup) -or -not (Test-FinalizationUnchanged $Context.Final)) { throw 'Журнал очистки или завершения изменился. Повторите диагностику.' }
}
function Write-FinalizationSkip($Row,[string]$Reason,[string]$Kind) {
    [pscustomobject][ordered]@{
        Kind=$Kind; Journal=$Row.Journal; StoreID=$Row.StoreID; Quarantine=(Safe-Cell $Row.Quarantine)
        EntryID=$Row.EntryID; Reason=(Safe-Cell $Reason)
    } | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'skipped.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append
}
try {
    $mutex=[Threading.Mutex]::new($false,'Local\OutlookDuplicateAuditor.Cleanup')
    try { $locked=$mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $locked=$true; throw 'Предыдущая операция прервана; сначала проверьте журналы.' }
    if (-not $locked) { throw 'Другой процесс очистки уже запущен.' }
    $PlanPath=(Resolve-Path -LiteralPath $PlanPath).ProviderPath
    $inputLocks.Add([IO.File]::Open($PlanPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
    $plan=@(Read-VerifiedMovePlan -Path $PlanPath)
    foreach ($path in $JournalPaths) {
        $full=(Resolve-Path -LiteralPath $path).ProviderPath
        if ($states.ContainsKey($full)) { throw 'Журнал выбран дважды.' }
        $inputLocks.Add([IO.File]::Open($full,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        $j=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
        $c=Read-CleanupAuditState $full @($j.Completed)
        $f=Read-FinalizationState $full $j
        if ($c.Ledger.Pending -or $null -ne $f.Pending) { throw "Незавершённая очистка или завершение: $full. Повторный перенос не разрешён." }
        $states.Add($full,[pscustomobject]@{ Journal=$j; Cleanup=$c; Final=$f })
        foreach ($key in $f.Folders.Keys) { if (-not $folderOwners.Add($key)) { throw 'Несколько журналов описывают один карантин.' } }
        foreach ($r in @(@($j.Completed)+@($j.CopyOnly)+@($j.Pending))) { $allRows.Add($r) }
        foreach ($r in $j.Pending) { $pending.Add($r) }
    }
    $null=@(Get-QuarantineVerificationBindings -PlanRows $plan -MovedRows @($allRows | Where-Object { $_.State -ceq 'Moved' }))
    New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
    # Before inspecting any attachments, require several independent, exact
    # ID inventories. After moves in this same cycle, wait for the journal-
    # predicted residue; unexplained reappearing IDs are NOT new work.
    $outlook=New-Object -ComObject Outlook.Application; $ns=$outlook.GetNamespace('MAPI')
    $stableInventories=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    $settlingReport=Join-Path $OutputDirectory 'stabilization.csv'
    Write-Host 'Ждём устойчивого состава карантина: три совпадающих снимка ID, без чтения содержимого.' -ForegroundColor Cyan
    foreach ($journal in $states.Keys) {
        $context=$states[$journal]
        foreach ($folderRow in $context.Final.Folders.Values) {
            $folderKey=Get-FinalizationFolderKey $folderRow
            if ((Get-FinalizationFolderStatus $context.Final $folderRow) -ceq 'Retired') { continue }
            $knownRows=@(@($context.Journal.Completed)+@($context.Journal.CopyOnly) | Where-Object { (Get-FinalizationFolderKey $_) -ieq $folderKey })
            $knownIDs=@($knownRows | ForEach-Object { $_.NewEntryID })
            $expectedIDs=@($knownRows | Where-Object { (Get-CleanupAuditStatus $context.Cleanup $_) -ceq 'Outstanding' } | ForEach-Object { $_.NewEntryID })
            $state='Stable'; $reason=''; $liveCount=-1
            try {
                Assert-FinalizationInputs $context
                Write-Host "Карантин: $($folderRow.Quarantine)" -ForegroundColor Cyan
                $waitArgs=@{ ReadSnapshot={ Get-QuarantineIdentitySnapshot $ns $folderRow $knownIDs } }
                if ($AfterCleanup) {
                    $waitArgs.ReadSnapshot={ Get-QuarantineIdentitySnapshot $ns $folderRow $knownIDs $expectedIDs.Count }
                    $waitArgs.AcceptSnapshot={ param($snap) $snap.ChildCount -eq 0 -and (Test-SameQuarantineIDs $snap.IDs $expectedIDs) }
                }
                else { $waitArgs.AcceptSnapshot={ param($snap) $snap.ChildCount -eq 0 } }
                $stable=Wait-QuarantineIdentitySnapshot @waitArgs
                Assert-FinalizationInputs $context
                $liveCount=$stable.IDs.Count
                $stableInventories.Add($folderKey,$stable)
            } catch {
                $state='Deferred'; $reason=$_.Exception.Message
            }
            [pscustomobject][ordered]@{ Journal=$journal; Folder=$folderRow.Quarantine; State=$state; LiveCount=$liveCount; ExpectedCount=$expectedIDs.Count; Reason=(Safe-Cell $reason) } |
                Export-Csv -LiteralPath $settlingReport -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append
            if ($state -ceq 'Deferred') {
                Write-Warning "Завершение отложено: $reason. Учтённые перемещения повторяться не будут. После синхронизации используйте проверку карантина (пункт 2)."
                return
            }
        }
    }
    Release-Com $ns; $ns=$null; Release-Com $outlook; $outlook=$null
    $evidence=Join-Path $OutputDirectory 'exception-audit'
    Write-Host 'Сначала актуальная проверка только исключений (почта не меняется)...' -ForegroundColor Cyan
    & (Join-Path $PSScriptRoot 'Verify-OutlookQuarantineContent.ps1') -JournalPaths @($states.Keys) -PlanPath $PlanPath -ExceptionsOnly -StrictKeeperScope -StableInventories $stableInventories -OutputDirectory $evidence
    $folderReport=@(Import-Csv -LiteralPath (Join-Path $evidence 'folders.csv') -Delimiter ';' -Encoding UTF8)
    if ($folderReport.Count -ne $folderOwners.Count -or @($folderReport | Where-Object { $_.State -cnotin @('Checked','Retired') }).Count) {
        throw 'Не все карантины проверены. Перенос исключений и папок запрещён.'
    }
    foreach ($context in $states.Values) { Assert-FinalizationInputs $context }
    $outlook=New-Object -ComObject Outlook.Application; $ns=$outlook.GetNamespace('MAPI')
    foreach ($context in $states.Values) {
        foreach ($folderRow in $context.Final.Folders.Values) {
            $folderKey=Get-FinalizationFolderKey $folderRow
            if (-not $stableInventories.ContainsKey($folderKey)) { continue }
            $before=$stableInventories[$folderKey]
            $after=Get-QuarantineIdentitySnapshot $ns $folderRow $before.IDs
            if ($after.ChildCount -ne $before.ChildCount -or -not (Test-SameQuarantineIDs $before.IDs $after.IDs)) {
                Write-Warning 'Карантин изменился во время проверки содержимого. Завершение отложено, повторных переносов нет.'
                return
            }
        }
        Assert-FinalizationInputs $context
    }
    $reportPath=Join-Path $evidence 'exceptions.csv'
    $report=@()
    if (Test-Path -LiteralPath $reportPath -PathType Leaf) { $report=@(Import-Csv -LiteralPath $reportPath -Delimiter ';' -Encoding UTF8) }
    # Keep the independent pending evidence, even if an equivalent was found.
    # A pending old ID is NOT a movable quarantine ID.
    Write-Host "Незавершённых исходных операций: $($pending.Count). Их состояние и исходные журналы не изменяем." -ForegroundColor Yellow
    $candidates=[System.Collections.Generic.List[object]]::new()
    $seen=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    # A moved ID accounted by any selected journal is not a new exception,
    # even if it is now visible in a different quarantine.
    $allKnown=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($context in $states.Values) {
        foreach ($key in $context.Final.Known) { [void]$allKnown.Add($key) }
        foreach ($key in $context.Final.Exceptions.Keys) { [void]$allKnown.Add($key) }
    }
    $selectedPendingCount=$pending.Count
    $externalPending=[System.Collections.Generic.List[object]]::new()
    foreach ($path in $ProtectedJournalPaths) {
        $full=(Resolve-Path -LiteralPath $path).ProviderPath
        if ($states.ContainsKey($full)) { continue }
        $inputLocks.Add([IO.File]::Open($full,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read))
        $other=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
        $otherState=Read-FinalizationState $full $other
        foreach ($key in $otherState.Known) { [void]$allKnown.Add($key) }
        foreach ($key in $otherState.Exceptions.Keys) { [void]$allKnown.Add($key) }
        # Group numbers are local to the other plan. Protect only its exact
        # same-store Message-ID, not an unrelated group with the same number.
        foreach ($r in $other.Pending) { $externalPending.Add($r) }
    }
    $partition=Get-CrossRunPlanPartition -Plan $plan -Pending ($externalPending.ToArray())
    $protectedMessages=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $partition.Deferred) { [void]$protectedMessages.Add((Get-CleanupIdentityKey $p.StoreID $p.MessageID)) }
    function Test-ExternalException($Row) {
        if ($protectedMessages.Contains((Get-CleanupIdentityKey $Row.StoreID $Row.MessageID))) { return $true }
        return (Test-CrossRunProtectedRow ([pscustomobject]@{ StoreID=$Row.StoreID; MessageID=$Row.MessageID; EntryID=$Row.EntryID; KeepEntryID=$Row.EquivalentEntryID }) ($externalPending.ToArray()))
    }
    foreach ($r in $report) {
        if ($r.Kind -cne 'Unjournalled') { continue }
        if (-not $states.ContainsKey($r.Journal)) { throw 'Отчёт не относится к выбранному журналу.' }
        if (-not $seen.Add((Get-CleanupIdentityKey $r.StoreID $r.EntryID))) { throw 'Повторяющийся ID исключения.' }
        if (-not (Test-ExternalException $r) -and -not $allKnown.Contains((Get-CleanupIdentityKey $r.StoreID $r.EntryID)) -and (Test-FinalizationExceptionCandidate $r $states[$r.Journal].Final $plan ($pending.ToArray()))) { $candidates.Add($r) }
        else { $skipped++; Write-FinalizationSkip $r 'Нет однозначной безопасной пары с исходным планом либо письмо связано с незавершённой операцией.' 'Exception' }
    }
    foreach ($context in $states.Values) {
        foreach ($record in $context.Final.Folders.Values) {
            if (-not $scopes.ContainsKey([string]$record.StoreID)) { $scopes.Add([string]$record.StoreID,(New-CleanupStoreScope $ns $record.StoreID ($allRows.ToArray()))) }
        }
    }
    $tempDir=[IO.Path]::Combine([IO.Path]::GetTempPath(),('ODA-'+[Guid]::NewGuid().ToString('N').Substring(0,12)))
    [void][IO.Directory]::CreateDirectory($tempDir)
    $probe=[IO.Path]::Combine($tempDir,'probe.bin'); [IO.File]::WriteAllBytes($probe,[byte[]]@(1,2,3)); [IO.File]::Delete($probe)
    $runLog=Join-Path $OutputDirectory 'finalization-journal.csv'
    $cap=if ($FoldersOnly) { 0 } elseif ($MaxMoves -eq 0) { $candidates.Count } else { [Math]::Min($MaxMoves,$candidates.Count) }
    Write-Host "Подходящих неучтённых копий: $($candidates.Count); лимит: $cap. Это новая отдельная операция, не восстановление исходной истории." -ForegroundColor Cyan
    $folderDecision=$null
    if ($cap -gt 0) {
        Write-Host 'Завершение: каждая копия будет перепроверена; пустые папки проверяются отдельно по ID, журналам и содержимому.' -ForegroundColor Yellow
        Write-Host ' [1] Обработать копии и убрать подходящие пустые папки в «Удалённые»'
        Write-Host ' [2] Только обработать копии'
        Write-Host ' [3] Только убрать подходящие пустые папки'
        Write-Host ' [0] Отмена (Enter)'
        $decision=Get-FinalizationAction (Read-Host 'Выбор')
        $folderDecision=$decision.Folders
    } else {
        $decision=[pscustomobject]@{ Exceptions=$false; Folders=$false }
        if ($FoldersOnly) { Write-Host 'Лимит перемещения писем исчерпан; доступны только пустые папки.' }
    }
    $modifiedFolders=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($cap -gt 0 -and $decision.Exceptions) {
        foreach ($r in $candidates) {
            if ($moved -ge $cap) { break }
            $context=$states[$r.Journal]; $scope=$scopes[$r.StoreID]; $item=$null; $keeper=$null; $parent=$null; $pa=$null; $newItem=$null; $newParent=$null
            try {
                Assert-FinalizationInputs $context
                try {
                    if ((Test-ExternalException $r) -or -not (Test-FinalizationExceptionCandidate $r $context.Final $plan ($pending.ToArray()))) { throw 'Исключение больше не соответствует безопасному плану.' }
                    $folderRow=$context.Final.Folders[(Get-FinalizationFolderKey $r)]
                    $folder=Get-FinalizationRootFolder $ns $folderRow
                    Release-Com $folder
                    $item=$ns.GetItemFromID($r.EntryID,$r.StoreID)
                    if ($null -eq $item -or [string]$item.EntryID -cne $r.EntryID) { throw 'Точный ID копии недоступен.' }
                    $ref=[pscustomobject]@{ EntryID=$r.EntryID; StoreID=$r.StoreID; Folder=$r.Quarantine; MessageID=$r.MessageID }
                    $q=Get-Snapshot $item $ref -AllowQuarantine -TempDirectory $tempDir
                    if ($q.FolderID -cne $r.QuarantineFolderID -or $q.Fingerprint -cne $r.Fingerprint) { throw 'Отпечаток копии изменился.' }
                    if (-not (Test-CleanupKeeperFolder $r.EquivalentFolder $r.EquivalentFolderID $r.StoreID $scope)) { throw 'Найденный эквивалент в исключённой папке.' }
                    $keeper=$ns.GetItemFromID($r.EquivalentEntryID,$r.StoreID)
                    if ($null -eq $keeper -or [string]$keeper.EntryID -cne $r.EquivalentEntryID -or [string]$keeper.EntryID -ceq [string]$item.EntryID) { throw 'Точный ID сохраняемого экземпляра недоступен.' }
                    $parent=$keeper.Parent; $pa=$parent.PropertyAccessor
                    if ([int]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x36010003') -ne 1 -or
                        [string]$parent.EntryID -cne $r.EquivalentFolderID -or [string]$parent.FolderPath -cne $r.EquivalentFolder -or
                        -not (Test-CleanupKeeperFolder ([string]$parent.FolderPath) ([string]$parent.EntryID) ([string]$parent.StoreID) $scope)) { throw 'Сохраняемый экземпляр больше не в разрешённой физической папке.' }
                    $ref=[pscustomobject]@{ EntryID=$r.EquivalentEntryID; StoreID=$r.StoreID; Folder=$r.EquivalentFolder; MessageID=$r.MessageID }
                    $k=Get-Snapshot $keeper $ref -TempDirectory $tempDir
                    if ($k.FolderID -cne $r.EquivalentFolderID -or $k.Fingerprint -cne $r.Fingerprint) { throw 'Отпечаток сохраняемого экземпляра изменился.' }
                    Release-Com $pa; $pa=$null; Release-Com $parent; $parent=$null
                    $parent=$item.Parent
                    if ([string]$item.EntryID -cne $r.EntryID -or [string]$parent.EntryID -cne $r.QuarantineFolderID -or [string]$parent.StoreID -cne $r.StoreID -or
                        [string]$parent.FolderPath -cne $r.Quarantine -or [string]$scope.Destination.EntryID -cne $scope.DestinationID -or
                        [string]$scope.Destination.StoreID -cne $r.StoreID -or [string]$scope.Destination.FolderPath -cne $scope.DestinationPath) { throw 'Идентификаторы источника или назначения изменились.' }
                } catch { $skipped++; Write-FinalizationSkip $r $_.Exception.Message 'Exception'; Write-Warning $_.Exception.Message; continue }
                Assert-FinalizationInputs $context
                $entry=New-FinalizationRow $folderRow $r.Journal 'BeforeExceptionMove'
                $entry.QuarantineEntryID=$r.EntryID; $entry.MessageID=$r.MessageID; $entry.Fingerprint=$r.Fingerprint
                $entry.KeeperEntryID=$k.EntryID; $entry.KeeperFolderID=$k.FolderID; $entry.KeeperFolder=$k.Folder
                $entry.DestinationFolderID=$scope.DestinationID; $entry.DestinationFolder=$scope.DestinationPath
                Write-DurableCleanupRow ([pscustomobject]$entry) $context.Final.Path
                Write-DurableCleanupRow ([pscustomobject]$entry) $runLog
                try {
                    $keeperParent=$null
                    try {
                        $keeperParent=$keeper.Parent
                        if ([string]$keeper.EntryID -cne $r.EquivalentEntryID -or [string]$keeperParent.EntryID -cne $r.EquivalentFolderID -or
                            [string]$keeperParent.FolderPath -cne $r.EquivalentFolder -or [string]$keeperParent.StoreID -cne $r.StoreID) {
                            throw 'Сохраняемый экземпляр перемещён после записи Before; остановка.'
                        }
                    } finally { Release-Com $keeperParent }
                    $newItem=$item.Move($scope.Destination)
                    if ($null -eq $newItem -or -not [string]$newItem.EntryID) { throw 'Outlook не вернул новый ID.' }
                    $newParent=$newItem.Parent
                    if ([string]$newParent.EntryID -cne $scope.DestinationID -or [string]$newParent.StoreID -cne $r.StoreID -or
                        [string]$newParent.FolderPath -cne $scope.DestinationPath -or (Get-MessageID $newItem) -cne $r.MessageID) { throw 'Перенос не подтверждён.' }
                    $entry.State='ExceptionMovedToDeleted'; $entry.Time=(Get-Date).ToString('o'); $entry.DeletedEntryID=[string]$newItem.EntryID
                    Write-DurableCleanupRow ([pscustomobject]$entry) $context.Final.Path
                    Write-DurableCleanupRow ([pscustomobject]$entry) $runLog
                    $context.Final=Read-FinalizationState $r.Journal $context.Journal
                    $moved++
                    [void]$modifiedFolders.Add((Get-FinalizationFolderKey $folderRow))
                } catch { throw "Операция завершения остановлена. Не повторяйте её без проверки $($context.Final.Path). $($_.Exception.Message)" }
            } finally { Release-Com $newParent; Release-Com $newItem; Release-Com $pa; Release-Com $parent; Release-Com $keeper; Release-Com $item }
        }
    }
    # Folder candidate listing is read-only. MoveTo requires explicit prior consent.
    $empty=[System.Collections.Generic.List[object]]::new()
    foreach ($journal in $states.Keys) {
        $context=$states[$journal]; Assert-FinalizationInputs $context
        foreach ($folderRow in $context.Final.Folders.Values) {
            if (-not (Test-FinalizationFolderEligible $context.Journal $context.Cleanup $context.Final $folderRow)) { continue }
            $folder=$null; $collision=$null
            try {
                if ($modifiedFolders.Contains((Get-FinalizationFolderKey $folderRow))) {
                    # Do not retire a freshly emptied folder on one transient zero count.
                    $null=Wait-QuarantineIdentitySnapshot -ReadSnapshot { Get-QuarantineIdentitySnapshot $ns $folderRow @() 0 } -AcceptSnapshot {
                        param($snap) $snap.ChildCount -eq 0 -and $snap.IDs.Count -eq 0
                    }
                    Assert-FinalizationInputs $context
                }
                $folder=Get-FinalizationRootFolder $ns $folderRow
                if (-not (Test-FinalizationEmptyFolder $folder)) { continue }
                $scope=$scopes[$folderRow.StoreID]
                $collision=Get-FinalizationNamedChild $scope.Destination ([string]$folder.Name)
                if ($null -ne $collision) { throw 'В корзине уже есть одноимённая папка.' }
                $empty.Add([pscustomobject]@{ Journal=$journal; Row=$folderRow })
                Write-Host "Пустой завершённый карантин: $($folderRow.Quarantine)" -ForegroundColor Cyan
            } catch { Write-Warning "Папка оставлена без изменений: $($_.Exception.Message)" }
            finally { Release-Com $collision; Release-Com $folder }
        }
    }
    Write-Host "Пустых карантинов без незавершённых операций: $($empty.Count). Другие папки сохраняются."
    if ($empty.Count -gt 0 -and $null -eq $folderDecision) {
        $folderDecision=Confirm-AuditAction 'Перенести только перечисленные пустые папки в «Удалённые»?'
    }
    if ($empty.Count -gt 0 -and $folderDecision) {
        foreach ($candidate in $empty) {
            $context=$states[$candidate.Journal]; $r=$candidate.Row; $scope=$scopes[$r.StoreID]
            $folder=$null; $existing=$null; $newFolder=$null; $parent=$null
            try {
                Assert-FinalizationInputs $context
                if (-not (Test-FinalizationFolderEligible $context.Journal $context.Cleanup $context.Final $r)) { throw 'Папка больше не подходит.' }
                $folder=Get-FinalizationRootFolder $ns $r; $name=[string]$folder.Name
                if ([string]$scope.Destination.StoreID -cne $r.StoreID -or [string]$scope.Destination.EntryID -cne $scope.DestinationID -or
                    [string]$scope.Destination.FolderPath -cne $scope.DestinationPath) { throw 'Назначение изменилось.' }
                $existing=Get-FinalizationNamedChild $scope.Destination $name
                if ($null -ne $existing -or -not (Test-FinalizationEmptyFolder $folder)) { Write-Warning 'Папка изменилась или имя занято; пропуск.'; continue }
                $entry=New-FinalizationRow $r $candidate.Journal 'BeforeFolderRemoval'
                $entry.DestinationFolderID=$scope.DestinationID; $entry.DestinationFolder=$scope.DestinationPath
                Write-DurableCleanupRow ([pscustomobject]$entry) $context.Final.Path
                Write-DurableCleanupRow ([pscustomobject]$entry) $runLog
                try {
                    if (-not (Test-FinalizationEmptyFolder $folder)) { throw 'Папка перестала быть пустой после записи Before; перенос остановлен.' }
                    # Same-store soft folder move; never use Delete or EmptyFolder.
                    $folder.MoveTo($scope.Destination)
                    if (-not (Test-FinalizationRootAbsent $ns $r)) { throw 'Старая папка ещё обнаруживается в корне.' }
                    $newFolder=Get-FinalizationNamedChild $scope.Destination $name
                    if ($null -eq $newFolder -or -not [string]$newFolder.EntryID -or [string]$newFolder.StoreID -cne $r.StoreID -or
                        [string]$newFolder.Name -cne $name -or -not (Test-FinalizationEmptyFolder $newFolder)) { throw 'Перемещённая пустая папка не подтверждена.' }
                    $parent=$newFolder.Parent
                    if ([string]$parent.EntryID -cne $scope.DestinationID -or [string]$parent.StoreID -cne $r.StoreID -or [string]$newFolder.FolderPath -cne ($scope.DestinationPath+'\'+$name)) { throw 'Неверное назначение папки.' }
                    $entry.State='FolderRemovedFromRoot'; $entry.Time=(Get-Date).ToString('o'); $entry.DeletedEntryID=[string]$newFolder.EntryID
                    Write-DurableCleanupRow ([pscustomobject]$entry) $context.Final.Path
                    Write-DurableCleanupRow ([pscustomobject]$entry) $runLog
                    $context.Final=Read-FinalizationState $candidate.Journal $context.Journal
                    $retired++
                } catch { throw "Перенос папки не подтверждён. Не повторяйте без проверки $($context.Final.Path). $($_.Exception.Message)" }
            } finally { Release-Com $parent; Release-Com $newFolder; Release-Com $existing; Release-Com $folder }
        }
    }
    @(
        "Перемещено неучтённых копий в «Удалённые»: $moved"
        "Пропущено при проверке: $skipped"
        "Перемещено пустых папок в «Удалённые»: $retired"
        "Незавершённых исходных операций выбранных журналов сохранено: $selectedPendingCount"
        'Исходные журналы не менялись. Отдельные *.finalization.csv и отчёт запуска необходимо сохранить.'
        'Окончательного удаления нет. Содержимое корзины не проверялось.'
        "Отчёты: $OutputDirectory"
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'summary.txt') | ForEach-Object { Write-Host $_ }
} finally {
    foreach ($scope in $scopes.Values) { Release-Com $scope.Destination }
    Release-Com $ns; Release-Com $outlook
    foreach ($lock in $inputLocks) { $lock.Dispose() }
    if ($tempDir -and (Test-Path -LiteralPath $tempDir)) { Remove-Item -LiteralPath $tempDir -Recurse -Force }
    if ($locked) { $mutex.ReleaseMutex() }
    if ($null -ne $mutex) { $mutex.Dispose() }
}
