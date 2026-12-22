#requires -Version 5.1
<#
Read-only verification of quarantined Moved items and their designated keeper.
No deletion, restoration, journal repair or deletion authorization.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string[]]$JournalPaths,
    [Parameter(Mandatory=$true)][string]$PlanPath,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [ValidateRange(0,2147483647)][int]$MaxChecks=10,
    [switch]$ExceptionsOnly,
    [switch]$StrictKeeperScope,
    [System.Collections.Generic.Dictionary[string,object]]$StableInventories
)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'OutlookSnapshot.ps1')
. (Join-Path $PSScriptRoot 'OutlookMoveRecovery.ps1')
. (Join-Path $PSScriptRoot 'OutlookRelocationAudit.ps1')
. (Join-Path $PSScriptRoot 'CleanupCore.ps1')
. (Join-Path $PSScriptRoot 'FinalizationCore.ps1')
. (Join-Path $PSScriptRoot 'OutlookFinalizationLive.ps1')
. (Join-Path $PSScriptRoot 'OutlookCleanupScope.ps1')
if ($StrictKeeperScope -and -not $ExceptionsOnly) { throw 'StrictKeeperScope requires ExceptionsOnly.' }
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }
$PlanPath=(Resolve-Path -LiteralPath $PlanPath).ProviderPath
$planHash=(Get-FileHash -LiteralPath $PlanPath -Algorithm SHA256).Hash
$plan=@(Read-VerifiedMovePlan -Path $PlanPath)
if ((Get-FileHash -LiteralPath $PlanPath -Algorithm SHA256).Hash -cne $planHash) { throw 'Plan changed while reading.' }
$sets=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
$paths=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$allMoved=[System.Collections.Generic.List[object]]::new()
$journalHashes=[System.Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
$cleanupStates=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
$finalStates=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
$activeMoved=0; $historicalCleaned=0; $pendingCleanup=0
foreach ($path in $JournalPaths) {
    $full=(Resolve-Path -LiteralPath $path).ProviderPath
    if (-not $paths.Add($full)) { throw 'Один журнал выбран несколько раз.' }
    $hash=(Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash
    $j=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
    if ((Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash -cne $hash) { throw 'Journal changed while reading.' }
    $journalHashes.Add($full,$hash)
    $cleanup=Read-CleanupAuditState $full @($j.Completed)
    $cleanupStates.Add($full,$cleanup)
    $final=Read-FinalizationState $full $j
    $finalStates.Add($full,$final)
    $entries=@(@($j.Completed)+@($j.CopyOnly)+@($j.Pending))
    if (-not $entries.Count) { throw "В выбранном журнале нет операций: $full" }
    foreach ($r in $entries) {
        $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.QuarantineFolderID
        if (-not $sets.ContainsKey($key)) {
            $sets.Add($key,[pscustomobject]@{
                Journal=$full; Cleanup=$cleanup; Final=$final; FolderRow=$r; StoreID=$r.StoreID; FolderID=$r.QuarantineFolderID; FolderPath=$r.Quarantine
                Expected=[System.Collections.Generic.List[object]]::new()
                Pending=[System.Collections.Generic.List[object]]::new()
            })
        }
        $set=$sets[$key]
        if ($set.Journal -cne $full -or $set.FolderPath -cne $r.Quarantine -or $set.StoreID -cne $r.StoreID -or $set.FolderID -cne $r.QuarantineFolderID) {
            throw 'Conflicting journals or destination identities; select one journal per quarantine.'
        }
        if ($r.State -ceq 'BeforeMove') { $set.Pending.Add($r) }
        else { $set.Expected.Add($r) }
        if ($r.State -ceq 'Moved') {
            $allMoved.Add($r)
            switch (Get-CleanupAuditStatus $cleanup $r) {
                'Completed' { $historicalCleaned++ }
                'Pending' { $pendingCleanup++ }
                default { $activeMoved++ }
            }
        }
    }
}
$bindings=@(Get-QuarantineVerificationBindings -PlanRows $plan -MovedRows ($allMoved.ToArray()))
$boundByOld=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($b in $bindings) {
    $r=$b.JournalRow
    $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.OldEntryID
    $boundByOld.Add($key,$b.PlanRow)
}
$limit=if ($ExceptionsOnly) { 0 } elseif ($MaxChecks -eq 0) { $activeMoved } else { [Math]::Min($MaxChecks,$activeMoved) }
New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
$tempDir=Join-Path ([IO.Path]::GetTempPath()) ('OutlookDuplicates-FinalAudit-' + [Guid]::NewGuid().ToString('N'))
$observations=Join-Path $OutputDirectory 'observations.csv'
$folderReport=Join-Path $OutputDirectory 'folders.csv'
$notes=[System.Collections.Generic.List[object]]::new()
$keeperCache=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
$stats=@{ Attempted=0; QuarantineFingerprinted=0; QuarantineMatched=0; KeeperAttempted=0; Verified=0; Review=0; Unjournalled=0; Missing=0; CopyOnly=0; Pending=0; CleanupAbsent=0; CleanupResidue=0; ExceptionResidue=0; ExceptionPending=0; Retired=0; FolderRemovalPending=0; NotChecked=0; FolderErrors=0 }
$reviewReasons=@{}
$relocationRequests=[System.Collections.Generic.List[object]]::new()
$relocationInfo=$null
$exceptionRows=[System.Collections.Generic.List[object]]::new()
$exceptionRequests=[System.Collections.Generic.List[object]]::new()
$strictScopes=$null
function New-ExceptionRow($Set,[string]$Kind,[string]$ID) {
    [pscustomobject]@{
        Journal=$Set.Journal; Kind=$Kind; EntryID=$ID; StoreID=$Set.StoreID; QuarantineFolderID=$Set.FolderID; Quarantine=$Set.FolderPath
        QuarantineEntryID=$(if ($Kind -ceq 'Unjournalled') { $ID } else { '' })
        SnapshotState=''; MessageID=''; Fingerprint=''; PlanMatchCount=0; MatchingPendingCount=0; MatchingExtraCount=0
        OldSourceState='NotChecked'; PlanRow=$null; Found=$false; FoundEntryID=''; FoundFolderID=''; FoundFolder=''; Reason=''
    }
}
function Inspect-UnjournalledItem($Set,$Item,[string]$ID) {
    $row=New-ExceptionRow $Set 'Unjournalled' $ID
    try {
        $mid=Get-MessageID $Item
        $row.MessageID=$mid
        $ref=[pscustomobject]@{ EntryID=$ID; StoreID=$Set.StoreID; Folder=$Set.FolderPath; MessageID=$mid }
        $snapshot=Get-Snapshot $Item $ref -AllowQuarantine
        if ($snapshot.FolderID -cne $Set.FolderID) { throw 'Quarantine folder identity changed.' }
        $row.Fingerprint=$snapshot.Fingerprint
        $row.SnapshotState='Read'
        $row.PlanMatchCount=@($plan | Where-Object { $_.StoreID -ceq $Set.StoreID -and $_.MessageID -ceq $mid -and $_.Fingerprint -ceq $snapshot.Fingerprint }).Count
        # Independently search for this observed content, never pretend a matching plan row proves the move.
        $row.PlanRow=[pscustomobject]@{ StoreID=$Set.StoreID; MessageID=$mid; Fingerprint=$snapshot.Fingerprint }
        $exceptionRequests.Add($row)
    } catch { $row.SnapshotState='NeedsReview'; $row.Reason=$_.Exception.Message }
    $exceptionRows.Add($row)
}
function Inspect-PendingRecord($Set,$Pending,$Namespace) {
    $row=New-ExceptionRow $Set 'Pending' $Pending.OldEntryID
    $row.MessageID=$Pending.MessageID
    $matches=@($plan | Where-Object {
        $_.StoreID -ceq $Pending.StoreID -and $_.EntryID -ceq $Pending.OldEntryID -and
        $_.KeepEntryID -ceq $Pending.KeepEntryID -and [string]$_.Group -ceq [string]$Pending.Group -and
        $_.OriginalFolderID -ceq $Pending.OriginalFolderID -and $_.Folder -ceq $Pending.OriginalFolder -and
        $_.MessageID -ceq $Pending.MessageID
    })
    $row.PlanMatchCount=$matches.Count
    if ($matches.Count -ne 1) {
        $row.SnapshotState='PlanNotBound'; $row.Reason='Нет однозначной записи незавершённой операции в исходном плане.'
    } else {
        $p=$matches[0]
        $row.PlanRow=$p; $row.Fingerprint=$p.Fingerprint; $row.SnapshotState='PlanBound'
        $exceptionRequests.Add($row)
        $item=$null
        try {
            $item=$Namespace.GetItemFromID($Pending.OldEntryID,$Pending.StoreID)
            if ($null -eq $item) { throw 'Исходный ID не удалось открыть.' }
            $ref=[pscustomobject]@{ EntryID=$Pending.OldEntryID; StoreID=$Pending.StoreID; Folder=$Pending.OriginalFolder; MessageID=$Pending.MessageID }
            $snapshot=Get-Snapshot $item $ref
            if ($snapshot.FolderID -cne $Pending.OriginalFolderID -or $snapshot.Fingerprint -cne $p.Fingerprint) { throw 'Исходное письмо отличается от плана.' }
            $row.OldSourceState='ExactSourceVerified'
        } catch { $row.OldSourceState='NotConfirmed'; $row.Reason=$_.Exception.Message }
        finally { Release-Com $item }
    }
    $exceptionRows.Add($row)
}

function Add-Observation($Set,$JournalRow,[string]$EntryID,[string]$Status,[string]$Reason) {
    $old=''; $keep=''; $group=''; $journalState=''
    if ($null -ne $JournalRow) {
        $old=$JournalRow.OldEntryID; $keep=$JournalRow.KeepEntryID; $group=$JournalRow.Group; $journalState=$JournalRow.State
    }
    $row=[pscustomobject][ordered]@{
        Journal=$Set.Journal; Folder=(Safe-Cell $Set.FolderPath); StoreID=$Set.StoreID; Group=$group
        JournalState=$journalState; EntryID=$EntryID; OldEntryID=$old; KeepEntryID=$keep
        Status=$Status; Reason=(Safe-Cell $Reason)
    }
    if (Test-Path -LiteralPath $observations) { $row | Export-Csv -LiteralPath $observations -Delimiter ';' -Encoding UTF8 -NoTypeInformation -Append }
    else { $row | Export-Csv -LiteralPath $observations -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
}
function Get-VerifiedKeeper($Namespace,$PlanRow) {
    $key=([string]$PlanRow.StoreID).Length.ToString()+':'+$PlanRow.StoreID+$PlanRow.KeepEntryID
    if ($keeperCache.ContainsKey($key)) {
        $cached=$keeperCache[$key]
        if ($cached.Failure) { throw $cached.Failure }
        $snapshot=$cached.Snapshot
    } else {
        $keeper=$null; $keeperParent=$null; $lookupUnavailable=$false
        try {
            try {
                $keeper=$Namespace.GetItemFromID($PlanRow.KeepEntryID,$PlanRow.StoreID)
                if ($null -eq $keeper) { throw 'Сохраняемый оригинал не найден.' }
            } catch {
                $lookupUnavailable=$true
                throw "Прямой поиск оригинала по старому ID: $($_.Exception.Message)"
            }
            $keeperParent=$keeper.Parent
            if ([string]$keeperParent.StoreID -ceq $PlanRow.StoreID -and
                [string]$keeperParent.FolderPath -cne $PlanRow.Folder -and
                -not (Test-QuarantinePath -FolderPath ([string]$keeperParent.FolderPath))) {
                $lookupUnavailable=$true
                throw 'Сохраняемое письмо находится не в исходной папке.'
            }
            Release-Com $keeperParent; $keeperParent=$null
            $ref=[pscustomobject]@{ EntryID=$PlanRow.KeepEntryID; StoreID=$PlanRow.StoreID; Folder=$PlanRow.Folder; MessageID=$PlanRow.MessageID }
            $snapshot=Get-Snapshot $keeper $ref
            $keeperCache.Add($key,[pscustomobject]@{ Snapshot=$snapshot; Failure=''; LookupUnavailable=$false })
        } catch {
            $keeperCache.Add($key,[pscustomobject]@{ Snapshot=$null; Failure=$_.Exception.Message; LookupUnavailable=$lookupUnavailable })
            throw
        } finally { Release-Com $keeperParent; Release-Com $keeper }
    }
    if ($snapshot.EntryID -cne $PlanRow.KeepEntryID -or $snapshot.StoreID -cne $PlanRow.StoreID -or
        $snapshot.FolderID -cne $PlanRow.OriginalFolderID -or $snapshot.Folder -cne $PlanRow.Folder -or
        $snapshot.MessageID -cne $PlanRow.MessageID -or $snapshot.Fingerprint -cne $PlanRow.Fingerprint) {
        throw 'Сохраняемый оригинал отличается от проверенного плана.'
    }
    return $snapshot
}
$outlook=$null; $ns=$null
try {
    New-Item -ItemType Directory -Path $tempDir | Out-Null
    $outlook=New-Object -ComObject Outlook.Application
    $ns=$outlook.GetNamespace('MAPI')
    Write-Host "Журналов: $($journalHashes.Count); папок: $($sets.Count); исторических Moved: $($bindings.Count); уже очищено по журналам: $historicalCleaned; осталось учтённых для проверки: $activeMoved; лимит глубоких проверок: $limit." -ForegroundColor Cyan
    if ($ExceptionsOnly) { Write-Host 'Проверяем содержимое только исключений; учтённые письма по содержимому не перепроверяются.' -ForegroundColor Cyan }
    else { Write-Host 'Почту не изменяем. Проверка вложений может занять время; observations.csv сохраняется после каждой записи.' -ForegroundColor Cyan }
    $index=0
    foreach ($set in $sets.Values) {
        $index++
        $folder=$null; $items=$null; $table=$null; $columns=$null; $column=$null; $children=$null
        $seen=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $expected=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($r in $set.Expected) {
            if ($expected.ContainsKey($r.NewEntryID)) { throw 'Duplicate journal destination identity.' }
            $expected.Add($r.NewEntryID,$r)
        }
        $folderLive=-1; $folderStatus='Incomplete'; $folderError=''
        Write-Host "[$index/$($sets.Count)] $($set.FolderPath)" -ForegroundColor Cyan
        try {
            $folderState=Get-FinalizationFolderStatus $set.Final $set.FolderRow
            if ($folderState -ceq 'Retired') {
                if (-not (Test-FinalizationRootAbsent $ns $set.FolderRow) -or $set.Pending.Count -or
                    @($set.Expected | Where-Object { (Get-CleanupAuditStatus $set.Cleanup $_) -cne 'Completed' }).Count) { throw 'Состояние завершённой папки не подтверждено.' }
                $stats.Retired++; $stats.CleanupAbsent+=$set.Expected.Count
                $notes.Add([pscustomobject][ordered]@{ Journal=$set.Journal; Folder=$set.FolderPath; State='Retired'; LiveCount=0; Reason='' })
                continue
            }
            if ($folderState -ceq 'Pending') { $stats.FolderRemovalPending++ }
            if ($null -ne $set.Final.Pending -and $set.Final.Pending.State -ceq 'BeforeExceptionMove' -and (Get-FinalizationFolderKey $set.Final.Pending) -ieq (Get-FinalizationFolderKey $set.FolderRow)) { $stats.ExceptionPending++ }
            $folder=Get-ExactFolder $ns $set.FolderID $set.StoreID $set.FolderPath
            if (-not (Test-QuarantinePath -FolderPath $set.FolderPath)) { throw 'Unexpected quarantine scope.' }
            $children=$folder.Folders
            if ([int]$children.Count -ne 0) { throw 'Дочерние папки требуют отдельной проверки; папка отложена.' }
            $items=$folder.Items
            $count=[int]$items.Count
            $stableIDs=$null
            if ($null -ne $StableInventories) {
                $folderKey=Get-FinalizationFolderKey $set.FolderRow
                if (-not $StableInventories.ContainsKey($folderKey)) { throw 'No stabilized identity snapshot for active quarantine.' }
                $stable=$StableInventories[$folderKey]
                if ($stable.ChildCount -ne 0 -or $stable.IDs.Count -ne $count) { throw 'Quarantine count changed after stabilization.' }
                $stableIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
                foreach ($id in $stable.IDs) { if (-not $stableIDs.Add($id)) { throw 'Repeated stabilized ID.' } }
            }
            $table=$folder.GetTable('',0)
            $columns=$table.Columns; [void]$columns.RemoveAll(); $column=$columns.Add('EntryID')
            if ([int]$columns.Count -ne 1 -or [int]$table.GetRowCount() -ne $count) { throw 'Table/count mismatch.' }
            $rawIDs=@()
            if ($count -gt 0) {
                $data=$table.GetArray($count)
                $rawIDs=@(Convert-EntryIDTableArray $data $count)
            }
            $n=0
            foreach ($raw in $rawIDs) {
                $item=$null; $parent=$null; $id=''
                $n++
                Write-Progress -Activity 'Финальная проверка карантина' -Status "Папка $index/$($sets.Count); элемент $n/$count; проверено пар $($stats.Attempted)/$limit" -PercentComplete ([int](100*$n/[Math]::Max(1,$count)))
                if ($ExceptionsOnly) {
                    if ($n -eq 1 -or $n % 250 -eq 0 -or $n -eq $count) {
                        Write-Host "Разрешено элементов $n / $count; найдено неучтённых: $($stats.Unjournalled)." -ForegroundColor Cyan
                    }
                } elseif ($n -eq 1 -or $n % 50 -eq 0) {
                    Write-Host "Элементов $n / $count; пар проверено $($stats.Attempted) / $limit; совпало $($stats.Verified); требуют проверки $($stats.Review)." -ForegroundColor Cyan
                }
                try {
                    # Open each table ID once while the table remains valid: permanent-ID reopening is avoided.
                    $item=$ns.GetItemFromID($raw,$set.StoreID)
                    if ($null -eq $item) { throw 'Outlook returned no table item.' }
                    $parent=$item.Parent
                    $id=[string]$item.EntryID
                    if ([string]::IsNullOrWhiteSpace($id) -or [string]$parent.EntryID -cne $set.FolderID -or
                        [string]$parent.StoreID -cne $set.StoreID -or [string]$parent.FolderPath -cne $set.FolderPath -or
                        -not $seen.Add($id)) { throw 'Unexpected parent or duplicate/empty permanent ID.' }
                    if ($null -ne $stableIDs -and -not $stableIDs.Contains($id)) { throw 'Quarantine identity changed after stabilization.' }
                    Release-Com $parent; $parent=$null
                    if (-not $expected.ContainsKey($id)) {
                        $finalStatus=Get-FinalizationExceptionStatus $set.Final $set.FolderRow $id
                        if ($finalStatus -ceq 'Completed') {
                            $stats.ExceptionResidue++
                            Add-Observation $set $null $id 'ExceptionResidue' 'Ранее обработанное исключение снова найдено в карантине; ручная проверка.'
                            continue
                        }
                        if ($finalStatus -ceq 'Pending') {
                            Add-Observation $set $null $id 'ExceptionPendingPresent' 'Незавершённая отдельная операция; ручная проверка.'
                            continue
                        }
                        $stats.Unjournalled++
                        if ($ExceptionsOnly) {
                            Inspect-UnjournalledItem $set $item $id
                            Add-Observation $set $null $id 'Unjournalled' 'Неучтённое письмо; отдельный отчёт exceptions.csv.'
                        } else {
                            Add-Observation $set $null $id 'Unjournalled' 'Неучтённое письмо. Содержимое не проверялось.'
                        }
                        continue
                    }
                    $r=$expected[$id]
                    $cleanupStatus=Get-CleanupAuditStatus $set.Cleanup $r
                    if ($cleanupStatus -ceq 'Completed') {
                        $stats.CleanupResidue++
                        Add-Observation $set $r $id 'CleanupResidue' 'После завершённой очистки старый ID всё ещё в карантине; ручная проверка.'
                        continue
                    }
                    if ($cleanupStatus -ceq 'Pending') {
                        Add-Observation $set $r $id 'CleanupPendingPresent' 'Незавершённое BeforeCleanup; ID присутствует в карантине; ручная проверка.'
                        continue
                    }
                    if ($r.State -ceq 'CopyOnly') {
                        $stats.CopyOnly++
                        Add-Observation $set $r $id 'CopyOnly' 'Не является завершённым переносом; исключено.'
                        continue
                    }
                    if ($ExceptionsOnly) { continue }
                    if ($stats.Attempted -ge $limit) {
                        $stats.NotChecked++
                        Add-Observation $set $r $id 'NotCheckedLimit' 'Лимит глубоких проверок исчерпан.'
                        continue
                    }
                    $stats.Attempted++
                    $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.OldEntryID
                    $p=$boundByOld[$key]
                    $status='PairVerified'
                    $reason='Отпечаток карантина и сохраняемого оригинала совпал с исходным планом.'
                    $stage='Карантин'
                    try {
                        $ref=[pscustomobject]@{ EntryID=$id; StoreID=$r.StoreID; Folder=$r.Quarantine; MessageID=$r.MessageID }
                        $snapshot=Get-Snapshot $item $ref -AllowQuarantine
                        $stats.QuarantineFingerprinted++
                        if ($snapshot.FolderID -cne $r.QuarantineFolderID -or $snapshot.Fingerprint -cne $p.Fingerprint) {
                            throw 'Письмо в карантине отличается от проверенного плана.'
                        }
                        $stats.QuarantineMatched++
                        $stage='Оригинал'
                        $stats.KeeperAttempted++
                        $null=Get-VerifiedKeeper $ns $p
                    } catch {
                        $status='NeedsReview'; $reason="${stage}: $($_.Exception.Message)"
                        # Only an exact keeper lookup failure/known changed folder may trigger the separate search.
                        # A real fingerprint mismatch, unsupported message, or quarantine failure is never hidden.
                        if ($stage -ceq 'Оригинал') {
                            $keeperKey=([string]$p.StoreID).Length.ToString()+':'+$p.StoreID+$p.KeepEntryID
                            if ($keeperCache.ContainsKey($keeperKey) -and $keeperCache[$keeperKey].LookupUnavailable) {
                                $relocationRequests.Add([pscustomobject]@{
                                    Journal=$set.Journal; QuarantineEntryID=$id; PlanRow=$p; OriginalFailure=$reason
                                    Found=$false; FoundEntryID=''; FoundFolder=''; FoundFolderID=''
                                })
                            }
                        }
                        if (-not $reviewReasons.ContainsKey($reason)) {
                            $reviewReasons[$reason]=0L
                            if ($reviewReasons.Count -le 5) { Write-Warning "Причина несовпадения или ошибки: $reason" }
                        }
                        $reviewReasons[$reason]++
                    }
                    Add-Observation $set $r $id $status $reason
                    if ($status -ceq 'PairVerified') { $stats.Verified++ } else { $stats.Review++ }
                } finally { Release-Com $parent; Release-Com $item }
            }
            if ([int]$items.Count -ne $count -or [int]$table.GetRowCount() -ne $count -or $seen.Count -ne $count) {
                throw 'Quarantine identities/count changed during audit.'
            }
            if ($null -ne $stableIDs -and -not $stableIDs.SetEquals($seen)) { throw 'Quarantine identities changed after stabilization.' }
            $folderLive=$seen.Count
            foreach ($r in $set.Expected) {
                if (-not $seen.Contains($r.NewEntryID)) {
                    $cleanupStatus=Get-CleanupAuditStatus $set.Cleanup $r
                    if ($cleanupStatus -ceq 'Completed') {
                        $stats.CleanupAbsent++
                    } elseif ($cleanupStatus -ceq 'Pending') {
                        Add-Observation $set $r $r.NewEntryID 'CleanupPendingAbsent' 'Незавершённое BeforeCleanup; ID отсутствует в карантине; ручная проверка.'
                    } else {
                        $stats.Missing++
                        Add-Observation $set $r $r.NewEntryID 'Missing' 'ID из журнала отсутствует в карантине.'
                    }
                }
            }
            $folderStatus='Checked'
        } catch {
            $stats.FolderErrors++
            $folderError=$_.Exception.Message
            Write-Warning "Проверка папки не завершена: $folderError"
        } finally { Release-Com $column; Release-Com $columns; Release-Com $table; Release-Com $items; Release-Com $children; Release-Com $folder }
        foreach ($r in $set.Pending) {
            $stats.Pending++
            Add-Observation $set $r $r.OldEntryID 'Pending' 'Незавершённая операция; исключена.'
            if ($ExceptionsOnly) { Inspect-PendingRecord $set $r $ns }
        }
        $notes.Add([pscustomobject][ordered]@{ Journal=$set.Journal; Folder=$set.FolderPath; State=$folderStatus; LiveCount=$folderLive; Reason=(Safe-Cell $folderError) })
    }
    Write-Progress -Activity 'Финальная проверка карантина' -Completed
    if ($ExceptionsOnly) {
        $exceptionInfo=$null
        # Compare observed extra content with the pending plan only within the exact same quarantine.
        foreach ($extra in @($exceptionRows | Where-Object { $_.Kind -ceq 'Unjournalled' -and $_.SnapshotState -ceq 'Read' })) {
            foreach ($pending in @($exceptionRows | Where-Object { $_.Kind -ceq 'Pending' -and $_.SnapshotState -ceq 'PlanBound' })) {
                if ($extra.StoreID -ceq $pending.StoreID -and $extra.QuarantineFolderID -ceq $pending.QuarantineFolderID -and
                    $extra.MessageID -ceq $pending.MessageID -and $extra.Fingerprint -ceq $pending.Fingerprint) {
                    $extra.MatchingPendingCount++; $pending.MatchingExtraCount++
                }
            }
        }
        $searchDeferred=$stats.FolderErrors -gt 0
        if ($searchDeferred) {
            Write-Warning 'Состав одной или нескольких папок не подтверждён. Поиск эквивалентов отложен; повторите проверку после синхронизации.'
        } elseif ($exceptionRequests.Count) {
            Write-Host "Ищем эквиваленты только для исключений ($($exceptionRequests.Count))..." -ForegroundColor Cyan
            if ($StrictKeeperScope) {
                $strictScopes=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
                $scopeRows=@($sets.Values | ForEach-Object { $_.FolderRow })
                foreach ($r in $scopeRows) {
                    if (-not $strictScopes.ContainsKey([string]$r.StoreID)) { $strictScopes.Add([string]$r.StoreID,(New-CleanupStoreScope $ns $r.StoreID $scopeRows)) }
                }
            }
            $exceptionInfo=Find-EquivalentKeepers -Namespace $ns -Requests ($exceptionRequests.ToArray()) -CleanupScopes $strictScopes
            if ($exceptionInfo.Issues.Count) {
                $exceptionInfo.Issues | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'exception-search-errors.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
            }
        }
        $exceptionReport=@(foreach ($row in $exceptionRows) {
            [pscustomobject][ordered]@{
                Kind=$row.Kind; Journal=$row.Journal; EntryID=$row.EntryID; StoreID=$row.StoreID; QuarantineFolderID=$row.QuarantineFolderID; Quarantine=(Safe-Cell $row.Quarantine)
                SnapshotState=$row.SnapshotState; MessageID=(Safe-Cell $row.MessageID); Fingerprint=$row.Fingerprint
                PlanMatchCount=$row.PlanMatchCount; MatchingPendingCount=$row.MatchingPendingCount; MatchingExtraCount=$row.MatchingExtraCount
                OldSourceState=$row.OldSourceState
                EquivalentState=$(if ($row.Found) { 'EquivalentFound' } elseif ($null -eq $row.PlanRow) { 'NotChecked' } elseif ($searchDeferred) { 'SearchDeferred' } elseif ($exceptionInfo.Issues.Count) { 'SearchIncomplete' } else { 'NotLocated' })
                EquivalentEntryID=$row.FoundEntryID; EquivalentFolderID=$row.FoundFolderID; EquivalentFolder=(Safe-Cell $row.FoundFolder)
                Reason=(Safe-Cell $row.Reason)
            }
        })
        if ($exceptionReport.Count) {
            $exceptionReport | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'exceptions.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
            $exceptionReport | Format-Table Kind,SnapshotState,PlanMatchCount,MatchingPendingCount,MatchingExtraCount,OldSourceState,EquivalentState -AutoSize | Out-Host
        }
        $notes | Export-Csv -LiteralPath $folderReport -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        $inputChanged=((Get-FileHash -LiteralPath $PlanPath -Algorithm SHA256).Hash -cne $planHash)
        foreach ($path in $journalHashes.Keys) {
            if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne $journalHashes[$path] -or -not (Test-CleanupAuditStateUnchanged $cleanupStates[$path]) -or -not (Test-FinalizationUnchanged $finalStates[$path])) { $inputChanged=$true }
        }
        @(
            "Неучтённых: $($stats.Unjournalled); незавершённых: $($stats.Pending); отсутствующих ID: $($stats.Missing)"
            "Прочитано неучтённых писем: $(@($exceptionRows | Where-Object { $_.Kind -ceq 'Unjournalled' -and $_.SnapshotState -ceq 'Read' }).Count)"
            "Неучтённых с найденным эквивалентом вне карантина: $(@($exceptionRows | Where-Object { $_.Kind -ceq 'Unjournalled' -and $_.Found }).Count)"
            "Незавершённых проверок папок: $($stats.FolderErrors)"
            "Очистка завершена по журналам: $historicalCleaned; этих ID больше нет в карантине: $($stats.CleanupAbsent)"
            "После очистки всё ещё в карантине: $($stats.CleanupResidue); незавершённых очисток: $pendingCleanup"
            "Убрано пустых карантинов: $($stats.Retired); незавершённых перемещений папок: $($stats.FolderRemovalPending)"
            "Исключений повторно найдено: $($stats.ExceptionResidue); незавершённых операций исключений: $($stats.ExceptionPending)"
            "Входной план или журнал изменился: $inputChanged"
            'Проверены только исключения; ранее учтённые письма по содержимому не перепроверялись. Текущее содержимое корзины не проверялось.'
            'Совпадение отпечатка и наличие эквивалента не подтверждают факт переноса и не разрешают удаление. Журналы и почта не изменялись.'
            "Отчёты: $OutputDirectory"
        ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'summary.txt') | ForEach-Object { Write-Host $_ }
        return
    }
    $equivalentCount=0; $equivalentUnique=0
    if ($relocationRequests.Count) {
        Write-Host "Автоматический поиск эквивалентов для $($relocationRequests.Count) пар в исходных почтовых ящиках..." -ForegroundColor Cyan
        $relocationInfo=Find-EquivalentKeepers -Namespace $ns -Requests ($relocationRequests.ToArray())
        $foundIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $relocationRows=@(foreach ($request in $relocationRequests) {
            $p=$request.PlanRow
            if ($request.Found) {
                $equivalentCount++
                [void]$foundIDs.Add(([string]$p.StoreID).Length.ToString()+':'+$p.StoreID+$request.FoundEntryID)
            }
            [pscustomobject][ordered]@{
                Journal=$request.Journal; QuarantineEntryID=$request.QuarantineEntryID; StoreID=$p.StoreID
                OldKeepEntryID=$p.KeepEntryID; OriginalFolder=(Safe-Cell $p.Folder); MessageID=(Safe-Cell $p.MessageID)
                State=$(if ($request.Found) { 'EquivalentFound' } elseif ($relocationInfo.Issues.Count) { 'SearchIncomplete' } else { 'NotLocated' })
                FoundEntryID=$request.FoundEntryID; FoundFolderID=$request.FoundFolderID; FoundFolder=(Safe-Cell $request.FoundFolder)
                Reason=(Safe-Cell $request.OriginalFailure)
            }
        })
        $equivalentUnique=$foundIDs.Count
        $relocationRows | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'equivalent-keepers.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        if ($relocationInfo.Issues.Count) {
            $relocationInfo.Issues | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'equivalent-search-errors.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
            Write-Warning "При поиске эквивалентов обнаружено ошибок: $($relocationInfo.Issues.Count). Отсутствие результата не доказывает отсутствие письма."
        }
        Write-Host "Пар с найденным эквивалентом: $equivalentCount / $($relocationRequests.Count). Уникальных найденных экземпляров: $equivalentUnique." -ForegroundColor Cyan
    }
    $notes | Export-Csv -LiteralPath $folderReport -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $inputChanged=$false
    if ((Get-FileHash -LiteralPath $PlanPath -Algorithm SHA256).Hash -cne $planHash) { $inputChanged=$true }
    foreach ($path in $journalHashes.Keys) {
        if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne $journalHashes[$path] -or -not (Test-CleanupAuditStateUnchanged $cleanupStates[$path]) -or -not (Test-FinalizationUnchanged $finalStates[$path])) { $inputChanged=$true }
    }
    $reasonRows=@($reviewReasons.GetEnumerator() | Sort-Object -Property Value -Descending | ForEach-Object {
        [pscustomobject][ordered]@{ Count=$_.Value; Reason=(Safe-Cell ([string]$_.Key)) }
    })
    if ($reasonRows.Count) { $reasonRows | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'review-reasons.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    $reasonSummary=@($reasonRows | Select-Object -First 5 | ForEach-Object { "  $($_.Count) — $($_.Reason)" })
    @(
        "Moved в выбранных исходных журналах: $($bindings.Count)"
        "Осталось учтённых для проверки после очистки: $activeMoved"
        "Попыток проверки пар: $($stats.Attempted)"
        "Отпечаток письма в карантине прочитан: $($stats.QuarantineFingerprinted)"
        "Отпечаток карантина совпал с планом: $($stats.QuarantineMatched)"
        "Пар, для которых проверялся оригинал: $($stats.KeeperAttempted)"
        "Совпадение отпечатков карантина и оригинала: $($stats.Verified)"
        "Не подтверждены по исходной идентичности: $($stats.Review)"
        if ($relocationRequests.Count) {
            "Пар, для которых выполнен дополнительный поиск: $($relocationRequests.Count)"
            "Пар с эквивалентом в том же ящике: $equivalentCount"
            "Уникальных найденных эквивалентных писем: $equivalentUnique"
            "Пар без подтверждённого оригинала или эквивалента: $($stats.Review-$equivalentCount)"
            "Папок осмотрено при дополнительном поиске: $($relocationInfo.Folders); ошибок: $($relocationInfo.Issues.Count)"
            'EquivalentFound — найдено письмо с совпавшим полным отпечатком, но исходный ID оригинала не подтверждён. Один экземпляр может соответствовать нескольким парам. Это не разрешение на удаление.'
        }
        if ($reasonRows.Count) {
            "Причины (первые пять из $($reasonRows.Count); полный список: review-reasons.csv):"
            $reasonSummary
        }
        "Пропущено по лимиту: $($stats.NotChecked)"
        "Неучтённых: $($stats.Unjournalled); CopyOnly: $($stats.CopyOnly); незавершённых: $($stats.Pending)"
        "Отсутствуют учтённые ID: $($stats.Missing)"
        "Незавершённых проверок папок: $($stats.FolderErrors)"
        "Очистка завершена по журналам: $historicalCleaned; этих ID больше нет в карантине: $($stats.CleanupAbsent)"
        "После очистки всё ещё в карантине: $($stats.CleanupResidue); незавершённых очисток: $pendingCleanup"
        "Убрано пустых карантинов: $($stats.Retired); незавершённых перемещений папок: $($stats.FolderRemovalPending)"
            "Исключений повторно найдено: $($stats.ExceptionResidue); незавершённых операций исключений: $($stats.ExceptionPending)"
            "Входной план или журнал изменился: $inputChanged"
        "Уникальных сохраняемых оригиналов проверено/запрошено: $($keeperCache.Count)"
        'Это результат проверки на момент чтения, не разрешение на удаление. При неполном аудите или изменившихся входных данных весь результат требует повторной проверки.'
        'Неучтённые письма, CopyOnly и незавершённые операции не проверяются как дубликаты.'
        'Исходные журналы и почта не изменялись. Текущее содержимое корзины не проверялось.'
        "Отчёты: $OutputDirectory"
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'summary.txt') | ForEach-Object { Write-Host $_ }
} finally {
    if ($null -ne $strictScopes) { foreach ($scope in $strictScopes.Values) { Release-Com $scope.Destination } }
    Release-Com $ns; Release-Com $outlook
    if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force }
}
