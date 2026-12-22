#requires -Version 5.1
<#
Identity-only audit of selected quarantine journals, including unresolved transactions.
Never opens attachments, modifies mail, repairs a journal, or authorizes deletion.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string[]]$JournalPaths,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [switch]$WaitForStable
)
$ErrorActionPreference='Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Use Windows PowerShell 5.1.' }
Import-Module (Join-Path $PSScriptRoot 'AuditCore.psm1') -Force
. (Join-Path $PSScriptRoot 'OutlookSnapshot.ps1')
. (Join-Path $PSScriptRoot 'OutlookMoveRecovery.ps1')
. (Join-Path $PSScriptRoot 'CleanupCore.ps1')
. (Join-Path $PSScriptRoot 'FinalizationCore.ps1')
. (Join-Path $PSScriptRoot 'OutlookFinalizationLive.ps1')
if (Test-Path -LiteralPath $OutputDirectory) { throw 'Папка отчёта уже существует.' }
New-Item -ItemType Directory -Path $OutputDirectory | Out-Null
$sets=[System.Collections.Generic.List[object]]::new()
$seenPaths=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$seenFolders=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$reports=[System.Collections.Generic.List[object]]::new()
$details=[System.Collections.Generic.List[object]]::new()
$errors=[System.Collections.Generic.List[object]]::new()
$skips=[System.Collections.Generic.List[object]]::new()
function Group-ByOrdinalJournalFolder($Entries) {
    $map=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($r in $Entries) {
        $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.QuarantineFolderID
        if (-not $map.ContainsKey($key)) { $map[$key]=[System.Collections.Generic.List[object]]::new() }
        $map[$key].Add($r)
    }
    foreach ($group in $map.Values) {
        $first=$group[0]
        foreach ($r in $group) {
            if ($r.Quarantine -cne $first.Quarantine) { throw 'Conflicting paths for the same quarantine identity.' }
        }
        [pscustomobject]@{ Rows=$group.ToArray() }
    }
}
# Parse all journals before connecting to Outlook. Duplicate folder selections are ambiguous.
foreach ($path in $JournalPaths) {
    $full=(Resolve-Path -LiteralPath $path).ProviderPath
    if (-not $seenPaths.Add($full)) { throw 'Один журнал выбран несколько раз.' }
    $hash=(Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash
    $j=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
    if ((Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash -cne $hash) { throw 'Journal changed while reading.' }
    $cleanup=Read-CleanupAuditState $full @($j.Completed)
    $final=Read-FinalizationState $full $j
    $entries=@(@($j.Completed)+@($j.CopyOnly)+@($j.Pending))
    if (-not $entries.Count) { throw "В выбранном журнале нет операций: $full" }
    $folderGroups=@(Group-ByOrdinalJournalFolder -Entries $entries)
    foreach ($group in $folderGroups) {
        $g=$group.Rows
        $first=$g[0]
        $key=([string]$first.StoreID).Length.ToString()+':'+$first.StoreID+$first.QuarantineFolderID
        if (-not $seenFolders.Add($key)) { throw 'Несколько журналов описывают один карантин. Выберите только один журнал для каждой папки.' }
        $sets.Add([pscustomobject]@{
            Journal=$full; Hash=$hash; Cleanup=$cleanup; Final=$final; Source=$j; FolderRow=$first; StoreID=$first.StoreID; FolderID=$first.QuarantineFolderID; FolderPath=$first.Quarantine
            Expected=@($g | Where-Object { $_.State -cin @('Moved','CopyOnly') })
            Pending=@($g | Where-Object { $_.State -ceq 'BeforeMove' })
            Inferred=$j.InferredPendingDestination
        })
    }
}

$outlook=$null; $ns=$null
try {
    $outlook=New-Object -ComObject Outlook.Application
    $ns=$outlook.GetNamespace('MAPI')
    $index=0
    foreach ($set in $sets) {
        $index++
        $folder=$null; $children=$null
        Write-Host "[$index/$($sets.Count)] $($set.FolderPath)" -ForegroundColor Cyan
        try {
            $folderState=Get-FinalizationFolderStatus $set.Final $set.FolderRow
            if ($folderState -ceq 'Retired') {
                if (-not (Test-FinalizationRootAbsent $ns $set.FolderRow)) { throw 'Папка с записью о завершении снова обнаружена в корне.' }
                if (@($set.Expected | Where-Object { (Get-CleanupAuditStatus $set.Cleanup $_) -cne 'Completed' }).Count -or $set.Pending.Count) { throw 'Папка завершена при наличии незавершённых исходных операций.' }
                $childCount=0; $live=@()
            } elseif ($WaitForStable) {
                $known=@($set.Expected | ForEach-Object { $_.NewEntryID })
                $stable=Wait-QuarantineIdentitySnapshot -ReadSnapshot { Get-QuarantineIdentitySnapshot $ns $set.FolderRow $known }
                $childCount=$stable.ChildCount; $live=@($stable.IDs)
            } else {
                $folder=Get-ExactFolder $ns $set.FolderID $set.StoreID $set.FolderPath
                if (-not (Test-QuarantinePath -FolderPath $set.FolderPath)) { throw 'Unexpected quarantine scope.' }
                $children=$folder.Folders
                $childCount=[int]$children.Count
                $known=@($set.Expected | ForEach-Object { $_.NewEntryID })
                $live=@(Get-FolderEntryIDs -Folder $folder -Label 'Карантин' -Namespace $ns -KnownEntryIDs $known -ResolveUnmatched -InventoryOnly)
            }
            $comparison=Compare-CleanupQuarantineIDs -ExpectedRows $set.Expected -LiveIDs $live -CleanupState $set.Cleanup
            if ((Get-FileHash -LiteralPath $set.Journal -Algorithm SHA256).Hash -cne $set.Hash -or -not (Test-CleanupAuditStateUnchanged $set.Cleanup) -or -not (Test-FinalizationUnchanged $set.Final)) { throw 'Source, cleanup or finalization journal changed during audit.' }
            $untracked=[System.Collections.Generic.List[string]]::new()
            $exceptionResidue=0; $exceptionPending=0; $exceptionCompleted=0
            $folderKey=Get-FinalizationFolderKey $set.FolderRow
            foreach ($r in $set.Final.Exceptions.Values) { if ((Get-FinalizationFolderKey $r) -ieq $folderKey) { $exceptionCompleted++ } }
            if ($null -ne $set.Final.Pending -and $set.Final.Pending.State -ceq 'BeforeExceptionMove' -and (Get-FinalizationFolderKey $set.Final.Pending) -ieq $folderKey) {
                $exceptionPending++
                $status=if ($set.Final.Pending.QuarantineEntryID -iin $live) { 'ExceptionPendingPresent' } else { 'ExceptionPendingAbsent' }
                $details.Add([pscustomobject][ordered]@{ Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State=$status; JournalState='BeforeExceptionMove'; EntryID=$set.Final.Pending.QuarantineEntryID })
            }
            foreach ($id in $comparison.Extra) {
                $status=Get-FinalizationExceptionStatus $set.Final $set.FolderRow $id
                if ($status -ceq 'Completed') {
                    $exceptionResidue++
                    $details.Add([pscustomobject][ordered]@{ Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State='ExceptionResidue'; JournalState='ExceptionMovedToDeleted'; EntryID=$id })
                } elseif ($status -ceq 'Unjournalled') { $untracked.Add($id) }
            }
            if ($folderState -ceq 'Pending') {
                $details.Add([pscustomobject][ordered]@{ Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State='FolderRemovalPending'; JournalState='BeforeFolderRemoval'; EntryID=$set.FolderID })
            }
            foreach ($m in $comparison.Missing) {
                $details.Add([pscustomobject][ordered]@{
                    Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State='Missing'; JournalState=$m.State; EntryID=$m.NewEntryID
                })
            }
            foreach ($id in $untracked) {
                $details.Add([pscustomobject][ordered]@{
                    Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State='Unjournalled'; JournalState=''; EntryID=$id
                })
            }
            foreach ($r in $comparison.CleanupResidue) {
                $details.Add([pscustomobject][ordered]@{
                    Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State='CleanupResidue'; JournalState='MovedToDeleted'; EntryID=$r.NewEntryID
                })
            }
            $pendingLive=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($r in $comparison.CleanupPendingPresent) { [void]$pendingLive.Add($r.NewEntryID) }
            foreach ($r in $comparison.CleanupPending) {
                $status=if ($pendingLive.Contains($r.NewEntryID)) { 'CleanupPendingPresent' } else { 'CleanupPendingAbsent' }
                $details.Add([pscustomobject][ordered]@{
                    Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State=$status; JournalState='BeforeCleanup'; EntryID=$r.NewEntryID
                })
            }
            foreach ($r in $set.Pending) {
                $details.Add([pscustomobject][ordered]@{
                    Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID; State='Pending'; JournalState='BeforeMove'; EntryID=$r.OldEntryID
                })
            }
            $reports.Add([pscustomobject][ordered]@{
                Journal=$set.Journal; Folder=$set.FolderPath; StoreID=$set.StoreID
                HistoricalMoved=@($set.Expected | Where-Object { $_.State -ceq 'Moved' }).Count
                ExpectedMoved=@($comparison.Outstanding | Where-Object { $_.State -ceq 'Moved' }).Count
                CleanupCompleted=$comparison.CleanupCompleted; CleanupAbsent=$comparison.CleanupAbsent; CleanupResidue=$comparison.CleanupResidue.Count; CleanupPending=$comparison.CleanupPending.Count
                ExpectedCopyOnly=@($set.Expected | Where-Object { $_.State -ceq 'CopyOnly' }).Count
                MatchedMoved=$comparison.MatchedMoved; MatchedCopyOnly=$comparison.MatchedCopyOnly
                LiveCount=$comparison.LiveCount; Missing=$comparison.Missing.Count; Unjournalled=$untracked.Count
                ExceptionCompleted=$exceptionCompleted; ExceptionResidue=$exceptionResidue; ExceptionPending=$exceptionPending
                FolderRetired=[int]($folderState -ceq 'Retired'); FolderRemovalPending=[int]($folderState -ceq 'Pending')
                Pending=$set.Pending.Count; ChildFolders=$childCount; InferredPendingDestination=$set.Inferred
            })
            Write-Host "Ожидается после очистки: $($comparison.ExpectedCount); ранее очищено по журналу: $($comparison.CleanupCompleted); фактически: $($comparison.LiveCount); совпали Moved: $($comparison.MatchedMoved); отсутствуют: $($comparison.Missing.Count); неучтены: $($untracked.Count)." -ForegroundColor Cyan
        } catch {
            $errors.Add([pscustomobject]@{ Journal=$set.Journal; Folder=$set.FolderPath; Reason=$_.Exception.Message })
            Write-Warning $_.Exception.Message
        } finally { Release-Com $children; Release-Com $folder }
    }
    # Correlate skip reports to original moving IDs and folder paths in the selected journals.
    # Older skip CSVs have no StoreID, so a match is only a textual correlation, not verification of the move.
    $allMoved=@($sets | ForEach-Object { $_.Expected } | Where-Object { $_.State -ceq 'Moved' })
    $skipPaths=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($set in $sets) {
        $skipPath=Join-Path (Split-Path -Parent $set.Journal) 'move-skipped.csv'
        if ((Test-Path -LiteralPath $skipPath -PathType Leaf) -and $skipPaths.Add($skipPath)) {
            try {
                foreach ($r in @(Import-Csv -LiteralPath $skipPath -Delimiter ';' -Encoding UTF8)) {
                    $matches=@($allMoved | Where-Object { $_.OldEntryID -ieq $r.EntryID -and $_.OriginalFolder -ceq $r.Folder })
                    $status=if ($matches.Count -eq 1) { 'UniqueJournalMatch' } elseif ($matches.Count -eq 0) { 'NoMatch' } else { 'Ambiguous' }
                    $skips.Add([pscustomobject][ordered]@{ Report=$skipPath; EntryID=$r.EntryID; Folder=$r.Folder; Status=$status })
                }
            } catch { $errors.Add([pscustomobject]@{ Journal=$set.Journal; Folder=$set.FolderPath; Reason="Skip report: $($_.Exception.Message)" }) }
        }
    }
    foreach ($set in $sets) {
        if ((Get-FileHash -LiteralPath $set.Journal -Algorithm SHA256).Hash -cne $set.Hash -or -not (Test-CleanupAuditStateUnchanged $set.Cleanup) -or -not (Test-FinalizationUnchanged $set.Final)) {
            $errors.Add([pscustomobject]@{ Journal=$set.Journal; Folder=$set.FolderPath; Reason='Source or cleanup journal changed during audit.' })
        }
    }
    if ($reports.Count) { $reports | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'quarantine-id-audit.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    if ($details.Count) { $details | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'discrepancies.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    else { 'Journal;Folder;StoreID;State;JournalState;EntryID' | Set-Content -LiteralPath (Join-Path $OutputDirectory 'discrepancies.csv') -Encoding UTF8 }
    if ($errors.Count) { $errors | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'errors.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    if ($skips.Count) { $skips | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'skip-correlations.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    $reports | Format-Table Folder,HistoricalMoved,CleanupAbsent,ExpectedMoved,MatchedMoved,LiveCount,Missing,Unjournalled,Pending,CleanupResidue,CleanupPending,ChildFolders -Wrap -AutoSize | Out-Host
    $total=@{ HistoricalMoved=0; CleanupCompleted=0; CleanupAbsent=0; CleanupResidue=0; CleanupPending=0; ExceptionCompleted=0; ExceptionResidue=0; ExceptionPending=0; FolderRetired=0; FolderRemovalPending=0; ExpectedMoved=0; ExpectedCopyOnly=0; MatchedMoved=0; MatchedCopyOnly=0; LiveCount=0; Missing=0; Unjournalled=0; Pending=0; ChildFolders=0 }
    foreach ($row in $reports) { foreach ($key in @($total.Keys)) { $total[$key]+=[long]$row.$key } }
    $skipMatch=@($skips | Where-Object { $_.Status -ceq 'UniqueJournalMatch' }).Count
    @(
        "Проверено папок по выбранным журналам: $($reports.Count) / $($sets.Count)",
        "По исходным журналам Moved: $($total.HistoricalMoved)"
        "Очистка завершена по журналам: $($total.CleanupCompleted); этих ID больше нет в карантине: $($total.CleanupAbsent)"
        "После завершённой очистки ID всё ещё в карантине: $($total.CleanupResidue)"
        "Незавершённых операций очистки: $($total.CleanupPending)"
        "Ожидается Moved после очистки: $($total.ExpectedMoved); ID подтверждены: $($total.MatchedMoved)",
        "По журналам CopyOnly: $($total.ExpectedCopyOnly); ID подтверждены: $($total.MatchedCopyOnly)",
        "Фактических элементов: $($total.LiveCount)",
        "Отсутствуют учтённые ID: $($total.Missing)",
        "Неучтённых ID: $($total.Unjournalled)",
        "Незавершённых операций: $($total.Pending)"
        "Неучтённых копий обработано отдельным журналом: $($total.ExceptionCompleted); повторно обнаружено: $($total.ExceptionResidue); незавершено: $($total.ExceptionPending)"
        "Пустых карантинов убрано из корня: $($total.FolderRetired); незавершённое перемещение папок: $($total.FolderRemovalPending)",
        "Дочерних папок (не проверялись): $($total.ChildFolders)",
        "Пропуски с единственным совпадением старого ID и пути в выбранных журналах: $skipMatch / $($skips.Count)",
        "Ошибок: $($errors.Count)",
        'Учтены завершённые записи *.cleanup.csv, но не проверено текущее наличие писем в корзине. Совпадение ID не подтверждает сохранность содержимого или оригиналов.',
        'Не является разрешением на удаление. Почта и исходные журналы не изменялись.',
        "Отчёты: $OutputDirectory"
    ) | Tee-Object -FilePath (Join-Path $OutputDirectory 'summary.txt') | ForEach-Object { Write-Host $_ }
} finally { Release-Com $ns; Release-Com $outlook }
