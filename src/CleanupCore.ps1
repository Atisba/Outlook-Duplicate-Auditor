# Pure guards and write-ahead logging for cleanup. Never change Outlook here.
function Get-CleanupIdentityKey([string]$StoreID,[string]$EntryID) {
    return ($StoreID.Length.ToString()+':'+$StoreID+$EntryID)
}
function Test-CleanupProtectedPlanRow($PlanRow,[object[]]$Pending) {
    foreach ($r in $Pending) {
        if ($r.StoreID -ceq $PlanRow.StoreID -and
            ($r.MessageID -ceq $PlanRow.MessageID -or [string]$r.Group -ceq [string]$PlanRow.Group)) { return $true }
    }
    return $false
}
function Test-CleanupKeeperFolder([string]$Path,[string]$FolderID,[string]$StoreID,$Scope) {
    if ([string]::IsNullOrWhiteSpace($Path) -or [string]::IsNullOrWhiteSpace($FolderID) -or
        $StoreID -cne $Scope.StoreID -or (Test-QuarantinePath -FolderPath $Path) -or $Scope.ExcludedIDs.Contains($FolderID)) { return $false }
    foreach ($excludedPath in $Scope.ExcludedPaths) {
        if ($Path -ieq $excludedPath -or $Path.StartsWith($excludedPath+'\',[StringComparison]::OrdinalIgnoreCase)) { return $false }
    }
    # Conservative common names also protect non-default copies of special folders.
    foreach ($segment in ($Path -split '\\')) {
        if ($segment -in @('Deleted Items','Deleted Messages','Trash','Корзина','Удаленные','Удалённые','Junk E-mail','Junk Email','Junk','Spam','Спам','Нежелательная почта','Outbox','Исходящие','Drafts','Черновики','Sync Issues','Ошибки синхронизации','Проблемы синхронизации','Conflicts','Local Failures','Server Failures','RSS Feeds','RSS-каналы','RSS-каналы (только этот компьютер)','Настройка действий беседы (только этот компьютер)','Настройка быстрых действий (только этот компьютер)')) { return $false }
    }
    return $true
}
# Special case for historical scans that included Deleted Items. Returning a
# journalled copy to its original default Trash is a restoration, not proof
# that a retained normal-folder keeper exists. Never classify by name alone.
function Test-CleanupTrashReturn($PlanRow,$JournalRow,$Scope) {
    return ($null -ne $Scope -and -not [string]::IsNullOrWhiteSpace([string]$Scope.DestinationID) -and
        -not [string]::IsNullOrWhiteSpace([string]$Scope.DestinationPath) -and
        $PlanRow.StoreID -ceq $Scope.StoreID -and $JournalRow.StoreID -ceq $Scope.StoreID -and
        $PlanRow.OriginalFolderID -ceq $Scope.DestinationID -and $JournalRow.OriginalFolderID -ceq $Scope.DestinationID -and
        $PlanRow.Folder -ceq $Scope.DestinationPath -and $JournalRow.OriginalFolder -ceq $Scope.DestinationPath -and
        $PlanRow.EntryID -ceq $JournalRow.OldEntryID -and $PlanRow.KeepEntryID -ceq $JournalRow.KeepEntryID -and
        $PlanRow.MessageID -ceq $JournalRow.MessageID -and $JournalRow.State -ceq 'Moved' -and
        -not [string]::IsNullOrWhiteSpace([string]$PlanRow.KeepEntryID) -and
        -not [string]::IsNullOrWhiteSpace([string]$JournalRow.NewEntryID) -and
        $PlanRow.KeepEntryID -cne $JournalRow.NewEntryID -and $PlanRow.KeepEntryID -cne $JournalRow.OldEntryID -and
        $JournalRow.QuarantineFolderID -cne $Scope.DestinationID -and
        (Test-QuarantinePath -FolderPath ([string]$JournalRow.Quarantine)))
}
# Locator evidence is only a way to open an item. Every probe must be checked
# against the live parent, exact identity and full plan fingerprint before Move.
function Get-CleanupKeeperProbes($PlanRow,$JournalRow,$Scope,$LocatorMap) {
    if ($PlanRow.StoreID -cne $JournalRow.StoreID -or $PlanRow.StoreID -cne $Scope.StoreID) { throw 'Inconsistent keeper store.' }
    if ($PlanRow.KeepEntryID -and $PlanRow.KeepEntryID -cne $JournalRow.NewEntryID) {
        [pscustomobject]@{ EntryID=$PlanRow.KeepEntryID; Folder=''; FolderID=''; Source='Direct' }
    }
    $key=Get-CleanupIdentityKey $JournalRow.StoreID $JournalRow.NewEntryID
    if (-not $LocatorMap.ContainsKey($key)) { return }
    $matching=@($LocatorMap[$key] | Where-Object {
        $_.OldKeepEntryID -ceq $PlanRow.KeepEntryID -and $_.StoreID -ceq $PlanRow.StoreID -and
        $_.FoundEntryID -and $_.FoundEntryID -cne $JournalRow.NewEntryID -and
        (Test-CleanupKeeperFolder $_.FoundFolder $_.FoundFolderID $_.StoreID $Scope)
    })
    if ($matching.Count -eq 1) {
        $loc=$matching[0]
        [pscustomobject]@{ EntryID=$loc.FoundEntryID; Folder=$loc.FoundFolder; FolderID=$loc.FoundFolderID; Source='Equivalent' }
    }
}
function Read-CleanupLedger([string]$Path,$Known,[string]$SourceJournal) {
    $attempted=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $completed=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return [pscustomobject]@{ Attempted=$attempted; Completed=$completed; Pending=$false; PendingRow=$null }
    }
    $rows=@(Import-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8)
    if (-not $rows.Count) { throw "Пустой или незавершённый журнал очистки: $Path" }
    $required=@('State','StoreID','QuarantineEntryID','QuarantineFolderID','DestinationFolderID','DeletedEntryID','SourceJournal')
    foreach ($field in $required) { if ($field -notin $rows[0].PSObject.Properties.Name) { throw "Invalid cleanup ledger column: $field" } }
    $pending=$null
    foreach ($row in $rows) {
        $key=Get-CleanupIdentityKey $row.StoreID $row.QuarantineEntryID
        if (-not $Known.ContainsKey($key) -or $row.SourceJournal -cne $SourceJournal -or [string]::IsNullOrWhiteSpace($row.DestinationFolderID) -or
            $row.QuarantineFolderID -cne $Known[$key].QuarantineFolderID) { throw 'Cleanup ledger does not match the source quarantine journal.' }
        if ($row.State -ceq 'BeforeCleanup') {
            if ($null -ne $pending -or -not $attempted.Add($key) -or $row.DeletedEntryID) { throw 'Invalid or repeated cleanup attempt.' }
            $pending=$row
        } elseif ($row.State -ceq 'MovedToDeleted') {
            if ($null -eq $pending -or $row.StoreID -cne $pending.StoreID -or $row.QuarantineEntryID -cne $pending.QuarantineEntryID -or
                $row.QuarantineFolderID -cne $pending.QuarantineFolderID -or $row.DestinationFolderID -cne $pending.DestinationFolderID -or
                [string]::IsNullOrWhiteSpace($row.DeletedEntryID)) { throw 'Cleanup ledger has no matching before record.' }
            $completed.Add($key,$row)
            $pending=$null
        } else { throw "Unexpected cleanup ledger state: $($row.State)" }
    }
    return [pscustomobject]@{ Attempted=$attempted; Completed=$completed; Pending=($null -ne $pending); PendingRow=$pending }
}
# Read the exact colocated ledger without modifying it. A missing ledger is
# distinct from an invalid ledger. Detect input changes during both audits.
function Get-CleanupLedgerHash([string]$Path) {
    if (Test-Path -LiteralPath $Path) {
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Ожидался файл журнала очистки: $Path" }
        return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    }
    return ''
}
function Read-CleanupAuditState([string]$SourceJournal,[object[]]$MovedRows) {
    $known=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $MovedRows) {
        $known.Add((Get-CleanupIdentityKey $r.StoreID $r.NewEntryID),$r)
    }
    $path=$SourceJournal+'.cleanup.csv'
    $hash=Get-CleanupLedgerHash $path
    $ledger=Read-CleanupLedger $path $known $SourceJournal
    if ((Get-CleanupLedgerHash $path) -cne $hash) { throw 'Cleanup ledger changed while reading.' }
    return [pscustomobject]@{ Path=$path; Hash=$hash; Ledger=$ledger }
}
function Test-CleanupAuditStateUnchanged($State) {
    try { return ((Get-CleanupLedgerHash $State.Path) -ceq $State.Hash) }
    catch { return $false }
}
function Get-CleanupAuditStatus($State,$Row) {
    if ($Row.State -cne 'Moved') { return 'Outstanding' }
    $key=Get-CleanupIdentityKey $Row.StoreID $Row.NewEntryID
    if ($State.Ledger.Completed.ContainsKey($key)) { return 'Completed' }
    if ($State.Ledger.Attempted.Contains($key)) { return 'Pending' }
    return 'Outstanding'
}
# Confirmed cleanup is historical evidence, not proof the destination mail
# still exists. Residue and indeterminate cleanup are separate discrepancies.
function Compare-CleanupQuarantineIDs([object[]]$ExpectedRows,[string[]]$LiveIDs,$CleanupState) {
    $outstanding=[System.Collections.Generic.List[object]]::new()
    $completed=[System.Collections.Generic.List[object]]::new()
    $pending=[System.Collections.Generic.List[object]]::new()
    $excluded=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $live=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $LiveIDs) { if (-not $id -or -not $live.Add($id)) { throw 'Invalid or duplicate live ID.' } }
    $known=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $ExpectedRows) {
        if ($r.State -cnotin @('Moved','CopyOnly') -or -not $r.NewEntryID -or -not $known.Add($r.NewEntryID)) { throw 'Invalid or duplicate known ID.' }
        $status=Get-CleanupAuditStatus $CleanupState $r
        switch ($status) {
            'Completed' { $completed.Add($r); [void]$excluded.Add($r.NewEntryID) }
            'Pending' { $pending.Add($r); [void]$excluded.Add($r.NewEntryID) }
            default { $outstanding.Add($r) }
        }
    }
    $remainingLive=@($LiveIDs | Where-Object { -not $excluded.Contains($_) })
    $normal=Compare-QuarantineJournalIDs -ExpectedRows ($outstanding.ToArray()) -LiveIDs $remainingLive
    $residue=@($completed | Where-Object { $live.Contains($_.NewEntryID) })
    $pendingPresent=@($pending | Where-Object { $live.Contains($_.NewEntryID) })
    return [pscustomobject]@{
        ExpectedCount=$normal.ExpectedCount; LiveCount=$live.Count; MatchedMoved=$normal.MatchedMoved; MatchedCopyOnly=$normal.MatchedCopyOnly
        Missing=$normal.Missing; Extra=$normal.Extra; Outstanding=$outstanding.ToArray()
        CleanupCompleted=$completed.Count; CleanupAbsent=$completed.Count-$residue.Count; CleanupResidue=$residue
        CleanupPending=$pending.ToArray(); CleanupPendingPresent=$pendingPresent
    }
}
function Write-DurableCleanupRow($Row,[string]$Path) {
    # Persist a before record before invoking Move; do not silently retry uncertain operations.
    $lines=@($Row | ConvertTo-Csv -Delimiter ';' -NoTypeInformation)
    $stream=$null; $writer=$null
    try {
        $stream=[IO.File]::Open($Path,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::Write,[IO.FileShare]::Read)
        $empty=($stream.Length -eq 0)
        [void]$stream.Seek(0,[IO.SeekOrigin]::End)
        $writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($true),1024,$true)
        if ($empty) { $writer.WriteLine([string]$lines[0]) }
        foreach ($line in ($lines | Select-Object -Skip 1)) { $writer.WriteLine([string]$line) }
        $writer.Flush()
        $stream.Flush($true)
    } finally {
        if ($null -ne $writer) { $writer.Dispose() }
        if ($null -ne $stream) { $stream.Dispose() }
    }
}
