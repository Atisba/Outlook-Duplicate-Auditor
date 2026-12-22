# Durable, separate evidence for unknown copies and empty-folder removal.
# Never add synthetic Moved rows to a historical quarantine journal.
function Get-FinalizationFolderKey($Row) {
    return Get-CleanupIdentityKey ([string]$Row.StoreID) ([string]$Row.QuarantineFolderID)
}
function Get-FinalizationItemKey($Row) {
    return Get-CleanupIdentityKey ([string]$Row.StoreID) ([string]$Row.QuarantineEntryID)
}
function Test-FinalizationFingerprint([string]$Value) {
    try { $bytes=[Convert]::FromBase64String($Value); return ($bytes.Length -eq 32 -and [Convert]::ToBase64String($bytes) -ceq $Value) }
    catch { return $false }
}
function Read-FinalizationState([string]$SourceJournal,$Journal) {
    $folders=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    $known=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in @(@($Journal.Completed)+@($Journal.CopyOnly)+@($Journal.Pending))) {
        $key=Get-FinalizationFolderKey $r
        if ($folders.ContainsKey($key)) {
            if ($folders[$key].Quarantine -cne $r.Quarantine -or $folders[$key].StoreID -cne $r.StoreID) { throw 'Conflicting quarantine folder identity.' }
        } else { $folders.Add($key,$r) }
        if ($r.State -cin @('Moved','CopyOnly')) {
            if (-not $known.Add((Get-CleanupIdentityKey $r.StoreID $r.NewEntryID))) { throw 'Duplicate known quarantine identity.' }
        }
    }
    $path=$SourceJournal+'.finalization.csv'
    $hash=Get-CleanupLedgerHash $path
    $state=[pscustomobject]@{
        Path=$path; Hash=$hash; SourceJournal=$SourceJournal; Folders=$folders; Known=$known
        Exceptions=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
        Retired=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
        Pending=$null
    }
    if (-not $hash) { return $state }
    $rows=@(Import-Csv -LiteralPath $path -Delimiter ';' -Encoding UTF8)
    if (-not $rows.Count) { throw "Пустой журнал завершения: $path" }
    $fields=@('Time','State','SourceJournal','StoreID','QuarantineFolderID','Quarantine','QuarantineEntryID','MessageID','Fingerprint','KeeperEntryID','KeeperFolderID','KeeperFolder','DestinationFolderID','DestinationFolder','DeletedEntryID')
    foreach ($field in $fields) { if ($field -notin $rows[0].PSObject.Properties.Name) { throw "Missing finalization field $field" } }
    $compareFields=@($fields | Where-Object { $_ -cnotin @('Time','State','DeletedEntryID') })
    foreach ($r in $rows) {
        $folderKey=Get-FinalizationFolderKey $r
        if ($r.SourceJournal -cne $SourceJournal -or -not $folders.ContainsKey($folderKey) -or
            $folders[$folderKey].Quarantine -cne $r.Quarantine -or $folders[$folderKey].StoreID -cne $r.StoreID -or
            $folders[$folderKey].QuarantineFolderID -cne $r.QuarantineFolderID) { throw 'Finalization record does not bind to source folder.' }
        $itemKey=Get-FinalizationItemKey $r
        if ($r.State -cin @('BeforeExceptionMove','ExceptionMovedToDeleted')) {
            if ($state.Retired.ContainsKey($folderKey) -or -not $r.QuarantineEntryID -or $known.Contains($itemKey) -or
                -not $r.MessageID -or -not (Test-FinalizationFingerprint $r.Fingerprint) -or
                -not $r.KeeperEntryID -or $r.KeeperEntryID -ieq $r.QuarantineEntryID -or
                -not $r.KeeperFolderID -or -not $r.KeeperFolder -or (Test-QuarantinePath -FolderPath $r.KeeperFolder) -or
                -not $r.DestinationFolderID -or -not $r.DestinationFolder -or
                $r.KeeperFolderID -ieq $r.DestinationFolderID -or $r.QuarantineFolderID -ieq $r.DestinationFolderID) { throw 'Invalid exception move evidence.' }
        } elseif ($r.State -cin @('BeforeFolderRemoval','FolderRemovedFromRoot')) {
            foreach ($field in @('QuarantineEntryID','MessageID','Fingerprint','KeeperEntryID','KeeperFolderID','KeeperFolder')) {
                if ($r.$field) { throw 'Folder removal has unexpected item evidence.' }
            }
            if (-not $r.DestinationFolderID -or -not $r.DestinationFolder -or $r.QuarantineFolderID -ieq $r.DestinationFolderID) { throw 'Folder removal destination is invalid.' }
        } else { throw "Unknown finalization state: $($r.State)" }
        if ($r.State -cin @('BeforeExceptionMove','BeforeFolderRemoval')) {
            if ($null -ne $state.Pending -or $state.Retired.ContainsKey($folderKey) -or $state.Exceptions.ContainsKey($itemKey) -or $r.DeletedEntryID) { throw 'Repeated or incomplete finalization operation.' }
            $state.Pending=$r
        } else {
            if ($null -eq $state.Pending) { throw 'Finalization completion without before row.' }
            $expected=if ($state.Pending.State -ceq 'BeforeExceptionMove') { 'ExceptionMovedToDeleted' } else { 'FolderRemovedFromRoot' }
            if ($r.State -cne $expected) { throw 'Mismatched finalization operation.' }
            foreach ($field in $compareFields) {
                if ([string]$r.$field -cne [string]$state.Pending.$field) { throw "Finalization pair differs: $field" }
            }
            if ($r.State -ceq 'ExceptionMovedToDeleted') {
                if (-not $r.DeletedEntryID) { throw 'Destination item identity missing.' }
                $state.Exceptions.Add($itemKey,$r)
            } else { if (-not $r.DeletedEntryID) { throw 'Destination folder identity missing.' }; $state.Retired.Add($folderKey,$r) }
            $state.Pending=$null
        }
    }
    if ((Get-CleanupLedgerHash $path) -cne $hash) { throw 'Finalization journal changed while reading.' }
    return $state
}
function Test-FinalizationUnchanged($State) {
    try { return ((Get-CleanupLedgerHash $State.Path) -ceq $State.Hash) } catch { return $false }
}
function Get-FinalizationFolderStatus($State,$FolderRow) {
    $key=Get-FinalizationFolderKey $FolderRow
    if ($State.Retired.ContainsKey($key)) { return 'Retired' }
    if ($null -ne $State.Pending -and $State.Pending.State -ceq 'BeforeFolderRemoval' -and (Get-FinalizationFolderKey $State.Pending) -ieq $key) { return 'Pending' }
    return 'Active'
}
function Get-FinalizationExceptionStatus($State,$FolderRow,[string]$EntryID) {
    $key=Get-CleanupIdentityKey $FolderRow.StoreID $EntryID
    if ($State.Exceptions.ContainsKey($key)) { return 'Completed' }
    if ($null -ne $State.Pending -and $State.Pending.State -ceq 'BeforeExceptionMove' -and (Get-FinalizationItemKey $State.Pending) -ieq $key) { return 'Pending' }
    return 'Unjournalled'
}
function Test-FinalizationExceptionCandidate($Row,$State,[object[]]$Plan,[object[]]$Pending) {
    if ($Row.Kind -cne 'Unjournalled' -or $Row.SnapshotState -cne 'Read' -or $Row.EquivalentState -cne 'EquivalentFound' -or
        $Row.MatchingPendingCount -ne '0' -or -not $Row.EntryID -or -not $Row.MessageID -or
        -not (Test-FinalizationFingerprint $Row.Fingerprint) -or -not $Row.EquivalentEntryID -or -not $Row.EquivalentFolderID -or -not $Row.EquivalentFolder -or
        $Row.EquivalentEntryID -ieq $Row.EntryID -or (Test-QuarantinePath -FolderPath $Row.EquivalentFolder) -or
        $Row.Journal -cne $State.SourceJournal -or $null -ne $State.Pending) { return $false }
    $key=Get-FinalizationFolderKey $Row
    $itemKey=Get-CleanupIdentityKey $Row.StoreID $Row.EntryID
    if (-not $State.Folders.ContainsKey($key) -or $State.Folders[$key].Quarantine -cne $Row.Quarantine -or
        $State.Folders[$key].StoreID -cne $Row.StoreID -or $State.Folders[$key].QuarantineFolderID -cne $Row.QuarantineFolderID -or $State.Known.Contains($itemKey) -or
        $State.Exceptions.ContainsKey($itemKey) -or $State.Retired.ContainsKey($key)) { return $false }
    $matches=@($Plan | Where-Object { $_.StoreID -ceq $Row.StoreID -and $_.MessageID -ceq $Row.MessageID -and $_.Fingerprint -ceq $Row.Fingerprint })
    if (-not $matches.Count) { return $false }
    foreach ($p in $Pending) {
        if ($p.StoreID -ceq $Row.StoreID -and ($p.MessageID -ceq $Row.MessageID -or @($matches | Where-Object { $_.Group -ceq $p.Group }).Count)) { return $false }
    }
    return $true
}
function New-FinalizationRow($FolderRow,[string]$Journal,[string]$State) {
    return [ordered]@{
        Time=(Get-Date).ToString('o'); State=$State; SourceJournal=$Journal; StoreID=$FolderRow.StoreID
        QuarantineFolderID=$FolderRow.QuarantineFolderID; Quarantine=$FolderRow.Quarantine
        QuarantineEntryID=''; MessageID=''; Fingerprint=''; KeeperEntryID=''; KeeperFolderID=''; KeeperFolder=''
        DestinationFolderID=''; DestinationFolder=''; DeletedEntryID=''
    }
}
