# Console decisions. Enter, EOF and every value other than the exact affirmative
# number mean no. No unattended defaults for mailbox-changing operations.
function Test-AuditConfirmation([AllowNull()][string]$Answer) {
    return ($null -ne $Answer -and $Answer.Trim() -ceq '1')
}
function Confirm-AuditAction([string]$Action) {
    Write-Host $Action -ForegroundColor Yellow
    Write-Host ' [1] Да'
    Write-Host ' [0] Нет (Enter)'
    return (Test-AuditConfirmation (Read-Host 'Выбор'))
}
# 0 is unlimited in the public interface; -1 is an exhausted finite budget.
function Get-RemainingMoveLimit([int]$Limit,[int]$Moved) {
    if ($Limit -lt 0 -or $Moved -lt 0 -or ($Limit -gt 0 -and $Moved -gt $Limit)) { throw 'Invalid move budget.' }
    if ($Limit -eq 0) { return 0 }
    if ($Moved -eq $Limit) { return -1 }
    return ($Limit-$Moved)
}
function Get-FinalizationAction([AllowNull()][string]$Answer) {
    $choice=if ($null -eq $Answer) { '' } else { $Answer.Trim() }
    return [pscustomobject]@{
        Exceptions=($choice -cin @('1','2'))
        Folders=($choice -cin @('1','3'))
    }
}
# A cleanup workflow may proceed only after an explicit success/no-work outcome.
function Test-AuditCleanupContinuation($Outcome) {
    if ($null -eq $Outcome -or 'State' -notin $Outcome.PSObject.Properties.Name -or 'Moved' -notin $Outcome.PSObject.Properties.Name) { return $false }
    $count=0
    return ($Outcome.State -cin @('Completed','NoEligible') -and [int]::TryParse([string]$Outcome.Moved,[ref]$count) -and $count -ge 0 -and ($Outcome.State -cne 'NoEligible' -or $count -eq 0))
}

# A fresh quarantine run can only offer the next stage after a complete ID
# audit. An unexpected extra, CopyOnly, missing record or pending operation
# requires the separate quarantine workflow instead.
function Test-FreshQuarantineAudit([object[]]$Rows,[int]$ExpectedFolders,[int]$ExpectedMoved,[bool]$HasErrors) {
    if ($HasErrors -or $ExpectedFolders -le 0 -or $ExpectedMoved -le 0 -or $Rows.Count -ne $ExpectedFolders) { return $false }
    $required=@('HistoricalMoved','ExpectedMoved','MatchedMoved','LiveCount','Missing','Unjournalled','Pending','ExpectedCopyOnly','ChildFolders','CleanupResidue','CleanupPending','ExceptionResidue','ExceptionPending','FolderRemovalPending','FolderRetired')
    $total=0L
    foreach ($r in $Rows) {
        foreach ($field in $required) {
            if ($field -notin $r.PSObject.Properties.Name) { return $false }
            $number=0L
            if (-not [long]::TryParse([string]$r.$field,[ref]$number) -or $number -lt 0) { return $false }
        }
        foreach ($field in @('Missing','Unjournalled','Pending','ExpectedCopyOnly','ChildFolders','CleanupResidue','CleanupPending','ExceptionResidue','ExceptionPending','FolderRemovalPending','FolderRetired')) {
            if ([long]$r.$field -ne 0) { return $false }
        }
        if ([long]$r.HistoricalMoved -ne [long]$r.ExpectedMoved -or [long]$r.ExpectedMoved -ne [long]$r.MatchedMoved -or [long]$r.LiveCount -ne [long]$r.MatchedMoved) { return $false }
        $total += [long]$r.MatchedMoved
    }
    return ($total -eq $ExpectedMoved)
}
# Group numbers are local to plans. Match external unresolved operations by
# same-store Message-ID and exact old/keeper identities. Missing Message-ID
# protects the whole affected store; a missing store cannot be safely scoped.
function Test-CrossRunProtectedRow($Row,[object[]]$Pending) {
    foreach ($r in $Pending) {
        if ([string]::IsNullOrWhiteSpace([string]$r.StoreID)) { throw 'Unresolved operation has no store identity.' }
        if ($r.StoreID -ine $Row.StoreID) { continue }
        if ([string]::IsNullOrWhiteSpace([string]$r.MessageID) -or $r.MessageID -ieq $Row.MessageID) { return $true }
        foreach ($pendingField in @('OldEntryID','KeepEntryID')) {
            if ($pendingField -notin $r.PSObject.Properties.Name) { continue }
            $id=[string]$r.$pendingField
            if (-not $id) { continue }
            foreach ($planField in @('EntryID','KeepEntryID')) {
                if ($planField -in $Row.PSObject.Properties.Name -and [string]$Row.$planField -ieq $id) { return $true }
            }
        }
    }
    return $false
}
function Test-CrossRunPendingOverlap([object[]]$Plan,[object[]]$Pending) {
    foreach ($r in $Plan) { if (Test-CrossRunProtectedRow $r $Pending) { return $true } }
    return $false
}
# Protect the entire local group and same-store Message-ID when any row is
# related. Never compare group numbers across independent source plans.
function Get-CrossRunPlanPartition([object[]]$Plan,[object[]]$Pending) {
    $groups=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $messages=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $Plan) {
        if (Test-CrossRunProtectedRow $r $Pending) {
            $prefix=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID
            [void]$groups.Add($prefix+$r.Group)
            [void]$messages.Add($prefix+$r.MessageID)
        }
    }
    do {
        $changed=$false
        foreach ($r in $Plan) {
            $prefix=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID
            if ($groups.Contains($prefix+$r.Group) -or $messages.Contains($prefix+$r.MessageID)) {
                if ($groups.Add($prefix+$r.Group)) { $changed=$true }
                if ($messages.Add($prefix+$r.MessageID)) { $changed=$true }
            }
        }
    } while ($changed)
    $allowed=[System.Collections.Generic.List[object]]::new()
    $deferred=[System.Collections.Generic.List[object]]::new()
    foreach ($r in $Plan) {
        $prefix=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID
        if ($groups.Contains($prefix+$r.Group) -or $messages.Contains($prefix+$r.MessageID)) { $deferred.Add($r) }
        else { $allowed.Add($r) }
    }
    return [pscustomobject]@{ Allowed=$allowed.ToArray(); Deferred=$deferred.ToArray() }
}
