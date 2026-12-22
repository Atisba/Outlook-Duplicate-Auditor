#requires -Version 5.1
Set-StrictMode -Version 2.0

function Group-ByOrdinalKey {
    param([object[]]$Items, [scriptblock]$KeySelector)
    $map = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $keys = [System.Collections.Generic.List[string]]::new()
    foreach ($item in $Items) {
        $key = [string](& $KeySelector $item)
        if (-not $map.ContainsKey($key)) {
            $map.Add($key,[System.Collections.Generic.List[object]]::new())
            $keys.Add($key)
        }
        $map[$key].Add($item)
    }
    foreach ($key in $keys) {
        [pscustomobject]@{ Name=$key; Count=$map[$key].Count; Group=$map[$key].ToArray() }
    }
}

function Test-QuarantinePath {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$FolderPath)
    foreach ($segment in ($FolderPath -split '\\')) {
        if ($segment.StartsWith('OutlookDuplicateAuditor-Quarantine-', [StringComparison]::OrdinalIgnoreCase) -or
            $segment.StartsWith('Дубликаты - карантин ', [StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

function Read-DuplicateReport {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$Path)
    $rows = @(Import-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8)
    if ($rows.Count -eq 0) { return [pscustomobject]@{ Rows=@(); Groups=@() } }
    $required = @('Group','Copies','Status','Folder','MessageID','EntryID','StoreID')
    foreach ($c in $required) {
        if ($c -notin $rows[0].PSObject.Properties.Name) { throw "Missing required CSV column: $c" }
    }
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $seenRun = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $hasRunId = 'RunID' -in $rows[0].PSObject.Properties.Name
    foreach ($r in $rows) {
        foreach ($c in $required) { if ([string]::IsNullOrWhiteSpace([string]$r.$c)) { throw "Empty CSV field: $c" } }
        $copies=0; $groupNo=0
        if (-not [int]::TryParse($r.Copies,[ref]$copies) -or $copies -lt 2) { throw 'Invalid Copies value.' }
        if (-not [int]::TryParse($r.Group,[ref]$groupNo) -or $groupNo -lt 1) { throw 'Invalid Group value.' }
        if ($r.Status -cnotin @('SameID_MatchingFields','SameID_IncompleteCheck','SameID_DifferentFields')) { throw 'Unknown report status.' }
        if (-not $seen.Add($r.StoreID + '|' + $r.EntryID)) { throw 'Repeated StoreID + EntryID in report.' }
        if ($hasRunId) {
            if ([string]::IsNullOrWhiteSpace($r.RunID)) { throw 'Empty RunID in report.' }
            [void]$seenRun.Add($r.RunID)
        }
    }
    if ($hasRunId -and $seenRun.Count -ne 1) { throw 'Report mixes runs.' }
    $groups = @(Group-ByOrdinalKey $rows { param($x) $x.Group })
    foreach ($g in $groups) {
        foreach ($r in $g.Group) {
            if ([int]$r.Copies -ne $g.Count -or $r.MessageID -cne $g.Group[0].MessageID -or $r.Status -cne $g.Group[0].Status) {
                throw "Incomplete or inconsistent group: $($g.Name)"
            }
        }
    }
    return [pscustomobject]@{ Rows=$rows; Groups=$groups }
}

function Get-SameFolderGroups {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][object[]]$Rows)
    Group-ByOrdinalKey $Rows { param($x) ([string]$x.StoreID).Length.ToString() + ':' + $x.StoreID + $x.Folder } |
        Where-Object { $_.Count -gt 1 }
}

function Get-VerifiedHashGroups {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][object[]]$Snapshots)
    Group-ByOrdinalKey $Snapshots {
        param($x)
        ([string]$x.StoreID).Length.ToString() + ':' + $x.StoreID +
        ([string]$x.FolderID).Length.ToString() + ':' + $x.FolderID +
        ([string]$x.Fingerprint).Length.ToString() + ':' + $x.Fingerprint +
        $x.MessageID
    }
}

function New-VerifiedMovePlan {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$Group, [Parameter(Mandatory=$true)][object[]]$Snapshots)
    foreach ($h in @(Get-VerifiedHashGroups -Snapshots $Snapshots)) {
        if ($h.Count -lt 2) { continue }
        $known = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($snapshot in $h.Group) {
            if ([string]::IsNullOrWhiteSpace($snapshot.EntryID) -or [string]::IsNullOrWhiteSpace($snapshot.FolderID) -or
                [string]::IsNullOrWhiteSpace($snapshot.StoreID) -or [string]::IsNullOrWhiteSpace($snapshot.Fingerprint) -or
                [string]::IsNullOrWhiteSpace($snapshot.MessageID)) { throw 'Incomplete verified snapshot.' }
            if (-not $known.Add($snapshot.EntryID)) { throw 'EntryID repeated in a verified subgroup.' }
        }
        $ordered = @($h.Group | Sort-Object -Property @{Expression='Bytes';Descending=$true}, @{Expression='Received';Descending=$false}, @{Expression='EntryID';Descending=$false})
        $keep = $ordered[0]
        foreach ($duplicate in ($ordered | Select-Object -Skip 1)) {
            [pscustomobject][ordered]@{
                Group=$Group; Folder=$duplicate.Folder; StoreID=$duplicate.StoreID; OriginalFolderID=$duplicate.FolderID
                MessageID=$duplicate.MessageID; KeepEntryID=$keep.EntryID; EntryID=$duplicate.EntryID
                Fingerprint=$duplicate.Fingerprint; SizeBytes=$duplicate.Bytes
            }
        }
    }
}

function Read-VerifiedMovePlan {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$Path)
    $rows = @(Import-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8)
    if ($rows.Count -eq 0) { return }
    $required = @('Group','Folder','StoreID','OriginalFolderID','MessageID','KeepEntryID','EntryID','Fingerprint','SizeBytes')
    foreach ($c in $required) {
        if ($c -notin $rows[0].PSObject.Properties.Name) { throw "Missing plan column: $c" }
    }
    $moving = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $keepers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $rows) {
        foreach ($c in $required) { if ([string]::IsNullOrWhiteSpace([string]$r.$c)) { throw "Empty move plan field: $c" } }
        $groupNo=0; $bytes=0L
        if (-not [int]::TryParse($r.Group,[ref]$groupNo) -or $groupNo -lt 1) { throw 'Invalid plan Group value.' }
        if (-not [long]::TryParse($r.SizeBytes,[ref]$bytes) -or $bytes -lt 0) { throw 'Invalid plan SizeBytes.' }
        try { $hashBytes = [Convert]::FromBase64String($r.Fingerprint) }
        catch { throw 'Invalid fingerprint encoding.' }
        if ($hashBytes.Length -ne 32 -or [Convert]::ToBase64String($hashBytes) -cne $r.Fingerprint) { throw 'Invalid SHA-256 fingerprint.' }
        if (Test-QuarantinePath -FolderPath $r.Folder) { throw 'A planned source is itself a quarantine folder.' }
        $prefix = ([string]$r.StoreID).Length.ToString() + ':' + $r.StoreID
        if (-not $moving.Add($prefix+$r.EntryID)) { throw 'Duplicate move target in plan.' }
        [void]$keepers.Add($prefix+$r.KeepEntryID)
    }
    if ($moving.Overlaps($keepers)) { throw 'Plan tries to move a designated keeper.' }
    $rows
}

function Write-ResumePlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][object[]]$Rows,
        [Parameter(Mandatory=$true)][string]$ExcludedStoreID,
        [Parameter(Mandatory=$true)][string]$ExcludedEntryID,
        [Parameter(Mandatory=$true)][string]$Path
    )
    if (Test-Path -LiteralPath $Path) { throw 'Resume plan already exists.' }
    $excluded=@($Rows | Where-Object { $_.StoreID -ceq $ExcludedStoreID -and $_.EntryID -ceq $ExcludedEntryID })
    if ($excluded.Count -ne 1) { throw 'Resume plan must exclude exactly one verified candidate.' }
    $kept=@($Rows | Where-Object { -not ($_.StoreID -ceq $ExcludedStoreID -and $_.EntryID -ceq $ExcludedEntryID) })
    $draft=$Path+'.pending'
    if (Test-Path -LiteralPath $draft) { throw 'Resume plan staging path already exists.' }
    if ($kept.Count) { $kept | Export-Csv -LiteralPath $draft -Delimiter ';' -Encoding UTF8 -NoTypeInformation }
    else { 'Group;Folder;StoreID;OriginalFolderID;MessageID;KeepEntryID;EntryID;Fingerprint;SizeBytes' | Set-Content -LiteralPath $draft -Encoding UTF8 }
    $validated=@(Read-VerifiedMovePlan -Path $draft)
    if ($validated.Count -ne ($Rows.Count-1)) { throw 'Resume plan validation failed.' }
    Move-Item -LiteralPath $draft -Destination $Path
    return $Path
}

# Produce only a filtered plan. A deferred transaction remains unresolved in the original journal.
function Write-DeferredResumePlan {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][object[]]$Rows,$Journal,$Resolution,[Parameter(Mandatory=$true)][string]$OutputDirectory)
    if ($Journal.Pending.Count -ne 1 -or $Resolution.Status -cne 'Deferred' -or
        $Resolution.Reason -cnotin @('MessageIDMismatch','MessageIDUnavailable') -or
        $Resolution.LiveCount -ne ($Resolution.KnownCount+1) -or [string]::IsNullOrWhiteSpace($Resolution.UnknownEntryID)) {
        throw 'Deferred plan requires one unresolved transaction and one verified extra quarantine identity.'
    }
    $p=$Journal.Pending[0]
    $pendingRows=@($Rows | Where-Object { $_.StoreID -ceq $p.StoreID -and $_.EntryID -ceq $p.OldEntryID })
    if ($pendingRows.Count -ne 1 -or $pendingRows[0].Group -cne $p.Group -or
        $pendingRows[0].MessageID -cne $p.MessageID -or $pendingRows[0].KeepEntryID -cne $p.KeepEntryID -or
        $pendingRows[0].OriginalFolderID -cne $p.OriginalFolderID -or $pendingRows[0].Folder -cne $p.OriginalFolder) {
        throw 'Deferred transaction does not match the selected plan.'
    }
    if ($Resolution.Reason -ceq 'MessageIDMismatch' -and
        ([string]::IsNullOrWhiteSpace($Resolution.ObservedMessageID) -or $Resolution.ObservedMessageID -ceq $p.MessageID)) { throw 'Invalid mismatch evidence.' }
    if ($Resolution.Reason -ceq 'MessageIDUnavailable' -and -not [string]::IsNullOrWhiteSpace($Resolution.ObservedMessageID)) { throw 'Invalid unavailable Message-ID evidence.' }
    $settled=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in (@($Journal.Completed)+@($Journal.CopyOnly))) {
        [void]$settled.Add(([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.OldEntryID)
    }
    $kept=[System.Collections.Generic.List[object]]::new()
    $excluded=[System.Collections.Generic.List[object]]::new()
    foreach ($r in $Rows) {
        $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.EntryID
        $reason=''
        if ($settled.Contains($key)) { $reason='PreviouslyJournalled' }
        elseif ($r.StoreID -ieq $p.StoreID) {
            if ($Resolution.Reason -ceq 'MessageIDUnavailable') { $reason='StoreDeferred:UnknownMessageID' }
            elseif ($r.Group -ceq $p.Group -or $r.MessageID -ieq $p.MessageID -or
                $r.EntryID -ieq $p.OldEntryID -or $r.KeepEntryID -ieq $p.OldEntryID) { $reason='PendingGroup' }
            elseif ($r.MessageID -ieq $Resolution.ObservedMessageID -or $r.EntryID -ieq $Resolution.UnknownEntryID -or
                $r.KeepEntryID -ieq $Resolution.UnknownEntryID) { $reason='UnidentifiedQuarantineItem' }
        }
        if ($reason) {
            $excluded.Add([pscustomobject][ordered]@{ Group=$r.Group; StoreID=$r.StoreID; EntryID=$r.EntryID; Reason=$reason })
        } else { $kept.Add($r) }
    }
    if ($kept.Count+$excluded.Count -ne $Rows.Count -or $excluded.Count -eq 0) { throw 'Deferred plan partition failed.' }
    $resumePath=Join-Path $OutputDirectory 'resume-plan.csv'
    $excludedPath=Join-Path $OutputDirectory 'deferred-excluded.csv'
    $evidencePath=Join-Path $OutputDirectory 'deferred-evidence.csv'
    $draft=$resumePath+'.pending'
    $excludedDraft=$excludedPath+'.pending'
    $evidenceDraft=$evidencePath+'.pending'
    foreach ($path in @($resumePath,$excludedPath,$evidencePath,$draft,$excludedDraft,$evidenceDraft)) {
        if (Test-Path -LiteralPath $path) { throw 'Deferred output path already exists.' }
    }
    if ($kept.Count) {
        $kept | Export-Csv -LiteralPath $draft -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        $validated=@(Read-VerifiedMovePlan -Path $draft)
        if ($validated.Count -ne $kept.Count) { throw 'Deferred plan failed validation.' }
    }
    $excluded | Export-Csv -LiteralPath $excludedDraft -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    [pscustomobject][ordered]@{
        Status='Unresolved'; Reason=$Resolution.Reason; StoreID=$p.StoreID; Group=$p.Group
        OriginalFolderID=$p.OriginalFolderID; OldEntryID=$p.OldEntryID; KeepEntryID=$p.KeepEntryID
        ExpectedMessageID=$p.MessageID; QuarantineFolderID=$p.QuarantineFolderID
        UnknownEntryID=$Resolution.UnknownEntryID; ObservedMessageID=$Resolution.ObservedMessageID
        KnownCount=$Resolution.KnownCount; LiveCount=$Resolution.LiveCount
    } | Export-Csv -LiteralPath $evidenceDraft -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Move-Item -LiteralPath $excludedDraft -Destination $excludedPath
    Move-Item -LiteralPath $evidenceDraft -Destination $evidencePath
    if ($kept.Count) { Move-Item -LiteralPath $draft -Destination $resumePath } else { $resumePath='' }
    return [pscustomobject]@{ ResumePath=$resumePath; ExcludedPath=$excludedPath; EvidencePath=$evidencePath; RemainingCount=$kept.Count; ExcludedCount=$excluded.Count }
}

function Get-RecentVerificationPlans {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$Root,
        [ValidateRange(1,100)][int]$Limit=5,[switch]$All
    )
    if (-not (Test-Path -LiteralPath $Root -PathType Container)) { return }
    $found = @()
    foreach ($directory in (Get-ChildItem -LiteralPath $Root -Directory -ErrorAction SilentlyContinue)) {
        if ($directory.Name -notlike 'OutlookDuplicateAudit-*' -and $directory.Name -notlike 'OutlookVerify-*') { continue }
        foreach ($candidate in @((Join-Path $directory.FullName 'verification\plan.csv'),(Join-Path $directory.FullName 'plan.csv'),(Join-Path $directory.FullName 'recovery\resume-plan.csv'),(Join-Path $directory.FullName 'quarantine\resume-plan.csv'),(Join-Path $directory.FullName 'verification\resume-plan.csv'),(Join-Path $directory.FullName 'resume-plan.csv'))) {
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { $found += Get-Item -LiteralPath $candidate }
        }
    }
    $sorted = @($found | Sort-Object -Property LastWriteTimeUtc -Descending)
    if ($All) { $sorted } else { $sorted | Select-Object -First $Limit }
}

function Get-RecentDiscoveryReports {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$Root,
        [ValidateRange(1,100)][int]$Limit=5
    )
    if (-not (Test-Path -LiteralPath $Root -PathType Container)) { return }
    $found = @()
    foreach ($directory in (Get-ChildItem -LiteralPath $Root -Directory -ErrorAction SilentlyContinue)) {
        if ($directory.Name -notlike 'OutlookDuplicateAudit-*' -and $directory.Name -notlike 'OutlookDuplicates-*') { continue }
        foreach ($candidate in @((Join-Path $directory.FullName 'scan\duplicates.csv'),(Join-Path $directory.FullName 'duplicates.csv'))) {
            if (Test-Path -LiteralPath $candidate -PathType Leaf) {
                $found += Get-Item -LiteralPath $candidate
            }
        }
    }
    $found | Sort-Object -Property LastWriteTimeUtc -Descending | Select-Object -First $Limit
}

function Read-QuarantineJournal {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$Path,[switch]$InferMissingPendingDestination)
    $rows = @(Import-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8)
    if ($rows.Count -eq 0) { return [pscustomobject]@{ Completed=@(); CopyOnly=@(); Pending=@(); Rows=@(); InferredPendingDestination=$false } }
    $required = @('Time','State','Group','StoreID','OriginalFolder','OriginalFolderID','OldEntryID','KeepEntryID','NewEntryID','MessageID','Quarantine','QuarantineFolderID')
    foreach ($c in $required) {
        if ($c -notin $rows[0].PSObject.Properties.Name) { throw "Missing journal column: $c" }
    }
    # Only reconciliation may infer missing destination metadata, only on the final pending row.
    # A quarantine run creates one folder per store. Every earlier completed entry for that store
    # must agree on BOTH path and ID. Never infer from a different store or override a nonempty value.
    $inferred=$false
    $last=$rows[-1]
    if ($InferMissingPendingDestination -and $last.State -ceq 'BeforeMove' -and
        ([string]::IsNullOrWhiteSpace($last.Quarantine) -or [string]::IsNullOrWhiteSpace($last.QuarantineFolderID))) {
        if ([string]::IsNullOrWhiteSpace($last.StoreID)) { throw 'Pending journal has no StoreID.' }
        $prior=@($rows | Where-Object { $_.State -cin @('Moved','CopyOnly') -and $_.StoreID -ceq $last.StoreID })
        if ($prior.Count -eq 0) { throw 'No completed same-store entries to infer the pending quarantine destination.' }
        $path=$prior[0].Quarantine
        $id=$prior[0].QuarantineFolderID
        if ([string]::IsNullOrWhiteSpace($path) -or [string]::IsNullOrWhiteSpace($id) -or
            -not (Test-QuarantinePath -FolderPath $path)) { throw 'Invalid prior quarantine destination.' }
        foreach ($entry in $prior) {
            if ($entry.Quarantine -cne $path -or $entry.QuarantineFolderID -cne $id) {
                throw 'Multiple or inconsistent previous destinations in the same store; inference prohibited.'
            }
        }
        if ((-not [string]::IsNullOrWhiteSpace($last.Quarantine) -and $last.Quarantine -cne $path) -or
            (-not [string]::IsNullOrWhiteSpace($last.QuarantineFolderID) -and $last.QuarantineFolderID -cne $id)) {
            throw 'Nonempty pending destination conflicts with earlier records.'
        }
        $last.Quarantine=$path
        $last.QuarantineFolderID=$id
        $inferred=$true
    }
    $identityFields = @('Group','StoreID','OriginalFolder','OriginalFolderID','OldEntryID','KeepEntryID','MessageID','Quarantine','QuarantineFolderID')
    $oldIDs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $newIDs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $completed = [System.Collections.Generic.List[object]]::new()
    $copyOnly = [System.Collections.Generic.List[object]]::new()
    $pending = $null
    foreach ($r in $rows) {
        foreach ($c in ($required | Where-Object { $_ -ne 'NewEntryID' })) {
            if ([string]::IsNullOrWhiteSpace([string]$r.$c)) { throw "Empty journal field: $c" }
        }
        if ((Test-QuarantinePath -FolderPath $r.OriginalFolder) -or -not (Test-QuarantinePath -FolderPath $r.Quarantine)) {
            throw 'Invalid original/quarantine folder paths in journal.'
        }
        if ($r.OriginalFolderID -ieq $r.QuarantineFolderID -or $r.OldEntryID -ieq $r.KeepEntryID) {
            throw 'Invalid original folder or keeper identity in journal.'
        }
        $prefix = ([string]$r.StoreID).Length.ToString() + ':' + $r.StoreID
        switch -CaseSensitive ($r.State) {
            'BeforeMove' {
                if ($null -ne $pending -or -not [string]::IsNullOrWhiteSpace($r.NewEntryID)) {
                    throw 'Invalid or overlapping BeforeMove records.'
                }
                if (-not $oldIDs.Add($prefix+$r.OldEntryID)) { throw 'Duplicate original moving item in journal.' }
                $pending = $r
            }
            'Moved' {
                if ($null -eq $pending -or [string]::IsNullOrWhiteSpace($r.NewEntryID)) { throw 'Moved record without matching BeforeMove.' }
                foreach ($c in $identityFields) {
                    if ($pending.$c -cne $r.$c) { throw "BeforeMove/Moved mismatch: $c" }
                }
                if (-not $newIDs.Add($prefix+$r.NewEntryID)) { throw 'Ambiguous duplicate quarantined item ID.' }
                $completed.Add($r)
                $pending = $null
            }
            'CopyOnly' {
                if ($null -eq $pending -or [string]::IsNullOrWhiteSpace($r.NewEntryID)) { throw 'CopyOnly record without matching BeforeMove.' }
                foreach ($c in $identityFields) {
                    if ($pending.$c -cne $r.$c) { throw "BeforeMove/CopyOnly mismatch: $c" }
                }
                if (-not $newIDs.Add($prefix+$r.NewEntryID)) { throw 'Ambiguous duplicate quarantined item ID.' }
                $copyOnly.Add($r)
                $pending = $null
            }
            default { throw "Unsupported quarantine journal state: $($r.State)" }
        }
    }
    $unresolved = @()
    if ($null -ne $pending) { $unresolved = @($pending) }
    return [pscustomobject]@{ Completed=$completed.ToArray(); CopyOnly=$copyOnly.ToArray(); Pending=$unresolved; Rows=$rows; InferredPendingDestination=$inferred }
}

function Get-MoveEvidence {
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()][string[]]$KnownQuarantineIDs,
        [AllowEmptyCollection()][string[]]$LiveQuarantineIDs,
        [AllowEmptyCollection()][string[]]$LiveSourceIDs,
        [Parameter(Mandatory=$true)][string]$OldEntryID
    )
    $known=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $live=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $source=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $KnownQuarantineIDs) { if ([string]::IsNullOrWhiteSpace($id) -or -not $known.Add($id)) { throw 'Invalid known quarantine IDs.' } }
    foreach ($id in $LiveQuarantineIDs) { if ([string]::IsNullOrWhiteSpace($id) -or -not $live.Add($id)) { throw 'Invalid live quarantine IDs.' } }
    foreach ($id in $LiveSourceIDs) { if ([string]::IsNullOrWhiteSpace($id) -or -not $source.Add($id)) { throw 'Invalid live source IDs.' } }
    if (-not $known.IsSubsetOf($live)) { throw 'Quarantine is missing previously journalled items; manual review required.' }
    $unknown=@($LiveQuarantineIDs | Where-Object { -not $known.Contains($_) })
    $sourcePresent=$source.Contains($OldEntryID)
    if ($unknown.Count -eq 1 -and -not $sourcePresent) {
        return [pscustomobject]@{ Status='MovedCandidate'; NewEntryID=$unknown[0] }
    }
    if ($unknown.Count -eq 1 -and $sourcePresent) {
        return [pscustomobject]@{ Status='CopyCandidate'; NewEntryID=$unknown[0] }
    }
    if ($unknown.Count -eq 0 -and $sourcePresent) {
        return [pscustomobject]@{ Status='NotMovedCandidate'; NewEntryID='' }
    }
    throw "Ambiguous move evidence: unknown quarantine entries $($unknown.Count); old ID in source: $sourcePresent."
}

# Read-only set comparison; count equality is not proof of identity.
# Bind exact Moved identities to the ORIGINAL verified plan without guessing by Message-ID.
function Get-QuarantineVerificationBindings {
    [CmdletBinding()]
    param([AllowEmptyCollection()][object[]]$PlanRows,[AllowEmptyCollection()][object[]]$MovedRows)
    $plan=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $PlanRows) {
        $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.EntryID
        if ($plan.ContainsKey($key)) { throw 'Duplicate planned moving identity.' }
        $plan.Add($key,$r)
    }
    $seen=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $MovedRows) {
        if ($r.State -cne 'Moved') { throw 'Only completed Moved records may be bound for verification.' }
        $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.OldEntryID
        if (-not $seen.Add($key) -or -not $plan.ContainsKey($key)) { throw 'Journal target is repeated or absent from the original verified plan.' }
        $p=$plan[$key]
        if ($p.StoreID -cne $r.StoreID -or $p.EntryID -cne $r.OldEntryID -or
            $p.KeepEntryID -cne $r.KeepEntryID -or [string]$p.Group -cne [string]$r.Group -or
            $p.OriginalFolderID -cne $r.OriginalFolderID -or $p.Folder -cne $r.OriginalFolder -or
            $p.MessageID -cne $r.MessageID) { throw 'Journal/plan identity mismatch.' }
        [pscustomobject]@{ JournalRow=$r; PlanRow=$p }
    }
}

function Compare-QuarantineJournalIDs {
    [CmdletBinding()]
    param([AllowEmptyCollection()][object[]]$ExpectedRows,[AllowEmptyCollection()][string[]]$LiveIDs)
    $known=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $live=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $ExpectedRows) {
        if ($r.State -cnotin @('Moved','CopyOnly') -or [string]::IsNullOrWhiteSpace($r.NewEntryID) -or -not $known.Add($r.NewEntryID)) {
            throw 'Invalid or duplicate expected quarantine identity.'
        }
    }
    foreach ($id in $LiveIDs) {
        if ([string]::IsNullOrWhiteSpace($id) -or -not $live.Add($id)) { throw 'Invalid or duplicate live quarantine identity.' }
    }
    $missing=@($ExpectedRows | Where-Object { -not $live.Contains($_.NewEntryID) })
    $extra=@($LiveIDs | Where-Object { -not $known.Contains($_) })
    $matched=@($ExpectedRows | Where-Object { $live.Contains($_.NewEntryID) })
    return [pscustomobject]@{
        ExpectedCount=$known.Count; LiveCount=$live.Count
        MatchedMoved=@($matched | Where-Object { $_.State -ceq 'Moved' }).Count
        MatchedCopyOnly=@($matched | Where-Object { $_.State -ceq 'CopyOnly' }).Count
        Missing=$missing; Extra=$extra
    }
}

function Get-RecentQuarantineJournals {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$Root,[ValidateRange(1,100)][int]$Limit=5,[switch]$All)
    if (-not (Test-Path -LiteralPath $Root -PathType Container)) { return }
    $found = @()
    foreach ($directory in (Get-ChildItem -LiteralPath $Root -Directory -ErrorAction SilentlyContinue)) {
        if ($directory.Name -notlike 'OutlookDuplicateAudit-*' -and $directory.Name -notlike 'OutlookVerify-*') { continue }
        foreach ($relative in @('recovery\journal.csv','quarantine\journal.csv','verification\journal.csv','journal.csv')) {
            $candidate = Join-Path $directory.FullName $relative
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { $found += Get-Item -LiteralPath $candidate }
        }
    }
    $sorted = @($found | Sort-Object -Property LastWriteTimeUtc -Descending)
    if ($All) { $sorted } else { $sorted | Select-Object -First $Limit }
}

function Get-QuarantineTimestamp {
    param([Parameter(Mandatory=$true)][string]$Name)
    if ($Name -match '(?<stamp>[0-9]{8}-[0-9]{6})') {
        $stamp=[datetime]::MinValue
        if ([datetime]::TryParseExact($Matches.stamp,'yyyyMMdd-HHmmss',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$stamp)) {
            return $stamp.ToString('yyyy-MM-dd HH:mm:ss',[Globalization.CultureInfo]::InvariantCulture)
        }
    }
    return ''
}

# Automatic selection is deliberately conservative: no newest-file heuristic.
# Journals must be independently valid and agree on exclusive destinations;
# a full plan is suggested only when all completed moves bind exactly to it.
function Get-AutomaticQuarantineInputs {
    [CmdletBinding()]
    param([AllowEmptyCollection()][string[]]$JournalPaths,[AllowEmptyCollection()][string[]]$PlanPaths)
    $journals=[System.Collections.Generic.List[string]]::new()
    $folderPaths=[System.Collections.Generic.List[string]]::new()
    $issues=[System.Collections.Generic.List[string]]::new()
    $moved=[System.Collections.Generic.List[object]]::new()
    $destinations=[System.Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    $matches=[System.Collections.Generic.List[string]]::new()
    $journalFiles=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $planFiles=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $invalid=$false
    $planBlocked=$false
    foreach ($path in $JournalPaths) {
        try {
            $full=(Resolve-Path -LiteralPath $path).ProviderPath
            if (-not $journalFiles.Add($full)) { throw 'Duplicate journal path.' }
            $before=(Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash
            $j=Read-QuarantineJournal -Path $full -InferMissingPendingDestination
            if ((Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash -cne $before) { throw 'Journal changed while reading.' }
            $rows=@(@($j.Completed)+@($j.CopyOnly)+@($j.Pending))
            if (-not $rows.Count) { continue }
            foreach ($r in $rows) {
                $key=([string]$r.StoreID).Length.ToString()+':'+$r.StoreID+$r.QuarantineFolderID
                if ($destinations.ContainsKey($key)) {
                    if ($destinations[$key] -cne $full) { throw 'Multiple journals describe the same quarantine.' }
                } else {
                    $destinations.Add($key,$full)
                    $folderPaths.Add([string]$r.Quarantine)
                }
            }
            $journals.Add($full)
            foreach ($r in $j.Completed) { $moved.Add($r) }
        } catch {
            $issues.Add("Журнал ${path}: $($_.Exception.Message)")
            $invalid=$true
        }
    }
    if ($invalid) {
        # An unreadable or conflicting journal might cover an otherwise selected folder.
        return [pscustomobject]@{ Journals=@(); FolderPaths=@(); PlanMatches=@(); Issues=$issues.ToArray(); MovedCount=0; SelectionBlocked=$true }
    }
    if ($moved.Count) {
        foreach ($path in $PlanPaths) {
            if ([IO.Path]::GetFileName($path) -ine 'plan.csv') { continue }
            try {
                $full=(Resolve-Path -LiteralPath $path).ProviderPath
                if (-not $planFiles.Add($full)) { continue }
                $before=(Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash
                $rows=@(Read-VerifiedMovePlan -Path $full)
                if ((Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash -cne $before) { throw 'Plan changed while reading.' }
            } catch {
                $issues.Add("План недоступен: ${path} ($($_.Exception.Message))")
                $planBlocked=$true
                continue
            }
            try {
                $bindings=@(Get-QuarantineVerificationBindings -PlanRows $rows -MovedRows ($moved.ToArray()))
                if ($bindings.Count -eq $moved.Count) { $matches.Add($full) }
            } catch {
                # A nonmatching plan is not evidence that the journal is wrong.
                $issues.Add("План не выбран: ${path} ($($_.Exception.Message))")
            }
        }
    }
    if ($planBlocked) { $matches.Clear() }
    return [pscustomobject]@{
        Journals=$journals.ToArray(); FolderPaths=$folderPaths.ToArray()
        PlanMatches=$matches.ToArray(); Issues=$issues.ToArray(); MovedCount=$moved.Count; SelectionBlocked=$false
    }
}

Export-ModuleMember -Function Read-DuplicateReport,Get-SameFolderGroups,Get-VerifiedHashGroups,New-VerifiedMovePlan,Test-QuarantinePath,Get-RecentDiscoveryReports,Read-VerifiedMovePlan,Get-RecentVerificationPlans,Read-QuarantineJournal,Get-RecentQuarantineJournals,Get-QuarantineTimestamp,Get-MoveEvidence,Write-ResumePlan,Write-DeferredResumePlan,Compare-QuarantineJournalIDs,Get-QuarantineVerificationBindings,Get-AutomaticQuarantineInputs
