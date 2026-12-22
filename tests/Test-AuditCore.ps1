#requires -Version 5.1
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$root = Split-Path -Parent $PSScriptRoot
$checks = 0

function Assert-Equal($Actual,$Expected,[string]$Description) {
    if ($Actual -cne $Expected) { throw "$Description failed: expected '$Expected', got '$Actual'." }
    $script:checks++
    Write-Host "PASS: $Description" -ForegroundColor Green
}
function Assert-Throws([scriptblock]$Action,[string]$Description) {
    $didThrow=$false
    try { & $Action | Out-Null } catch { $didThrow=$true }
    Assert-Equal $didThrow $true $Description
}
function Row([string]$ID,[string]$Folder,[string]$Store='store-A',[int]$Copies=2,[string]$Group='1',[string]$MID='<test@example.invalid>',[string]$RunID='run-A') {
    [pscustomobject][ordered]@{
        RunID=$RunID; Group=$Group; Copies=$Copies; Status='SameID_MatchingFields'
        Folder=$Folder; MessageID=$MID; EntryID=$ID; StoreID=$Store
    }
}
function Snapshot([string]$ID,[string]$FolderID,[string]$Hash,[long]$Bytes,[string]$Store='store-A',[int]$Day=1,[string]$MID='<test@example.invalid>') {
    [pscustomobject]@{
        EntryID=$ID; StoreID=$Store; Folder=$FolderID; FolderID=$FolderID; MessageID=$MID
        Fingerprint=$Hash; Bytes=$Bytes; Received=[datetime]::new(2026,1,$Day)
    }
}
foreach ($file in (Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $_.Extension -in @('.ps1','.psm1') })) {
    $tokens=$null; $errors=$null
    [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName,[ref]$tokens,[ref]$errors)
    $errorCount = if ($null -eq $errors) { 0 } else { $errors.Count }
    if ($errorCount -gt 0) { throw "Parser error in $($file.Name): $($errors | Out-String)" }
    Assert-Equal $errorCount 0 ("Parser: "+$file.Name)
}
# Numeric approvals are fail-closed. No legacy keywords, Enter or arbitrary
# positive number can authorize a mailbox change.
. (Join-Path $root 'src\Interaction.ps1')
Assert-Equal (Test-AuditConfirmation '1') $true 'Numeric approval accepted'
Assert-Equal (Test-AuditConfirmation ' 1 ') $true 'Numeric approval tolerates surrounding whitespace'
foreach ($answer in @('', '0', '2', '01', 'yes', 'MOVE', 'CLEAN', 'RESTORE', 'RETURN', 'EXCEPTIONS', 'FOLDERS', 'abc')) {
    Assert-Equal (Test-AuditConfirmation $answer) $false "Non-affirmative input rejected: '$answer'"
}
Assert-Equal (Test-AuditConfirmation $null) $false 'Null confirmation cannot authorize changes'
$decision=Get-FinalizationAction '1'
Assert-Equal $decision.Exceptions $true 'Combined approval permits verified exceptions'
Assert-Equal $decision.Folders $true 'Combined approval permits checked empty folders'
$decision=Get-FinalizationAction '2'
Assert-Equal $decision.Exceptions $true 'Copies-only approval permits exceptions'
Assert-Equal $decision.Folders $false 'Copies-only approval forbids folder move'
$decision=Get-FinalizationAction '3'
Assert-Equal $decision.Exceptions $false 'Folders-only approval forbids mail move'
Assert-Equal $decision.Folders $true 'Folders-only approval permits folder move'
foreach ($answer in @('', '0', '4', '01', 'EXCEPTIONS', 'FOLDERS', $null)) {
    $decision=Get-FinalizationAction $answer
    Assert-Equal ($decision.Exceptions -or $decision.Folders) $false "No finalization approval for '$answer'"
}
Assert-Equal (Get-RemainingMoveLimit 0 123) 0 'Unlimited confirmed cleanup stays unlimited'
Assert-Equal (Get-RemainingMoveLimit 10 3) 7 'Exception stage uses remaining message budget'
Assert-Equal (Get-RemainingMoveLimit 10 10) -1 'Exhaustion is distinct from unlimited'
Assert-Throws { Get-RemainingMoveLimit 10 11 } 'Impossible count fails closed'
Assert-Throws { Get-RemainingMoveLimit 10 -1 } 'Negative transferred count rejected'
foreach ($state in @('Cancelled','Halted','Unknown')) {
    Assert-Equal (Test-AuditCleanupContinuation ([pscustomobject]@{ State=$state; Moved=0 })) $false "No continuation for $state"
}
Assert-Equal (Test-AuditCleanupContinuation $null) $false 'Missing cleanup outcome blocks continuation'
Assert-Equal (Test-AuditCleanupContinuation 'Completed') $false 'Unstructured outcome blocks continuation'
Assert-Equal (Test-AuditCleanupContinuation ([pscustomobject]@{ State='Completed'; Moved=6 })) $true 'Confirmed successful cleanup permits next stage'
Assert-Equal (Test-AuditCleanupContinuation ([pscustomobject]@{ State='NoEligible'; Moved=0 })) $true 'No eligible recorded copies permits independent exception check'
Assert-Equal (Test-AuditCleanupContinuation ([pscustomobject]@{ State='NoEligible'; Moved=2 })) $false 'Inconsistent no-work outcome rejected'
Assert-Equal (Test-AuditCleanupContinuation ([pscustomobject]@{ State='Completed'; Moved='bad' })) $false 'Malformed count blocks continuation'
$ready=[pscustomobject]@{
    HistoricalMoved=10; ExpectedMoved=10; MatchedMoved=10; LiveCount=10; Missing=0; Unjournalled=0; Pending=0
    ExpectedCopyOnly=0; ChildFolders=0; CleanupResidue=0; CleanupPending=0; ExceptionResidue=0; ExceptionPending=0; FolderRemovalPending=0; FolderRetired=0
}
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $false) $true 'Fresh complete ID audit permits offer of cleanup'
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $true) $false 'Audit errors block chained cleanup'
Assert-Equal (Test-FreshQuarantineAudit @($ready) 2 10 $false) $false 'Missing folder report blocks chained cleanup'
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 11 $false) $false 'Journal count discrepancy blocks chained cleanup'
Assert-Equal (Test-FreshQuarantineAudit @() 0 0 $false) $false 'Empty audit cannot authorize chained cleanup'
foreach ($field in @('Missing','Unjournalled','Pending','ExpectedCopyOnly','ChildFolders','CleanupResidue','CleanupPending','ExceptionResidue','ExceptionPending','FolderRemovalPending','FolderRetired')) {
    $ready.$field=1
    Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $false) $false "Fresh audit with $field blocks chained cleanup"
    $ready.$field=0
}
$ready.MatchedMoved=9
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $false) $false 'Missing matched ID blocks chained cleanup'
$ready.MatchedMoved=10; $ready.LiveCount=11
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $false) $false 'Actual count discrepancy blocks chained cleanup'
$ready.LiveCount=10; $ready.Pending='bad'
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $false) $false 'Malformed discrepancy count blocks chained cleanup'
$ready.Pending=0
$ready.PSObject.Properties.Remove('Missing')
Assert-Equal (Test-FreshQuarantineAudit @($ready) 1 10 $false) $false 'Incomplete report schema blocks chained cleanup'
$planProbe=[pscustomobject]@{ StoreID='A'; MessageID='<one@example.invalid>'; Group='1' }
$pendingProbe=[pscustomobject]@{ StoreID='A'; MessageID='<one@example.invalid>'; Group='7' }
Assert-Equal (Test-CrossRunPendingOverlap @($planProbe) @($pendingProbe)) $true 'Other plan same-store pending Message-ID protects workflow'
$pendingProbe.StoreID='B'
Assert-Equal (Test-CrossRunPendingOverlap @($planProbe) @($pendingProbe)) $false 'Other store is independent'
$pendingProbe.StoreID='A'; $pendingProbe.MessageID='<two@example.invalid>'; $pendingProbe.Group='1'
Assert-Equal (Test-CrossRunPendingOverlap @($planProbe) @($pendingProbe)) $false 'Group numbers from different plans are not identities'
# Regression for 0.4.0: an old pending transaction must not block an
# otherwise independent plan. The entire affected local group stays protected.
function PartitionRow([string]$Store,[string]$Group,[string]$MID,[string]$Entry,[string]$Keeper) {
    [pscustomobject]@{ StoreID=$Store; Group=$Group; MessageID=$MID; EntryID=$Entry; KeepEntryID=$Keeper }
}
$partitionPlan=@(
    (PartitionRow 'A' '5' '<ONE@example.invalid>' 'a1' 'ka'),
    (PartitionRow 'A' '5' '<one@example.invalid>' 'a2' 'ka'),
    (PartitionRow 'A' '6' '<two@example.invalid>' 'a3' 'kb'),
    (PartitionRow 'B' '5' '<one@example.invalid>' 'b1' 'ka'),
    (PartitionRow 'A' '7' '<three@example.invalid>' 'a4' 'kc'),
    (PartitionRow 'A' '7' '<four@example.invalid>' 'a5' 'kd'),
    (PartitionRow 'A' '8' '<four@example.invalid>' 'a6' 'kd')
)
$historic=[pscustomobject]@{ StoreID='a'; Group='6'; MessageID='<one@example.invalid>'; OldEntryID='old'; KeepEntryID='KC' }
$partition=Get-CrossRunPlanPartition -Plan $partitionPlan -Pending @($historic)
Assert-Equal $partition.Deferred.Count 5 'Only related same-store groups deferred'
Assert-Equal $partition.Allowed.Count 2 'Independent duplicate groups continue'
Assert-Equal (($partition.Allowed | ForEach-Object { $_.EntryID }) -join ',') 'a3,b1' 'Other plan group number and other store are independent'
Assert-Equal (($partition.Deferred | ForEach-Object { $_.EntryID }) -join ',') 'a1,a2,a4,a5,a6' 'Case-insensitive MID, exact keeper collision and connected groups protected'
Assert-Equal $partitionPlan.Count 7 'Original plan is not mutated'
$historic.KeepEntryID='a3'; $historic.MessageID='<not-present@example.invalid>'
$partition=Get-CrossRunPlanPartition -Plan $partitionPlan -Pending @($historic)
Assert-Equal (($partition.Deferred | ForEach-Object { $_.EntryID }) -join ',') 'a3' 'Previous keeper cannot become a new move target'
$historic.OldEntryID='a4'; $historic.KeepEntryID='old-keeper'
$partition=Get-CrossRunPlanPartition -Plan $partitionPlan -Pending @($historic)
Assert-Equal $partition.Deferred.Count 3 'Previous move target protects its local group and connected MID'
Assert-Equal (Test-CrossRunProtectedRow (PartitionRow 'A' '9' '<other@example.invalid>' 'q' 'a4') @($historic)) $true 'Relocated keeper cannot use a pending target ID'
$historic.MessageID=''
$partition=Get-CrossRunPlanPartition -Plan $partitionPlan -Pending @($historic)
Assert-Equal $partition.Deferred.Count 6 'Unknown pending MID protects its entire store'
Assert-Equal $partition.Allowed[0].StoreID 'B' 'Unknown pending MID does not block another store'
$historic.StoreID=''
Assert-Throws { Get-CrossRunPlanPartition -Plan $partitionPlan -Pending @($historic) } 'Unknown pending store fails closed'
$partition=Get-CrossRunPlanPartition -Plan $partitionPlan -Pending @()
Assert-Equal $partition.Allowed.Count 7 'No pending entries leaves the whole plan eligible'
Assert-Equal $partition.Deferred.Count 0 'No exclusion without related pending entries'
$historic.StoreID='A'
$partition=Get-CrossRunPlanPartition -Plan @($partitionPlan[0]) -Pending @($historic)
Assert-Equal $partition.Allowed.Count 0 'All-protected plan has no eligible moves'
$partition=Get-CrossRunPlanPartition -Plan @() -Pending @()
Assert-Equal $partition.Allowed.Count 0 'Empty original plan is a no-op'

# All three write phases use the same cross-run partition guard.
foreach ($file in @('Verify-OutlookDuplicates.ps1','Clear-OutlookQuarantine.ps1','Finalize-OutlookQuarantine.ps1')) {
    $guardAst=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path (Join-Path $root 'src') $file),[ref]$tokens,[ref]$errors)
    $guards=@($guardAst.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Get-CrossRunPlanPartition'
    },$true))
    Assert-Equal $guards.Count 1 "Cross-run partition guard connected: $file"
}
# Each original write-capable script uses the single numeric-confirmation helper.
foreach ($file in @('Verify-OutlookDuplicates.ps1','Restore-OutlookQuarantine.ps1','Clear-OutlookQuarantine.ps1')) {
    $writeAst=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path (Join-Path $root 'src') $file),[ref]$tokens,[ref]$errors)
    $prompts=@($writeAst.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Confirm-AuditAction'
    },$true))
    $expectedPrompts=if ($file -ceq 'Clear-OutlookQuarantine.ps1') { 2 } else { 1 }
    Assert-Equal $prompts.Count $expectedPrompts "Numeric guarded approval: $file"
}

# Regression: the final audit must allow a quarantine snapshot but must NOT allow
# the keeper snapshot to come from quarantine. A missing switch rejected all moved items.
$finalAuditAst=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'src\Verify-OutlookQuarantineContent.ps1'),[ref]$tokens,[ref]$errors)
$snapshotCalls=@($finalAuditAst.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Get-Snapshot'
},$true))
Assert-Equal $snapshotCalls.Count 4 'Final content and exception audit have four snapshot call sites'
function Get-SnapshotCallOwner($Command) {
    $parent=$Command.Parent
    while ($null -ne $parent) {
        if ($parent -is [System.Management.Automation.Language.FunctionDefinitionAst]) { return $parent.Name }
        $parent=$parent.Parent
    }
    return '<main>'
}
foreach ($owner in @('<main>','Inspect-UnjournalledItem','Inspect-PendingRecord','Get-VerifiedKeeper')) {
    $calls=@($snapshotCalls | Where-Object { (Get-SnapshotCallOwner $_) -ceq $owner })
    Assert-Equal $calls.Count 1 "Snapshot call for $owner"
    $scopeSwitch=@($calls[0].CommandElements | Where-Object {
        $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -eq 'AllowQuarantine'
    })
    $shouldAllow=($owner -cin @('<main>','Inspect-UnjournalledItem'))
    Assert-Equal $scopeSwitch.Count ([int]$shouldAllow) "Expected quarantine scope for $owner"
    if ($shouldAllow) {
        Assert-Equal ($null -eq $scopeSwitch[0].Argument) $true "AllowQuarantine is enabled for $owner"
    }
}
$finalizeAst=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'src\Finalize-OutlookQuarantine.ps1'),[ref]$tokens,[ref]$errors)
$finalizeSnapshots=@($finalizeAst.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Get-Snapshot'
},$true))
Assert-Equal $finalizeSnapshots.Count 2 'Finalization re-reads both live fingerprints'
$allowed=@($finalizeSnapshots | Where-Object { @($_.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -eq 'AllowQuarantine' }).Count -eq 1 })
Assert-Equal $allowed.Count 1 'Only one finalization snapshot permits quarantine'
Assert-Equal ($allowed[0].Extent.Text -match '^Get-Snapshot \$item ') $true 'Only the target is read with quarantine scope'
$permanent=@($finalizeAst.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and -not $node.Static -and $node.Member.Value -in @('Delete','EmptyFolder')
},$true))
Assert-Equal $permanent.Count 0 'No permanent item/folder deletion in finalization'
Import-Module (Join-Path $root 'src\AuditCore.psm1') -Force
. (Join-Path $root 'src\OutlookMoveRecovery.ps1')
# 0.4.2: count changes and reappearing IDs after Outlook moves must not
# authorize more moves. Exercise the read-only settling policy without COM.
Assert-Equal (Test-SameQuarantineIDs @('A','b') @('B','a')) $true 'Stable IDs compare independently of order and case'
Assert-Equal (Test-SameQuarantineIDs @('A','B') @('A','C')) $false 'Equal counts with different IDs are not stable'
Assert-Equal (Test-SameQuarantineIDs @('A','a') @('A')) $false 'Duplicate canonical IDs cannot prove stability'
Assert-Equal (Test-SameQuarantineIDs @('') @('')) $false 'Blank IDs cannot prove stability'
Assert-Equal (Test-SameQuarantineIDs @() @()) $true 'Empty complete inventories match'
function StabilitySample([string[]]$IDs,[int]$ChildCount=0) {
    [pscustomobject]@{ IDs=[string[]]$IDs; ChildCount=$ChildCount }
}
$stabilityQueue=[System.Collections.Generic.Queue[object]]::new()
foreach ($sample in @((StabilitySample @('A','B')), (StabilitySample @('A','B','C')), (StabilitySample @()), (StabilitySample @()), (StabilitySample @()))) {
    $stabilityQueue.Enqueue($sample)
}
$stable=Wait-QuarantineIdentitySnapshot -ReadSnapshot { $stabilityQueue.Dequeue() } -AcceptSnapshot { param($snap) $snap.ChildCount -eq 0 -and $snap.IDs.Count -eq 0 } -MaxAttempts 5 -DelaySeconds 0
Assert-Equal $stable.IDs.Count 0 'Reappearing items must settle to expected empty state before continuation'
Assert-Equal $stabilityQueue.Count 0 'Three consecutive expected snapshots are required'
foreach ($sample in @((StabilitySample @('A')), (StabilitySample @('A')), (StabilitySample @('B')), (StabilitySample @('B')), (StabilitySample @('B')))) {
    $stabilityQueue.Enqueue($sample)
}
$stable=Wait-QuarantineIdentitySnapshot -ReadSnapshot { $stabilityQueue.Dequeue() } -MaxAttempts 5 -DelaySeconds 0
Assert-Equal $stable.IDs[0] 'B' 'A changed ID resets the consecutive count even if item count is unchanged'
Assert-Equal $stabilityQueue.Count 0 'Stable count alone cannot finish early'
foreach ($sample in @((StabilitySample @()), (StabilitySample @()), 'read error', (StabilitySample @()), (StabilitySample @()), (StabilitySample @()))) {
    $stabilityQueue.Enqueue($sample)
}
$stable=Wait-QuarantineIdentitySnapshot -ReadSnapshot {
    $next=$stabilityQueue.Dequeue()
    if ($next -is [string]) { throw $next }
    $next
} -MaxAttempts 6 -DelaySeconds 0
Assert-Equal $stable.IDs.Count 0 'Transient failed read can be followed by a full stable sequence'
Assert-Equal $stabilityQueue.Count 0 'Failed read resets the entire stability sequence'
Assert-Throws {
    Wait-QuarantineIdentitySnapshot -ReadSnapshot { StabilitySample @('unexpected') } -AcceptSnapshot { param($snap) $snap.IDs.Count -eq 0 } -MaxAttempts 3 -DelaySeconds 0
} 'Persistent unexpected ID never authorizes fresh post-cleanup finalization'
Assert-Throws {
    Wait-QuarantineIdentitySnapshot -ReadSnapshot { throw 'folder unavailable' } -MaxAttempts 3 -DelaySeconds 0
} 'Persistent read errors stop after a bounded number of attempts'
Assert-Throws {
    Wait-QuarantineIdentitySnapshot -ReadSnapshot { StabilitySample @() 1 } -AcceptSnapshot { param($snap) $snap.ChildCount -eq 0 } -MaxAttempts 3 -DelaySeconds 0
} 'A folder with children never qualifies as empty'
Assert-Throws {
    Wait-QuarantineIdentitySnapshot -ReadSnapshot { StabilitySample @() } -MaxAttempts 2 -RequiredConsecutive 3 -DelaySeconds 0
} 'Invalid stability budget fails closed'

. (Join-Path $root 'src\OutlookRelocationAudit.ps1')
. (Join-Path $root 'src\CleanupCore.ps1')
. (Join-Path $root 'src\FinalizationCore.ps1')
. (Join-Path $root 'src\OutlookFinalizationLive.ps1')
# Cleanup scope, pending group protection and durable journal lifecycle; no Outlook required.
$cleanupScope=[pscustomobject]@{
    StoreID='store-A'
    ExcludedIDs=[System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    ExcludedPaths=[System.Collections.Generic.List[string]]::new()
}
[void]$cleanupScope.ExcludedIDs.Add('trash-id')
$cleanupScope.ExcludedPaths.Add('\\Account\Deleted Items')
Assert-Equal (Test-CleanupKeeperFolder '\\Account\Archive' 'archive-id' 'store-A' $cleanupScope) $true 'A same-store archive keeper is permitted'
Assert-Equal (Test-CleanupKeeperFolder '\\Account\Archive' 'archive-id' 'store-B' $cleanupScope) $false 'Never use another store as a cleanup keeper'
Assert-Equal (Test-CleanupKeeperFolder '\\Account\Deleted Items\Child' 'trash-child' 'store-A' $cleanupScope) $false 'Deleted Items subtree excluded'
Assert-Equal (Test-CleanupKeeperFolder '\\Account\OutlookDuplicateAuditor-Quarantine-20260101-100000-test' 'q-id' 'store-A' $cleanupScope) $false 'Quarantine cannot serve as cleanup keeper'
Assert-Equal (Test-CleanupKeeperFolder '\\Account\Черновики' 'draft-id' 'store-A' $cleanupScope) $false 'Conservative draft-name exclusion'
# A direct ID can resolve to an excluded folder; a valid alternate locator
# must remain available, but an excluded/ambiguous/wrong-store locator never is.
$probePlan=[pscustomobject]@{ StoreID='store-A'; KeepEntryID='old-keeper'; MessageID='<probe@example.invalid>' }
$probeRow=[pscustomobject]@{ StoreID='store-A'; NewEntryID='q-target' }
$probeKey=Get-CleanupIdentityKey 'store-A' 'q-target'
$probeMap=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
$probeLoc=[pscustomobject]@{ StoreID='store-A'; OldKeepEntryID='old-keeper'; FoundEntryID='safe-keeper'; FoundFolder='\\Account\Archive'; FoundFolderID='archive-id' }
$probeMap[$probeKey]=@($probeLoc)
$probes=@(Get-CleanupKeeperProbes $probePlan $probeRow $cleanupScope $probeMap)
Assert-Equal $probes.Count 2 'Try direct and safe equivalent independently'
Assert-Equal $probes[1].EntryID 'safe-keeper' 'Safe equivalent locator retained even when direct exists'
$probeLoc.FoundFolder='\\Account\Deleted Items\Child'
Assert-Equal (@(Get-CleanupKeeperProbes $probePlan $probeRow $cleanupScope $probeMap).Count) 1 'Excluded locator is not a keeper probe'
$probeLoc.FoundFolder='\\Account\Archive'; $probeLoc.FoundEntryID='q-target'
Assert-Equal (@(Get-CleanupKeeperProbes $probePlan $probeRow $cleanupScope $probeMap).Count) 1 'Never probe the target itself as an equivalent'
$probeLoc.FoundEntryID='safe-keeper'; $probeLoc.StoreID='store-B'
Assert-Equal (@(Get-CleanupKeeperProbes $probePlan $probeRow $cleanupScope $probeMap).Count) 1 'Cross-store locator excluded'
$probeLoc.StoreID='store-A'
$probeMap[$probeKey]=@($probeLoc,$probeLoc)
Assert-Equal (@(Get-CleanupKeeperProbes $probePlan $probeRow $cleanupScope $probeMap).Count) 1 'Ambiguous locator requires a fresh search'
$probeMap[$probeKey]=@($probeLoc)
$probePlan.KeepEntryID='q-target'
Assert-Equal (@(Get-CleanupKeeperProbes $probePlan $probeRow $cleanupScope $probeMap).Count) 0 'Never use the target as the direct keeper'
# A historical Trash return must match BOTH the plan and journal identities,
# and the actual standard Deleted Items folder of the original store.
$trashScope=[pscustomobject]@{ StoreID='store-A'; DestinationID='trash-id'; DestinationPath='\\Account\Deleted Items' }
$trashPlan=[pscustomobject]@{
    StoreID='store-A'; OriginalFolderID='trash-id'; Folder='\\Account\Deleted Items'
    KeepEntryID='keeper'; EntryID='old-copy'; MessageID='<return@example.invalid>'
}
$trashRow=[pscustomobject]@{
    State='Moved'; StoreID='store-A'; OriginalFolderID='trash-id'; OriginalFolder='\\Account\Deleted Items'
    OldEntryID='old-copy'; NewEntryID='q-copy'; KeepEntryID='keeper'; MessageID='<return@example.invalid>'
    QuarantineFolderID='q-id'; Quarantine='\\Account\OutlookDuplicateAuditor-Quarantine-20260101-100000-test'
}
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $true 'Exact historical Trash source qualifies for explicit return'
$trashPlan.OriginalFolderID='different-id'
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $false 'Trash name alone cannot authorize return'
$trashPlan.OriginalFolderID='trash-id'; $trashRow.OriginalFolderID='other-id'
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $false 'Journal must bind exact source Trash ID'
$trashRow.OriginalFolderID='trash-id'; $trashRow.OriginalFolder='\\Account\Archive'
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $false 'Never use Trash exception for normal-folder journal'
$trashRow.OriginalFolder=$trashPlan.Folder; $trashRow.State='CopyOnly'
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $false 'CopyOnly never qualifies for Trash return'
$trashRow.State='Moved'; $trashRow.StoreID='store-B'
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $false 'Cross-store return rejected'
$trashRow.StoreID='store-A'; $trashPlan.KeepEntryID='q-copy'; $trashRow.KeepEntryID='q-copy'
Assert-Equal (Test-CleanupTrashReturn $trashPlan $trashRow $trashScope) $false 'Target cannot be its own Trash keeper'
Assert-Equal (Test-CleanupKeeperFolder '\\Account\RSS-каналы (только этот компьютер)\Child' 'rss-child' 'store-A' $cleanupScope) $false 'Discovery and cleanup exclude RSS subtree'
$cleanupPlan=[pscustomobject]@{ StoreID='store-A'; MessageID='<case@example.invalid>'; Group='7' }
$unresolved=[pscustomobject]@{ StoreID='store-A'; MessageID='<case@example.invalid>'; Group='8' }
Assert-Equal (Test-CleanupProtectedPlanRow $cleanupPlan @($unresolved)) $true 'Protect pending Message-ID even in another group'
$unresolved.MessageID='<other@example.invalid>'; $unresolved.Group='7'
Assert-Equal (Test-CleanupProtectedPlanRow $cleanupPlan @($unresolved)) $true 'Protect pending group'
$unresolved.StoreID='store-B'
Assert-Equal (Test-CleanupProtectedPlanRow $cleanupPlan @($unresolved)) $false 'Pending in other store is not this group'
$ledgerTestDir=Join-Path ([IO.Path]::GetTempPath()) ('CleanupLedgerTest-'+[Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $ledgerTestDir | Out-Null
try {
    $ledgerPath=Join-Path $ledgerTestDir 'journal.csv.cleanup.csv'
    $sourceJournal=Join-Path $ledgerTestDir 'journal.csv'
    $ledgerKnown=[System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    $ledgerKey=Get-CleanupIdentityKey 'store-A' 'q-item'
    $ledgerKnown.Add($ledgerKey,[pscustomobject]@{ QuarantineFolderID='q-folder' })
    $ledgerRecord=[ordered]@{
        State='BeforeCleanup'; StoreID='store-A'; QuarantineEntryID='q-item'; QuarantineFolderID='q-folder'
        DestinationFolderID='trash-id'; DeletedEntryID=''; SourceJournal=$sourceJournal
    }
    $emptyLedger=Read-CleanupLedger $ledgerPath $ledgerKnown $sourceJournal
    Assert-Equal $emptyLedger.Attempted.Count 0 'Absent ledger has no attempted operations'
    Assert-Equal $emptyLedger.Completed.Count 0 'Absent ledger has no completed operations'
    $auditMoved=[pscustomobject]@{ State='Moved'; StoreID='store-A'; NewEntryID='q-item'; QuarantineFolderID='q-folder' }
    $auditOther=[pscustomobject]@{ State='Moved'; StoreID='store-A'; NewEntryID='q-other'; QuarantineFolderID='q-folder' }
    $auditCopy=[pscustomobject]@{ State='CopyOnly'; StoreID='store-A'; NewEntryID='q-copy'; QuarantineFolderID='q-folder' }
    $auditRows=@($auditMoved,$auditOther,$auditCopy)
    $stateAbsent=Read-CleanupAuditState $sourceJournal @($auditMoved,$auditOther)
    $cmp=Compare-CleanupQuarantineIDs $auditRows @('q-other','q-copy','extra') $stateAbsent
    Assert-Equal $cmp.Missing.Count 1 'Without a ledger an absent moved ID is still missing'
    Assert-Equal $cmp.Extra.Count 1 'Unknown live ID is still unjournalled'
    Assert-Equal $cmp.MatchedCopyOnly 1 'CopyOnly remains separate'
    Assert-Equal (Test-CleanupAuditStateUnchanged $stateAbsent) $true 'Absent ledger state is stable'
    Write-DurableCleanupRow ([pscustomobject]$ledgerRecord) $ledgerPath
    $pendingLedger=Read-CleanupLedger $ledgerPath $ledgerKnown $sourceJournal
    Assert-Equal $pendingLedger.Pending $true 'BeforeCleanup alone is indeterminate'
    Assert-Equal ($pendingLedger.Attempted.Contains($ledgerKey)) $true 'Before record protects identity against repetition'
    Assert-Equal $pendingLedger.Completed.Count 0 'BeforeCleanup alone is NOT completed'
    Assert-Equal (Test-CleanupAuditStateUnchanged $stateAbsent) $false 'New ledger invalidates prior audit input'
    $statePending=Read-CleanupAuditState $sourceJournal @($auditMoved,$auditOther)
    $cmp=Compare-CleanupQuarantineIDs $auditRows @('q-item','q-other','q-copy','extra') $statePending
    Assert-Equal $cmp.CleanupPending.Count 1 'Pending cleanup is reported as an exception'
    Assert-Equal $cmp.CleanupPendingPresent.Count 1 'Pending cleanup still present is identified'
    Assert-Equal $cmp.Extra.Count 1 'Pending cleanup is not an unjournalled extra'
    $cmp=Compare-CleanupQuarantineIDs $auditRows @('q-other','q-copy') $statePending
    Assert-Equal $cmp.CleanupPending.Count 1 'Pending cleanup absent still requires review'
    Assert-Equal $cmp.CleanupPendingPresent.Count 0 'Pending cleanup absent is not claimed complete'
    $ledgerRecord.State='MovedToDeleted'; $ledgerRecord.DeletedEntryID='new-trash-id'
    Write-DurableCleanupRow ([pscustomobject]$ledgerRecord) $ledgerPath
    $completeLedger=Read-CleanupLedger $ledgerPath $ledgerKnown $sourceJournal
    Assert-Equal $completeLedger.Pending $false 'Matching after record closes attempt'
    Assert-Equal ($completeLedger.Attempted.Contains($ledgerKey)) $true 'Completed attempts remain excluded on another run'
    Assert-Equal $completeLedger.Completed.Count 1 'Matching terminal record is completed'
    Assert-Equal (Test-CleanupAuditStateUnchanged $statePending) $false 'Written completion invalidates previous ledger snapshot'
    $stateComplete=Read-CleanupAuditState $sourceJournal @($auditMoved,$auditOther)
    $cmp=Compare-CleanupQuarantineIDs $auditRows @('q-other','q-copy','extra') $stateComplete
    Assert-Equal $cmp.CleanupCompleted 1 'Completed cleanup counted from its validated ledger'
    Assert-Equal $cmp.CleanupAbsent 1 'Completed ID absent from quarantine accounted'
    Assert-Equal $cmp.Missing.Count 0 'Completed absence is not a missing item'
    Assert-Equal $cmp.Extra.Count 1 'Only genuinely unjournalled ID is extra'
    Assert-Equal $cmp.ExpectedCount 2 'Only outstanding Moved and CopyOnly are expected'
    $cmp=Compare-CleanupQuarantineIDs $auditRows @('q-item','q-copy','extra') $stateComplete
    Assert-Equal $cmp.CleanupResidue.Count 1 'Completed ID still present is a discrepancy'
    Assert-Equal $cmp.CleanupAbsent 0 'Residue does not count as absent'
    Assert-Equal $cmp.Missing.Count 1 'Unrelated outstanding absence remains missing'
    Assert-Equal $cmp.Extra.Count 1 'Residue is not misclassified as unjournalled'
    $cmp=Compare-CleanupQuarantineIDs @($auditMoved) @() $stateComplete
    Assert-Equal $cmp.ExpectedCount 0 'Fully processed quarantine expects zero IDs'
    Assert-Equal $cmp.CleanupAbsent 1 'Empty fully processed quarantine is accounted'
    Assert-Throws { Read-CleanupLedger $ledgerPath $ledgerKnown (Join-Path $ledgerTestDir 'other.csv') } 'Ledger bound to the exact source journal'
    Write-DurableCleanupRow ([pscustomobject]$ledgerRecord) $ledgerPath
    Assert-Throws { Read-CleanupLedger $ledgerPath $ledgerKnown $sourceJournal } 'Duplicate completion without before is rejected'
} finally { Remove-Item -LiteralPath $ledgerTestDir -Recurse -Force }
$cleanupAst=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'src\Clear-OutlookQuarantine.ps1'),[ref]$tokens,[ref]$errors)
$cleanupSnapshots=@($cleanupAst.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Get-CleanupSnapshot'
},$true))
Assert-Equal $cleanupSnapshots.Count 2 'Cleanup takes two live content snapshots via guarded read helper'
foreach ($call in $cleanupSnapshots) {
    $allow=@($call.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -eq 'AllowQuarantine' })
    Assert-Equal $allow.Count ([int]((Get-SnapshotCallOwner $call) -ceq '<main>')) 'Only the cleanup target allows quarantine scope'
}
$helperCalls=@($cleanupAst.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Get-Snapshot'
},$true))
Assert-Equal $helperCalls.Count 1 'One shared fingerprint implementation for both attempts'
Assert-Equal (Get-SnapshotCallOwner $helperCalls[0]) 'Get-CleanupSnapshot' 'Retry uses the same snapshot implementation'
$helperParams=@($helperCalls[0].CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
Assert-Equal ('TempDirectory' -in $helperParams) $true 'Explicit temporary path is passed to snapshot'
Assert-Equal ('AllowQuarantine' -in $helperParams) $true 'Snapshot scope is passed through helper'

# Relocation search may find an equivalent in a new folder, but never a quarantine
# item, a different store, a different Message-ID, or a different full fingerprint.
$relPlan=[pscustomobject]@{ StoreID='store-A'; MessageID='<relocated@example.invalid>'; Fingerprint='full-hash'; KeepEntryID='old-id' }
$relSnapshot=[pscustomobject]@{
    StoreID='store-A'; MessageID='<relocated@example.invalid>'; Fingerprint='full-hash'
    EntryID='new-id'; FolderID='new-folder-id'; Folder='\\Account\Archive'
}
Assert-Equal (Test-EquivalentKeeperSnapshot $relSnapshot $relPlan) $true 'Exact equivalent after relocation'
$relSnapshot.Fingerprint='different-hash'
Assert-Equal (Test-EquivalentKeeperSnapshot $relSnapshot $relPlan) $false 'Message-ID cannot substitute for fingerprint'
$relSnapshot.Fingerprint='full-hash'; $relSnapshot.StoreID='store-B'
Assert-Equal (Test-EquivalentKeeperSnapshot $relSnapshot $relPlan) $false 'Never use another store'
$relSnapshot.StoreID='store-A'; $relSnapshot.Folder='\\Account\OutlookDuplicateAuditor-Quarantine-20260101-100000-test'
Assert-Equal (Test-EquivalentKeeperSnapshot $relSnapshot $relPlan) $false 'Quarantine cannot serve as located equivalent'
$relSnapshot.Folder='\\Account\Archive'; $relSnapshot.MessageID='<other@example.invalid>'
Assert-Equal (Test-EquivalentKeeperSnapshot $relSnapshot $relPlan) $false 'Different Message-ID rejected'
$relSnapshot.MessageID=$relPlan.MessageID; $relSnapshot.Folder=''
Assert-Equal (Test-EquivalentKeeperSnapshot $relSnapshot $relPlan) $false 'Empty folder rejected'
$relTable=[Array]::CreateInstance([object],[int[]]@(2,3))
$relTable.SetValue('table-a',0,0); $relTable.SetValue('<a@example.invalid>',1,0)
$relTable.SetValue('table-b',0,1); $relTable.SetValue($null,1,1)
$relTable.SetValue('table-c',0,2); $relTable.SetValue(' <c@example.invalid> ',1,2)
$relRows=@(Convert-RelocationTableArray $relTable 3)
Assert-Equal $relRows.Count 2 'Missing Message-ID is not a candidate'
Assert-Equal $relRows[1].EntryID 'table-c' 'Retain the live table EntryID'
Assert-Equal $relRows[1].MessageID '<c@example.invalid>' 'Trim Message-ID like the scanner'
$relTranspose=[Array]::CreateInstance([object],[int[]]@(3,2))
for ($i=0; $i -lt 3; $i++) {
    $relTranspose.SetValue($relTable.GetValue(0,$i),$i,0)
    $relTranspose.SetValue($relTable.GetValue(1,$i),$i,1)
}
$relTransposeRows=@(Convert-RelocationTableArray $relTranspose 3)
Assert-Equal $relTransposeRows.Count 2 'Transposed Message-ID SAFEARRAY accepted'
Assert-Equal $relTransposeRows[1].EntryID 'table-c' 'Transposed table preserves EntryID'
Assert-Equal $relTransposeRows[1].MessageID '<c@example.invalid>' 'Transposed table preserves Message-ID'
$relSquare=[Array]::CreateInstance([object],[int[]]@(2,2))
$relSquare.SetValue('A001',0,0); $relSquare.SetValue('<a@example.invalid>',1,0)
$relSquare.SetValue('A002',0,1); $relSquare.SetValue('<b@example.invalid>',1,1)
$squareRows=@(Convert-RelocationTableArray $relSquare 2)
Assert-Equal $squareRows[1].EntryID 'A002' 'Square array orientation inferred only from hex IDs'
$relSquare.SetValue('A003',1,0); $relSquare.SetValue('A004',1,1)
Assert-Throws { Convert-RelocationTableArray $relSquare 2 } 'Ambiguous square array requires safe fallback'

$relTable.SetValue('table-a',0,2)
Assert-Throws { Convert-RelocationTableArray $relTable 3 } 'Reject repeated table identity'
Assert-Throws { Convert-RelocationTableArray $relTable 2 } 'Reject partial or wrong-dimension table'
$relAst=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'src\OutlookRelocationAudit.ps1'),[ref]$tokens,[ref]$errors)
$relCalls=@($relAst.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Get-Snapshot'
},$true))
Assert-Equal $relCalls.Count 1 'Relocation candidate requires a full snapshot'
$relSwitch=@($relCalls[0].CommandElements | Where-Object {
    $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -eq 'AllowQuarantine'
})
Assert-Equal $relSwitch.Count 0 'Relocation candidate never permits quarantine scope'

# No Outlook needed: validate single-column COM array shapes and reject partial/ambiguous results.
$matrix=[Array]::CreateInstance([object],[int[]]@(1,3))
$matrix.SetValue('a',0,0); $matrix.SetValue('b',0,1); $matrix.SetValue('c',0,2)
$matrixIDs=@(Convert-EntryIDTableArray $matrix 3)
Assert-Equal $matrixIDs.Count 3 'All table IDs returned'
Assert-Equal (($matrixIDs | Sort-Object) -join ',') 'a,b,c' 'Table IDs preserved'
$transpose=[Array]::CreateInstance([object],[int[]]@(3,1))
$transpose.SetValue('a',0,0); $transpose.SetValue('b',1,0); $transpose.SetValue('c',2,0)
Assert-Equal (@(Convert-EntryIDTableArray $transpose 3).Count) 3 'Transposed SAFEARRAY accepted'
$one=[Array]::CreateInstance([object],[int[]]@(1,1))
$one.SetValue('one',0,0)
Assert-Equal (@(Convert-EntryIDTableArray $one 1).Count) 1 'Single ID accepted'
Assert-Throws { Convert-EntryIDTableArray $matrix 4 } 'Incomplete table rejected'
Assert-Throws { Convert-EntryIDTableArray @('a','b','c') 3 } 'Unexpected rank rejected'
$twoColumns=[Array]::CreateInstance([object],[int[]]@(2,2))
Assert-Throws { Convert-EntryIDTableArray $twoColumns 4 } 'Unexpected extra columns rejected'
$matrix.SetValue('A',0,2)
Assert-Throws { Convert-EntryIDTableArray $matrix 3 } 'Case-insensitive duplicate ID rejected'
$matrix.SetValue('',0,2)
Assert-Throws { Convert-EntryIDTableArray $matrix 3 } 'Blank ID rejected'
$matrix.SetValue(123,0,2)
Assert-Throws { Convert-EntryIDTableArray $matrix 3 } 'Non-string ID rejected'
# Model alternate/table-scoped identities without Outlook. Exact strings use the fast path.
$script:resolvedTableIDs=0
$canonical=@(Get-CanonicalTableIDs -RawIDs @('ID-A','short-B','short-C') -KnownIDs @('id-a','ID-B') -ResolveID {
    param($raw)
    $script:resolvedTableIDs++
    switch ($raw) { 'short-B' { 'ID-B' }; 'short-C' { 'ID-C' }; default { throw 'Unexpected resolver call.' } }
})
Assert-Equal $script:resolvedTableIDs 2 'Only unmatched table IDs opened'
Assert-Equal (($canonical | Sort-Object) -join ',') 'ID-A,ID-B,ID-C' 'Canonical ID set preserved'
$aliasEvidence=Get-MoveEvidence -KnownQuarantineIDs @('ID-A','ID-B') -LiveQuarantineIDs $canonical -LiveSourceIDs @('old') -OldEntryID 'old'
Assert-Equal $aliasEvidence.Status 'CopyCandidate' 'Direct source presence and one canonical extra never prove Moved'
Assert-Throws { Get-CanonicalTableIDs -RawIDs @('ID-A','alias-A') -KnownIDs @('ID-A') -ResolveID { param($raw) 'id-a' } } 'Reject alias resolving to an already known row'
Assert-Throws { Get-CanonicalTableIDs -RawIDs @('short') -KnownIDs @() -ResolveID { param($raw) throw 'Provider failed' } } 'Unresolvable table row stops evidence'
$probeResult=@(Get-TableProbeMatches -RawIDs @('short-keeper','other') -ProbeIDs @('keeper','old') -CompareID {
    param($raw,$probe)
    return ($raw -eq 'short-keeper' -and $probe -eq 'keeper')
})
Assert-Equal $probeResult.Count 1 'Provider compares alternate keeper and proves no matching old ID'
Assert-Equal $probeResult[0] 'keeper' 'Provider match uses probe identity'
$oldProbe=@(Get-TableProbeMatches -RawIDs @('short-old') -ProbeIDs @('old') -CompareID { param($raw,$probe) $true })
Assert-Equal $oldProbe[0] 'old' 'Alias of old source cannot be treated as absent'
Assert-Throws { Get-TableProbeMatches -RawIDs @('a','b') -ProbeIDs @('old') -CompareID { param($raw,$probe) $true } } 'Reject multiple matching table aliases'
Assert-Throws { Get-TableProbeMatches -RawIDs @('a') -ProbeIDs @('old') -CompareID { param($raw,$probe) throw 'Provider failed' } } 'Comparison failure cannot prove absence'
Assert-Throws { Get-TableProbeMatches -RawIDs @('a') -ProbeIDs @('old') -CompareID { param($raw,$probe) $null } } 'Missing Boolean comparison cannot prove absence'
# Model a provider where a table ID opens an item but its permanent ID may not be reopened.
# Scope the snapshot mock to this test; the real COM-free Release-Com remains available.
& {
    . (Join-Path $root 'src\OutlookSnapshot.ps1')
    function Get-MessageID($Item) { return [string]$Item.MessageID }
    function Get-Snapshot($Item,$Reference,[switch]$AllowQuarantine,[switch]$ShowProgress) {
        if (-not $AllowQuarantine -or $Item.EntryID -cne $Reference.EntryID -or
            $Item.Parent.FolderPath -cne $Reference.Folder -or $Item.Parent.StoreID -cne $Reference.StoreID -or
            $Item.MessageID -cne $Reference.MessageID) { throw 'Mock snapshot reference mismatch.' }
        $Item.SnapshotCalls++
        [pscustomobject]@{ EntryID=$Item.EntryID; FolderID=$Item.Parent.EntryID; Fingerprint=$Item.Fingerprint }
    }
    $parent=[pscustomobject]@{ EntryID='q-folder'; StoreID='store-A'; FolderPath='Inbox\Quarantine' }
    $extra=[pscustomobject]@{ EntryID='permanent-extra'; Parent=$parent; MessageID='mid'; Fingerprint='fp'; SnapshotCalls=0 }
    $knownItem=[pscustomobject]@{ EntryID='permanent-known'; Parent=$parent; MessageID='known-mid'; Fingerprint='known-fp'; SnapshotCalls=0 }
    $nsMock=[pscustomobject]@{ ByID=@{'short-extra'=$extra;'short-known'=$knownItem}; Calls=[System.Collections.Generic.List[string]]::new() }
    $nsMock | Add-Member -MemberType ScriptMethod -Name GetItemFromID -Value {
        param($id,$store)
        $this.Calls.Add([string]$id)
        if ($store -cne 'store-A' -or -not $this.ByID.ContainsKey($id)) { throw 'Permanent ID cannot be reopened in this mock.' }
        return $this.ByID[$id]
    }
    $array=[Array]::CreateInstance([object],[int[]]@(1,2))
    $array.SetValue('short-extra',0,0); $array.SetValue('short-known',0,1)
    $columns=[pscustomobject]@{ Count=1 }
    $columns | Add-Member -MemberType ScriptMethod -Name RemoveAll -Value { $this.Count=0 }
    $columns | Add-Member -MemberType ScriptMethod -Name Add -Value { param($name) $this.Count++; return [pscustomobject]@{ Name=$name } }
    $table=[pscustomobject]@{ Columns=$columns; Data=$array; RowCount=2 }
    $table | Add-Member -MemberType ScriptMethod -Name GetRowCount -Value { return $this.RowCount }
    $table | Add-Member -MemberType ScriptMethod -Name GetArray -Value { param($count) return ,$this.Data }
    $folder=[pscustomobject]@{ EntryID=$parent.EntryID; StoreID=$parent.StoreID; FolderPath=$parent.FolderPath; Items=[pscustomobject]@{Count=2}; Table=$table }
    $folder | Add-Member -MemberType ScriptMethod -Name GetTable -Value { param($filter,$contents) return $this.Table }
    $capture=[pscustomobject]@{ EntryID=''; Item=$null; Snapshot=$null; MessageID='mid'; Fingerprint='fp'; ObservedMessageID=''; DeferredReason='' }
    $ids=@(Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @('permanent-known') -ResolveUnmatched -CandidateCapture $capture)
    Assert-Equal (($ids | Sort-Object) -join ',') 'permanent-extra,permanent-known' 'Live table canonicalized with mock provider'
    Assert-Equal $nsMock.Calls.Count 2 'No additional GetItemFromID call for captured candidate'
    Assert-Equal $extra.SnapshotCalls 1 'Extra item fingerprint read from already-opened object'
    Assert-Equal $knownItem.SnapshotCalls 0 'No content read for known quarantine item'
    Assert-Equal $capture.Snapshot.EntryID 'permanent-extra' 'Candidate snapshot retains exact permanent ID'
    Assert-Equal ($null -eq $capture.Item) $true 'Capture releases item reference after table check'
    Assert-Equal $capture.Snapshot.Fingerprint 'fp' 'Snapshot retains verified fingerprint'
    $wrongCapture=[pscustomobject]@{ EntryID=''; Item=$null; Snapshot=$null; MessageID='mid'; Fingerprint='different'; ObservedMessageID=''; DeferredReason='' }
    Assert-Throws { Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @('permanent-known') -ResolveUnmatched -CandidateCapture $wrongCapture } 'Wrong candidate fingerprint stops reconciliation'
    Assert-Equal ($null -eq $wrongCapture.Item) $true 'Capture reference cleared on failure'
    $missingCapture=[pscustomobject]@{ EntryID=''; Item=$null; Snapshot=$null; MessageID='mid'; Fingerprint='fp'; ObservedMessageID=''; DeferredReason='' }
    Assert-Throws { Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @('missing-known') -ResolveUnmatched -CandidateCapture $missingCapture } 'Multiple extra items cannot be captured as a single transaction'
    Assert-Equal ($null -eq $missingCapture.Item) $true 'Capture reference cleared on ambiguous IDs'
    $extra.MessageID='other-mid'
    $mismatchCapture=[pscustomobject]@{ EntryID=''; Item=$null; Snapshot=$null; MessageID='mid'; Fingerprint='fp'; ObservedMessageID=''; DeferredReason='' }
    $mismatchIDs=@(Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @('permanent-known') -ResolveUnmatched -CandidateCapture $mismatchCapture)
    Assert-Equal $mismatchIDs.Count 2 'Full ID coverage retained when content identity differs'
    Assert-Equal $mismatchCapture.DeferredReason 'MessageIDMismatch' 'Different Message-ID defers without classifying the move'
    Assert-Equal $mismatchCapture.ObservedMessageID 'other-mid' 'Actual Message-ID captured for conservative plan filtering'
    Assert-Equal ($null -eq $mismatchCapture.Snapshot) $true 'Mismatched Message-ID never becomes verified snapshot'
    Assert-Equal ($null -eq $mismatchCapture.Item) $true 'Unresolved item reference released'
    $extra.MessageID=''
    $blankCapture=[pscustomobject]@{ EntryID=''; Item=$null; Snapshot=$null; MessageID='mid'; Fingerprint='fp'; ObservedMessageID=''; DeferredReason='' }
    $null=Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @('permanent-known') -ResolveUnmatched -CandidateCapture $blankCapture
    Assert-Equal $blankCapture.DeferredReason 'MessageIDUnavailable' 'Unavailable identity defers entire affected store'
    $extra.SnapshotCalls=0
    $invIDs=@(Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @('permanent-known') -ResolveUnmatched -InventoryOnly)
    Assert-Equal $invIDs.Count 2 'Inventory reads canonical IDs without capturing a candidate'
    Assert-Equal $extra.SnapshotCalls 0 'Inventory does not read candidate content'
    $invNoKnown=@(Get-FolderEntryIDs -Folder $folder -Label 'test' -Namespace $nsMock -KnownEntryIDs @() -ResolveUnmatched -InventoryOnly)
    Assert-Equal $invNoKnown.Count 2 'Inventory allows multiple unjournalled rows for reporting only'


}



$testDir = Join-Path ([IO.Path]::GetTempPath()) ('OutlookAuditTests-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testDir | Out-Null
try {
    $csv = Join-Path $testDir 'test.csv'
    $rows = @((Row 'a' 'Inbox'),(Row 'b' 'Inbox'))
    $rows | Export-Csv -LiteralPath $csv -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $report = Read-DuplicateReport -Path $csv
    Assert-Equal $report.Rows.Count 2 'Read two complete candidates'
    Assert-Equal $report.Groups.Count 1 'One complete group'
    $oldRows = @($rows | Select-Object Group,Copies,Status,Folder,MessageID,EntryID,StoreID)
    $oldRows | Export-Csv -LiteralPath $csv -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Equal ((Read-DuplicateReport -Path $csv).Rows.Count) 2 'Legacy report without RunID accepted'
    $rows[0] | Export-Csv -LiteralPath $csv -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-DuplicateReport -Path $csv } 'Reject missing member of group'
    @((Row 'a' 'Inbox'),(Row 'a' 'Inbox')) | Export-Csv -LiteralPath $csv -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-DuplicateReport -Path $csv } 'Reject repeated EntryID in one store'
    @((Row 'a' 'Inbox'),(Row 'b' 'Inbox' -MID '<different@example.invalid>')) | Export-Csv -LiteralPath $csv -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-DuplicateReport -Path $csv } 'Reject mixed Message-ID in one group'
    @((Row 'a' 'Inbox'),(Row 'b' 'Inbox' -RunID 'run-B')) | Export-Csv -LiteralPath $csv -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-DuplicateReport -Path $csv } 'Reject mixed scan runs'
    'RunID;Group;Copies;Status;Folder;MessageID;EntryID;StoreID' | Set-Content -LiteralPath $csv -Encoding UTF8
    Assert-Equal ((Read-DuplicateReport -Path $csv).Rows.Count) 0 'Empty result is valid'

    $mixed = @((Row 'a' 'Inbox'),(Row 'b' 'Inbox'),(Row 'c' 'Sent'),(Row 'd' 'Inbox' -Store 'store-B'))
    $subgroups = @(Get-SameFolderGroups -Rows $mixed)
    Assert-Equal $subgroups.Count 1 'Folder grouping never crosses stores or folders'
    Assert-Equal $subgroups[0].Count 2 'Only valid same-folder subgroup'

    $snapshots = @(
        (Snapshot 'a' 'folder-A' 'HashA' 100 -Day 3),
        (Snapshot 'b' 'folder-A' 'HashA' 150 -Day 2),
        (Snapshot 'c' 'folder-A' 'HashA' 150 -Day 1),
        (Snapshot 'd' 'folder-B' 'HashA' 200),
        (Snapshot 'e' 'folder-A' 'hashA' 200),
        (Snapshot 'f' 'folder-A' 'HashA' 300 -Store 'store-B'),
        (Snapshot 'g' 'folder-A' 'HashA' 300 -MID '<different@example.invalid>')
    )
    $plan = @(New-VerifiedMovePlan -Group '1' -Snapshots $snapshots)
    Assert-Equal $plan.Count 2 'No moves across folders, stores, hashes or Message-IDs'
    Assert-Equal (($plan.EntryID | Sort-Object) -join ',') 'a,b' 'Only redundant items selected'
    Assert-Equal (($plan.KeepEntryID | Select-Object -Unique) -join ',') 'c' 'Largest and oldest tied item kept'
    Assert-Throws { New-VerifiedMovePlan -Group '1' -Snapshots @($snapshots[0],$snapshots[0]) } 'Reject duplicate snapshots'
    Assert-Equal (@(New-VerifiedMovePlan -Group '1' -Snapshots @($snapshots[3],$snapshots[4])).Count) 0 'Unmatched copies produce no moves'
    Assert-Equal (Test-QuarantinePath -FolderPath '\\Account\OutlookDuplicateAuditor-Quarantine-20261216\child') $true 'Exclude quarantine descendants'
    Assert-Equal (Test-QuarantinePath -FolderPath '\\Account\Дубликаты - карантин 20261216') $true 'Exclude legacy quarantine'
    Assert-Equal (Test-QuarantinePath -FolderPath '\\Account\Inbox') $false 'Do not exclude normal folders'
    $old = Join-Path $testDir 'OutlookDuplicates-older'
    $new = Join-Path $testDir 'OutlookDuplicateAudit-newer'
    $unrelated = Join-Path $testDir 'Unrelated'
    New-Item -ItemType Directory -Path $old,$new,$unrelated,(Join-Path $new 'scan') | Out-Null
    $oldCsv = Join-Path $old 'duplicates.csv'
    $newCsv = Join-Path $new 'scan\duplicates.csv'
    $otherCsv = Join-Path $unrelated 'duplicates.csv'
    foreach ($path in @($oldCsv,$newCsv,$otherCsv)) { 'Group;Copies' | Set-Content -LiteralPath $path -Encoding UTF8 }
    (Get-Item -LiteralPath $oldCsv).LastWriteTimeUtc = [datetime]::new(2026,1,1,0,0,0,[DateTimeKind]::Utc)
    (Get-Item -LiteralPath $newCsv).LastWriteTimeUtc = [datetime]::new(2026,1,2,0,0,0,[DateTimeKind]::Utc)
    $found = @(Get-RecentDiscoveryReports -Root $testDir -Limit 5)
    Assert-Equal $found.Count 2 'Only recognized report directories included'
    Assert-Equal $found[0].FullName $newCsv 'Latest report offered first'
    Assert-Equal (@(Get-RecentDiscoveryReports -Root $testDir -Limit 1).Count) 1 'Recent report limit'
    $planFile = Join-Path $testDir 'verified-plan.csv'
    $fingerprint = [Convert]::ToBase64String([byte[]](1..32))
    function PlanRow([string]$Move,[string]$Keep,[string]$Store='store-A') {
        [pscustomobject][ordered]@{
            Group='1'; Folder='Inbox'; StoreID=$Store; OriginalFolderID='folder-A'; MessageID='<test@example.invalid>'
            KeepEntryID=$Keep; EntryID=$Move; Fingerprint=$fingerprint; SizeBytes='123'
        }
    }
    @((PlanRow 'copy-a' 'keeper'),(PlanRow 'copy-b' 'keeper')) | Export-Csv -LiteralPath $planFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Equal (@(Read-VerifiedMovePlan -Path $planFile).Count) 2 'Verified plan can be reused'
    @((PlanRow 'copy-a' 'keeper'),(PlanRow 'copy-a' 'keeper')) | Export-Csv -LiteralPath $planFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-VerifiedMovePlan -Path $planFile } 'Reject repeated move target'
    @((PlanRow 'copy-a' 'keeper'),(PlanRow 'keeper' 'copy-b')) | Export-Csv -LiteralPath $planFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-VerifiedMovePlan -Path $planFile } 'Reject moving a keeper elsewhere in the plan'
    (PlanRow 'same' 'same') | Export-Csv -LiteralPath $planFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-VerifiedMovePlan -Path $planFile } 'Reject self-move'
    $invalidPlan=PlanRow 'copy-a' 'keeper'; $invalidPlan.Fingerprint='bad'
    $invalidPlan | Export-Csv -LiteralPath $planFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-VerifiedMovePlan -Path $planFile } 'Reject invalid fingerprint'
    $planDir = Join-Path $new 'verification'
    New-Item -ItemType Directory -Path $planDir | Out-Null
    (PlanRow 'copy-a' 'keeper') | Export-Csv -LiteralPath (Join-Path $planDir 'plan.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $plans = @(Get-RecentVerificationPlans -Root $testDir)
    Assert-Equal $plans.Count 1 'Plan picker only lists verification plans'
    Assert-Equal $plans[0].Name 'plan.csv' 'Plan picker never lists discovery CSV'
    $journalFile = Join-Path $testDir 'journal.csv'
    function JournalRow([string]$State,[string]$Old,[string]$NewID='',[string]$StoreID='store-A') {
        [pscustomobject][ordered]@{
            Time='2026-01-01T10:00:00'; State=$State; Group='1'; StoreID=$StoreID
            OriginalFolder='\\Account\Inbox'; OriginalFolderID='folder-A'; OldEntryID=$Old; KeepEntryID='keeper'
            NewEntryID=$NewID; MessageID='<test@example.invalid>'
            Quarantine='\\Account\OutlookDuplicateAuditor-Quarantine-20260101-100000-test'
            QuarantineFolderID='quarantine-A'
        }
    }
    $journalRows=@((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a'),(JournalRow 'BeforeMove' 'copy-b'))
    $journalRows | Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $parsed=Read-QuarantineJournal -Path $journalFile
    Assert-Equal $parsed.Completed.Count 1 'Restore only completed journal transactions'
    Assert-Equal $parsed.Pending.Count 1 'Incomplete last operation is flagged'
    Assert-Equal $parsed.Completed[0].NewEntryID 'moved-a' 'Use post-move item identity'
    (JournalRow 'Moved' 'copy-a' 'moved-a') | Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile } 'Reject moved entry without write-ahead record'
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-b' 'moved-a')) | Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile } 'Reject mismatched journal pair'
    $wrongFolder=JournalRow 'Moved' 'copy-a' 'moved-a'
    $wrongFolder.OriginalFolderID='other-folder'
    @((JournalRow 'BeforeMove' 'copy-a'),$wrongFolder) | Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile } 'Reject changed destination in journal pair'
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'same-new-id'),(JournalRow 'BeforeMove' 'copy-b'),(JournalRow 'Moved' 'copy-b' 'same-new-id')) |
        Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile } 'Reject duplicate post-move identity'
    $journalDir=Join-Path $new 'quarantine'
    New-Item -ItemType Directory -Path $journalDir | Out-Null
    $journalRows | Export-Csv -LiteralPath (Join-Path $journalDir 'journal.csv') -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $recentJournals=@(Get-RecentQuarantineJournals -Root $testDir)
    Assert-Equal $recentJournals.Count 1 'Only known quarantine journal paths listed'
    Assert-Equal $recentJournals[0].Name 'journal.csv' 'Journal picker returns quarantine logs'
    Assert-Equal (Get-QuarantineTimestamp -Name 'OutlookDuplicateAuditor-Quarantine-20260101-100000-test') '2026-01-01 10:00:00' 'Parse creation timestamp from folder name'
    Assert-Equal (Get-QuarantineTimestamp -Name 'OutlookDuplicateAuditor-Quarantine-unknown') '' 'No fabricated timestamp'
    $evidence=Get-MoveEvidence -KnownQuarantineIDs @('a','b') -LiveQuarantineIDs @('a','b','c') -LiveSourceIDs @('keeper') -OldEntryID 'old'
    Assert-Equal $evidence.Status 'MovedCandidate' 'One additional item and source ID absent is a candidate'
    Assert-Equal $evidence.NewEntryID 'c' 'Use only unjournalled quarantine identity'
    $evidence=Get-MoveEvidence -KnownQuarantineIDs @('a','b') -LiveQuarantineIDs @('a','b') -LiveSourceIDs @('old','keeper') -OldEntryID 'old'
    Assert-Equal $evidence.Status 'NotMovedCandidate' 'Source exists without an extra quarantine entry'
    Assert-Throws { Get-MoveEvidence -KnownQuarantineIDs @('a','b') -LiveQuarantineIDs @('a','c') -LiveSourceIDs @('keeper') -OldEntryID 'old' } 'Missing previously logged item blocks reconciliation'
    Assert-Throws { Get-MoveEvidence -KnownQuarantineIDs @('a') -LiveQuarantineIDs @('a','b','c') -LiveSourceIDs @('keeper') -OldEntryID 'old' } 'Two unjournalled items are ambiguous'
    $copyEvidence=Get-MoveEvidence -KnownQuarantineIDs @('a') -LiveQuarantineIDs @('a','b') -LiveSourceIDs @('old','keeper') -OldEntryID 'old'
    Assert-Equal $copyEvidence.Status 'CopyCandidate' 'Source present and extra item requires separate full fingerprint proof, never Moved'
    Assert-Equal $copyEvidence.NewEntryID 'b' 'Copy candidate identity must be the unique extra item' 
    Assert-Throws { Get-MoveEvidence -KnownQuarantineIDs @('a') -LiveQuarantineIDs @('a') -LiveSourceIDs @('keeper') -OldEntryID 'old' } 'Missing source and no extra candidate are ambiguous'
    $evidence=Get-MoveEvidence -KnownQuarantineIDs @() -LiveQuarantineIDs @('new') -LiveSourceIDs @() -OldEntryID 'old'
    Assert-Equal $evidence.NewEntryID 'new' 'First move recovery without known journal entries'
    $broken=JournalRow 'BeforeMove' 'copy-b'
    $broken.Quarantine=''; $broken.QuarantineFolderID=''
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a'),$broken) |
        Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $beforeHash=(Get-FileHash -LiteralPath $journalFile -Algorithm SHA256).Hash
    Assert-Throws { Read-QuarantineJournal -Path $journalFile } 'Restore/parser never silently infers missing destination'
    $normalized=Read-QuarantineJournal -Path $journalFile -InferMissingPendingDestination
    Assert-Equal $normalized.InferredPendingDestination $true 'Infer final missing destination only in explicit reconciliation'
    Assert-Equal $normalized.Pending[0].QuarantineFolderID 'quarantine-A' 'Infer exact prior destination ID for same store'
    Assert-Equal $normalized.Rows[-1].Quarantine $normalized.Completed[0].Quarantine 'Normalized output row can be copied into repaired journal'
    Assert-Equal (Get-FileHash -LiteralPath $journalFile -Algorithm SHA256).Hash $beforeHash 'Source file unchanged by inference'
    $anotherBefore=JournalRow 'BeforeMove' 'copy-c'
    $anotherAfter=JournalRow 'Moved' 'copy-c' 'moved-c'
    foreach ($row in @($anotherBefore,$anotherAfter)) {
        $row.QuarantineFolderID='quarantine-B'
        $row.Quarantine='\\Account\OutlookDuplicateAuditor-Quarantine-20260101-110000-test'
    }
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a'),$anotherBefore,$anotherAfter,$broken) |
        Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile -InferMissingPendingDestination } 'Reject conflicting previous quarantine identities'
    $otherStore=JournalRow 'BeforeMove' 'copy-b' -StoreID 'store-B'
    $otherStore.Quarantine=''; $otherStore.QuarantineFolderID=''
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a'),$otherStore) |
        Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile -InferMissingPendingDestination } 'Never infer across stores'
    $partial=JournalRow 'BeforeMove' 'copy-b'; $partial.QuarantineFolderID='conflicting-ID'; $partial.Quarantine=''
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a'),$partial) |
        Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile -InferMissingPendingDestination } 'Do not override conflicting nonempty destination'
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a'),
        (JournalRow 'BeforeMove' 'copy-b'),(JournalRow 'CopyOnly' 'copy-b' 'copied-b')) |
        Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $copyJournal=Read-QuarantineJournal -Path $journalFile
    Assert-Equal $copyJournal.Completed.Count 1 'CopyOnly never included in restorable Moved entries'
    Assert-Equal $copyJournal.CopyOnly.Count 1 'CopyOnly tracked separately'
    Assert-Equal $copyJournal.CopyOnly[0].NewEntryID 'copied-b' 'CopyOnly has exact quarantine identity'
    Assert-Equal $copyJournal.Pending.Count 0 'Confirmed CopyOnly closes ambiguous transaction'
    (JournalRow 'CopyOnly' 'copy-b' 'copied-b') | Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Assert-Throws { Read-QuarantineJournal -Path $journalFile } 'Reject CopyOnly without BeforeMove'
    $resumeRows=@((PlanRow 'copy-a' 'keeper'),(PlanRow 'copy-b' 'keeper'))
    $resumeFile=Join-Path $testDir 'resume-plan.csv'
    $saved=Write-ResumePlan -Rows $resumeRows -ExcludedStoreID 'store-A' -ExcludedEntryID 'copy-a' -Path $resumeFile
    Assert-Equal $saved $resumeFile 'Resume plan created at separate path'
    $remaining=@(Read-VerifiedMovePlan -Path $resumeFile)
    Assert-Equal $remaining.Count 1 'Resume plan excludes exactly one candidate'
    Assert-Equal $remaining[0].EntryID 'copy-b' 'Only non-sporadic candidate remains'
    Assert-Equal $resumeRows.Count 2 'Original plan array unchanged'
    Assert-Throws { Write-ResumePlan -Rows $resumeRows -ExcludedStoreID 'store-B' -ExcludedEntryID 'copy-a' -Path (Join-Path $testDir 'wrong.csv') } 'Cannot exclude an unrelated store item'
    # The unresolved journal remains byte-identical; only unrelated candidates are retained.
    $journalRows | Export-Csv -LiteralPath $journalFile -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $pendingJournal=Read-QuarantineJournal -Path $journalFile
    $journalBefore=(Get-FileHash -LiteralPath $journalFile -Algorithm SHA256).Hash
    $dRows=@((PlanRow 'copy-a' 'keeper'),(PlanRow 'copy-b' 'keeper'),(PlanRow 'same-group' 'keeper'),(PlanRow 'other-mid' 'keeper-other'),(PlanRow 'safe' 'keeper-safe'),(PlanRow 'cross-store' 'keeper-cross' 'store-B'))
    foreach ($r in $dRows) { $r.Folder=$pendingJournal.Pending[0].OriginalFolder }
    $dRows[3].Group='2'; $dRows[3].MessageID='<other@example.invalid>'
    $dRows[4].Group='3'; $dRows[4].MessageID='<safe@example.invalid>'
    $dRows[5].Group='2'; $dRows[5].MessageID='<other@example.invalid>'
    $defResult=[pscustomobject]@{ Status='Deferred'; Reason='MessageIDMismatch'; KnownCount=1; LiveCount=2; UnknownEntryID='unknown-Q'; ObservedMessageID='<other@example.invalid>' }
    $defDir=Join-Path $testDir 'deferred'; New-Item -ItemType Directory -Path $defDir | Out-Null
    $def=Write-DeferredResumePlan -Rows $dRows -Journal $pendingJournal -Resolution $defResult -OutputDirectory $defDir
    Assert-Equal $def.ExcludedCount 4 'Exclude prior completion, pending group and observed Message-ID in affected store'
    Assert-Equal $def.RemainingCount 2 'Keep unrelated and independent-store candidates'
    Assert-Equal ((@(Read-VerifiedMovePlan -Path $def.ResumePath).EntryID | Sort-Object) -join ',') 'cross-store,safe' 'Deferred resume contains only safe unrelated candidates'
    Assert-Equal (Test-Path -LiteralPath (Join-Path $defDir 'journal.csv')) $false 'Never fabricate repaired journal on deferral'
    Assert-Equal (Get-FileHash -LiteralPath $journalFile -Algorithm SHA256).Hash $journalBefore 'Original unresolved journal unchanged'
    Assert-Equal ((Import-Csv -LiteralPath $def.EvidencePath -Delimiter ';').Status) 'Unresolved' 'Separate evidence file is explicitly unresolved'
    $defResult.Reason='MessageIDUnavailable'; $defResult.ObservedMessageID=''
    $blankDir=Join-Path $testDir 'deferred-blank'; New-Item -ItemType Directory -Path $blankDir | Out-Null
    $blankDef=Write-DeferredResumePlan -Rows $dRows -Journal $pendingJournal -Resolution $defResult -OutputDirectory $blankDir
    Assert-Equal $blankDef.RemainingCount 1 'Unavailable Message-ID excludes affected store'
    Assert-Equal (@(Read-VerifiedMovePlan -Path $blankDef.ResumePath)[0].EntryID) 'cross-store' 'Only independent store remains when identity unknown'
    $defResult.LiveCount=3
    Assert-Throws { Write-DeferredResumePlan -Rows $dRows -Journal $pendingJournal -Resolution $defResult -OutputDirectory $blankDir } 'Reject deferral without unique extra item'
    $expected=@((JournalRow 'Moved' 'a' 'moved-a'),(JournalRow 'CopyOnly' 'b' 'copy-b'))
    $comp=Compare-QuarantineJournalIDs -ExpectedRows $expected -LiveIDs @('MOVED-A','copy-b','unexpected')
    Assert-Equal $comp.MatchedMoved 1 'Count exact journalled Moved identity'
    Assert-Equal $comp.MatchedCopyOnly 1 'Count CopyOnly separately'
    Assert-Equal $comp.Extra.Count 1 'Report extra identity without classifying it'
    Assert-Equal $comp.Extra[0] 'unexpected' 'Exact unjournalled identity'
    $comp=Compare-QuarantineJournalIDs -ExpectedRows $expected -LiveIDs @('moved-a','unexpected')
    Assert-Equal $comp.Missing.Count 1 'Detect missing ID even when counts equal'
    Assert-Equal $comp.Extra.Count 1 'Detect extra ID even when counts equal'
    Assert-Throws { Compare-QuarantineJournalIDs -ExpectedRows $expected -LiveIDs @('moved-a','MOVED-A') } 'Reject duplicate live ID rather than count it twice'
    Assert-Throws { Compare-QuarantineJournalIDs -ExpectedRows @((JournalRow 'BeforeMove' 'a')) -LiveIDs @() } 'Pending item cannot be considered expected destination'
    $bindPlan=PlanRow 'copy-a' 'keeper'
    $bindPlan.Folder='\\Account\Inbox'
    $bindJournal=JournalRow 'Moved' 'copy-a' 'moved-a'
    $bound=@(Get-QuarantineVerificationBindings -PlanRows @($bindPlan) -MovedRows @($bindJournal))
    Assert-Equal $bound.Count 1 'Exact original plan row bound to completed journal'
    Assert-Equal $bound[0].PlanRow.EntryID 'copy-a' 'Use original moving ID, not Message-ID search'
    Assert-Throws { Get-QuarantineVerificationBindings -PlanRows @($bindPlan) -MovedRows @((JournalRow 'Moved' 'different' 'new-id')) } 'Missing plan target blocks audit'
    Assert-Throws { Get-QuarantineVerificationBindings -PlanRows @($bindPlan) -MovedRows @((JournalRow 'CopyOnly' 'copy-a' 'new-id')) } 'CopyOnly never bound as final-audit target'
    Assert-Throws { Get-QuarantineVerificationBindings -PlanRows @($bindPlan) -MovedRows @($bindJournal,$bindJournal) } 'Duplicate journal moving identity blocks audit'
    $bindJournal.KeepEntryID='different-keeper'
    Assert-Throws { Get-QuarantineVerificationBindings -PlanRows @($bindPlan) -MovedRows @($bindJournal) } 'Wrong designated keeper blocks audit'
    # Automatic selection: two independent quarantines, same full original plan.
    $autoDir=Join-Path $testDir 'auto'; New-Item -ItemType Directory -Path $autoDir | Out-Null
    $j1=Join-Path $autoDir 'journal-1.csv'; $j2=Join-Path $autoDir 'journal-2.csv'
    $j3=Join-Path $autoDir 'journal-conflict.csv'; $jBad=Join-Path $autoDir 'journal-invalid.csv'
    @((JournalRow 'BeforeMove' 'copy-a'),(JournalRow 'Moved' 'copy-a' 'moved-a')) | Export-Csv -LiteralPath $j1 -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $second=@((JournalRow 'BeforeMove' 'copy-b'),(JournalRow 'Moved' 'copy-b' 'moved-b'))
    foreach ($r in $second) { $r.QuarantineFolderID='quarantine-B'; $r.Quarantine='\\Account\OutlookDuplicateAuditor-Quarantine-20260101-100001-test' }
    $second | Export-Csv -LiteralPath $j2 -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    Copy-Item -LiteralPath $j1 -Destination $j3
    (JournalRow 'Moved' 'copy-a' 'moved-a') | Export-Csv -LiteralPath $jBad -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $fullPlan=Join-Path $autoDir 'plan.csv'; $resumePlan=Join-Path $autoDir 'resume-plan.csv'
    $allPlanRows=@((PlanRow 'copy-a' 'keeper'),(PlanRow 'copy-b' 'keeper'))
    foreach ($r in $allPlanRows) { $r.Folder='\\Account\Inbox' }
    $allPlanRows | Export-Csv -LiteralPath $fullPlan -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $allPlanRows | Export-Csv -LiteralPath $resumePlan -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$j2) -PlanPaths @($fullPlan,$resumePlan)
    Assert-Equal $auto.SelectionBlocked $false 'Automatically select independent quarantine journals'
    Assert-Equal $auto.Journals.Count 2 'Two independent journals selected'
    Assert-Equal $auto.MovedCount 2 'Both completed Moved entries used for plan matching'
    Assert-Equal $auto.PlanMatches.Count 1 'Resume plans excluded from automatic final audit'
    Assert-Equal $auto.PlanMatches[0] $fullPlan 'Select the original matching plan'
    $otherDir=Join-Path $autoDir 'other'; New-Item -ItemType Directory -Path $otherDir | Out-Null
    $otherPlan=Join-Path $otherDir 'plan.csv'
    Copy-Item -LiteralPath $fullPlan -Destination $otherPlan
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$j2) -PlanPaths @($fullPlan,$otherPlan)
    Assert-Equal $auto.PlanMatches.Count 2 'Two fitting plans remain ambiguous, never pick newest'
    $allPlanRows[1].KeepEntryID='wrong-keeper'
    $allPlanRows | Export-Csv -LiteralPath $otherPlan -Delimiter ';' -Encoding UTF8 -NoTypeInformation
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$j2) -PlanPaths @($otherPlan)
    Assert-Equal $auto.PlanMatches.Count 0 'Wrong keeper prevents automatic plan selection'
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$j3) -PlanPaths @($fullPlan)
    Assert-Equal $auto.SelectionBlocked $true 'Conflicting journals block automatic selection'
    Assert-Equal $auto.Journals.Count 0 'No ambiguous journals submitted to audit'
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$jBad) -PlanPaths @($fullPlan)
    Assert-Equal $auto.SelectionBlocked $true 'Invalid journal blocks guessing'
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$j2) -PlanPaths @($fullPlan,(Join-Path $autoDir 'missing\plan.csv'))
    Assert-Equal $auto.PlanMatches.Count 0 'Unreadable original plan prevents automatic content audit'
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @($j1,$j1) -PlanPaths @($fullPlan)
    Assert-Equal $auto.SelectionBlocked $true 'Duplicate journal path blocks automatic selection'
    $auto=Get-AutomaticQuarantineInputs -JournalPaths @() -PlanPaths @()
    Assert-Equal $auto.Journals.Count 0 'No journals is an empty selection'
    # Finalization is separate from historical Moved: test pure ledger and eligibility.
    $fj=Join-Path $testDir 'finalization-source.csv'
    $fr=JournalRow 'Moved' 'copy-a' 'moved-a'
    $fjState=[pscustomobject]@{ Completed=@($fr); CopyOnly=@(); Pending=@() }
    $fs=Read-FinalizationState $fj $fjState
    $fp=PlanRow 'copy-a' 'keeper'
    $extra=[pscustomobject]@{
        Kind='Unjournalled'; SnapshotState='Read'; EquivalentState='EquivalentFound'; MatchingPendingCount='0'
        EntryID='extra-id'; MessageID=$fp.MessageID; Fingerprint=$fp.Fingerprint
        EquivalentEntryID='keeper'; EquivalentFolderID='archive'; EquivalentFolder='\Account\Archive'
        Journal=$fj; StoreID=$fr.StoreID; QuarantineFolderID=$fr.QuarantineFolderID; Quarantine=$fr.Quarantine
    }
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $true 'Exact unjournalled equivalent eligible for live recheck'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @() @()) $false 'Unrelated content never processed'
    $extra.StoreID='store-B'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $false 'Wrong store rejected'
    $extra.StoreID=$fr.StoreID; $extra.EntryID=$fr.NewEntryID
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $false 'Historical Moved cannot enter exception operation'
    $extra.EntryID='extra-id'; $extra.EquivalentEntryID='extra-id'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $false 'Self-equivalent rejected'
    $extra.EquivalentEntryID='keeper'; $extra.Fingerprint='bad'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $false 'Malformed fingerprint rejected'
    $extra.Fingerprint=$fp.Fingerprint
    $pf=JournalRow 'BeforeMove' 'copy-b'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @($pf)) $false 'Pending Message-ID or group protects exception'
    $pf.MessageID='<other@example.invalid>'; $pf.Group='99'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @($pf)) $true 'Independent pending group stays deferred'
    $fc=Read-CleanupAuditState $fj @($fr)
    Assert-Equal (Test-FinalizationFolderEligible $fjState $fc $fs $fr) $false 'Outstanding historical move protects empty folder'
    $cr=[pscustomobject][ordered]@{
        State='BeforeCleanup'; StoreID=$fr.StoreID; QuarantineEntryID=$fr.NewEntryID
        QuarantineFolderID=$fr.QuarantineFolderID; DestinationFolderID='trash'; DeletedEntryID=''; SourceJournal=$fj
    }
    Write-DurableCleanupRow $cr $fc.Path
    $cr.State='MovedToDeleted'; $cr.DeletedEntryID='trash-old'
    Write-DurableCleanupRow $cr $fc.Path
    $fc=Read-CleanupAuditState $fj @($fr)
    Assert-Equal (Test-FinalizationFolderEligible $fjState $fc $fs $fr) $true 'Accounted folder may be tested for actual emptiness'
    $fjState.Pending=@($pf)
    Assert-Equal (Test-FinalizationFolderEligible $fjState $fc $fs $fr) $false 'Unresolved original operation protects folder even when empty'
    $fjState.Pending=@()
    $copyOnly=JournalRow 'CopyOnly' 'copy-b' 'copy-only'
    $fjState.CopyOnly=@($copyOnly)
    Assert-Equal (Test-FinalizationFolderEligible $fjState $fc $fs $fr) $false 'CopyOnly protects folder'
    $fjState.CopyOnly=@()
    $fe=New-FinalizationRow $fr $fj 'BeforeExceptionMove'
    $fe.QuarantineEntryID=$extra.EntryID; $fe.MessageID=$extra.MessageID; $fe.Fingerprint=$extra.Fingerprint
    $fe.KeeperEntryID='keeper'; $fe.KeeperFolderID='archive'; $fe.KeeperFolder='\Account\Archive'
    $fe.DestinationFolderID='trash'; $fe.DestinationFolder='\Account\Trash'
    Write-DurableCleanupRow ([pscustomobject]$fe) $fs.Path
    Assert-Equal (Test-FinalizationUnchanged $fs) $false 'New finalization journal invalidates prior evidence'
    $fs=Read-FinalizationState $fj $fjState
    Assert-Equal (Get-FinalizationExceptionStatus $fs $fr 'extra-id') 'Pending' 'Before record alone is not completion'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $false 'Uncertain attempt blocks repetition'
    Assert-Equal (Test-FinalizationFolderEligible $fjState $fc $fs $fr) $false 'Uncertain attempt protects folder'
    $fe.State='ExceptionMovedToDeleted'; $fe.DeletedEntryID='trash-extra'
    Write-DurableCleanupRow ([pscustomobject]$fe) $fs.Path
    $fs=Read-FinalizationState $fj $fjState
    Assert-Equal $fs.Exceptions.Count 1 'Exception completion accounted independently'
    Assert-Equal (Get-FinalizationExceptionStatus $fs $fr 'extra-id') 'Completed' 'Completed exception is not new unknown'
    Assert-Equal (Test-FinalizationExceptionCandidate $extra $fs @($fp) @()) $false 'Completed exception cannot repeat'
    Assert-Equal $fjState.Completed.Count 1 'No synthetic historical Moved'
    $ff=New-FinalizationRow $fr $fj 'BeforeFolderRemoval'
    $ff.DestinationFolderID='trash'; $ff.DestinationFolder='\Account\Trash'
    Write-DurableCleanupRow ([pscustomobject]$ff) $fs.Path
    $fs=Read-FinalizationState $fj $fjState
    Assert-Equal (Get-FinalizationFolderStatus $fs $fr) 'Pending' 'Interrupted folder operation remains pending'
    $ff.State='FolderRemovedFromRoot'; $ff.DeletedEntryID='trash-folder'
    Write-DurableCleanupRow ([pscustomobject]$ff) $fs.Path
    $fs=Read-FinalizationState $fj $fjState
    Assert-Equal (Get-FinalizationFolderStatus $fs $fr) 'Retired' 'Completed retirement tracked'
    Assert-Equal (Test-FinalizationFolderEligible $fjState $fc $fs $fr) $false 'Retired folder cannot move again'
    Write-DurableCleanupRow ([pscustomobject]$ff) $fs.Path
    Assert-Throws { Read-FinalizationState $fj $fjState } 'Duplicate completion rejected'
    Write-Host "All $checks checks passed." -ForegroundColor Green
} finally {
    Remove-Item -LiteralPath $testDir -Recurse -Force
}
