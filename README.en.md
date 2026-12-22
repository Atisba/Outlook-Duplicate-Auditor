# Outlook Duplicate Auditor

[![PowerShell checks](https://github.com/Atisba/Outlook-Duplicate-Auditor/actions/workflows/ci.yml/badge.svg)](https://github.com/Atisba/Outlook-Duplicate-Auditor/actions/workflows/ci.yml)

**Version 0.4.2** · a local email duplicate utility for classic Outlook on Windows.

Discover duplicate candidates, compare message content and SHA-256 attachment fingerprints, and move verified extra copies into quarantine. Each ordinary duplicate group keeps a verified copy in its original folder. No permanent deletion or Trash purge.

[Русская документация](README.md)

## Requirements

- Classic Outlook for Windows (including Microsoft 365) with a configured mail profile. New Outlook, Outlook on the web and macOS are not supported.
- Windows PowerShell 5.1 (`powershell.exe`), no administrative rights or third-party modules.
- Fully synchronized mail and local disk space for temporary attachment hashing.
- A backup. Do not reorganize a mailbox or run concurrent instances while moving items.

## Quick start

Extract or clone the project and open classic Outlook. Inspect the scripts before running them. If downloaded scripts are blocked and your organization's policy permits unblocking trusted files:

```powershell
Get-ChildItem -Recurse -File -Include *.ps1,*.psm1 | Unblock-File
.\Invoke-OutlookDuplicateAudit.ps1
```

Do not override organizational execution policy. The console uses Russian menu labels; the numbers below correspond to the displayed options.

| Menu | Action |
|---|---|
| 1 | Automated workflow: discovery → quarantine → cleanup |
| 2 | Check quarantine (read-only) |
| 3 | Restore messages (confirmation required) |
| 4 | Advanced operations |
| 5 | Clean and finalize quarantine |
| 0 | Exit |

### 1 — Automated workflow

1. Select the mailbox root or folder in Outlook. Discovery and deep verification run automatically, generate reports and display the count and size of verified copies.
2. Enter a move limit (Enter = 10, 0 = all eligible, B = back). Inconsistent known journals block the move; groups related to earlier unresolved operations are deferred while independent groups remain eligible. The original plan is preserved and exclusions are recorded in `quarantine/protected-excluded.csv`. Type **1** to confirm moving into quarantine; 0 or Enter leaves the report only.
3. The tool automatically checks the new quarantine against its actual journal. Any incomplete audit, missing or unexpected ID, pending move or CopyOnly blocks chained cleanup.
4. If the check succeeds, the tool offers cleanup of **this run's quarantine only**, using the original plan it just generated. Confirm with 1 or decline to keep the items in quarantine.
5. Finalization checks exceptions and eligible empty folders. When eligible exception copies exist, select **1** for both copies and folders, **2** for copies only, **3** for folders only, or 0/Enter to decline. If only empty folders are eligible, a simple 1/0 prompt is displayed. The tool then performs a final read-only journal audit.

Before finalization, the tool requires three consecutive identical canonical ID snapshots, ten seconds apart, with at most eight attempts per folder. Immediately after cleanup the remaining IDs must also match the journal-predicted residue. Unexpected IDs or unstable results defer finalization instead of causing another move; see `finalization/stabilization.csv`. Use 2 or 4 → 4 for a later read-only check, then 5 or 4 → 9 for confirmed finalization if appropriate. Stable local observations do not prove server synchronization is complete.

All mailbox-changing stages require explicit numeric consent. Enter and unrecognized input never confirm a move. An uncertain transfer or a failed check stops or skips the affected operation; it is not retried blindly.

### 2 — Check quarantine

Inventory, journal selection, exact ID comparison and exception-only content checks when the original plan is unambiguous. No mail changes; no full rehashing of completed historical pairs. For additional content verification select 4 → 5.

### 3 — Restore

Select the original journal, a limit and numeric confirmation. Only completed, outstanding Moved records can be restored by exact destination ID and original folder identity. CopyOnly, pending, unjournalled or already cleaned records are not automatically restored. This mode does not restore messages from Deleted Items after cleanup.

### 5 — Clean and finalize existing quarantines

The tool finds compatible journals and a unique full original plan automatically. If there are several independently bound plan sets, select one. It refuses to guess among conflicting or ambiguous inputs; pending same-store Message-IDs or known item identities from another known run protect only the affected groups, not the entire plan.

- Set one shared successful-message limit for ordinary cleanup and exceptions. Default 10; 0 means all eligible. Confirm ordinary cleanup with **1**. Historical copies originally taken from the same default Trash require separate numeric consent to return them there.
- The next stage automatically checks exceptions and eligible empty folders, using the remaining message budget. When exhausted, only empty folders can be handled. Cancellation, an error or an interrupted cleanup prevents automatic continuation.
- The final read-only ID audit runs automatically after the chain starts, including after a reported error.

Every ordinary cleanup pair is rechecked against its full original fingerprint, using a distinct safe keeper in the same store. Exception processing requires a plan fingerprint match, a current equivalent outside quarantine and excluded folders, and no association with pending operations or previously accounted IDs. Empty folder retirement requires exact folder identity, zero items, zero child folders and accounted history. Folder retirement moves the folder to same-store Deleted Items, not permanent deletion.

## Advanced operations

| Menu | Action |
|---|---|
| 4 → 1 | Discovery only |
| 4 → 2 | Deep verification of discovery CSV |
| 4 → 3 | Reconcile an interrupted original move before cleanup/finalization |
| 4 → 4 | Manual journal ID audit |
| 4 → 5 | Manual content audit |
| 4 → 6 | Clean/finalize selected journals |
| 4 → 7 | Move using an existing full plan, with scoped cleanup offered after successful audit, or resume plan (move and audit only) |
| 4 → 8 | Discovery + deep verification, report only |
| 4 → 9 | Finalize selected quarantine journals only |

Existing CLI modes remain available:

```powershell
.\Invoke-OutlookDuplicateAudit.ps1 -Mode Scan
.\Invoke-OutlookDuplicateAudit.ps1 -Mode Audit -CsvPath 'C:\reports\duplicates.csv'
.\Invoke-OutlookDuplicateAudit.ps1 -Mode Quarantine -PlanPath 'C:\reports\plan.csv' -MaxMoves 10
.\Invoke-OutlookDuplicateAudit.ps1 -Mode Restore -JournalPath 'C:\reports\journal.csv' -MaxMoves 10
.\Invoke-OutlookDuplicateAudit.ps1 -Mode Manage
.\Invoke-OutlookDuplicateAudit.ps1 -Mode CheckQuarantine -JournalPaths @('C:\reports\journal.csv')
.\Invoke-OutlookDuplicateAudit.ps1 -Mode VerifyQuarantine -JournalPaths @('C:\reports\journal.csv') -PlanPath 'C:\reports\plan.csv' -MaxChecks 10
```

For an explicitly selected set outside Documents, the standalone scripts are also available:

```powershell
.\src\Clear-OutlookQuarantine.ps1 -JournalPaths @('C:\reports\journal.csv') -PlanPath 'C:\reports\plan.csv' -OutputDirectory 'C:\reports\new-cleanup' -MaxMoves 10
.\src\Finalize-OutlookQuarantine.ps1 -JournalPaths @('C:\reports\journal.csv') -PlanPath 'C:\reports\plan.csv' -OutputDirectory 'C:\reports\new-finalization' -MaxMoves 10
```

Use a new output directory and the **full original plan**, not a filtered resume plan, for cleanup or finalization. Do not run original move reconciliation after cleanup/finalization. A before record without a confirmed completion requires review, not automatic retry.

## Reports and limitations

Default reports are stored under Documents in unique `OutlookDuplicateAudit-*` folders:

- `scan/duplicates.csv` — Message-ID candidate groups.
- `verification/plan.csv` — verified targets, retained copies, and fingerprints.
- `quarantine/journal.csv` — source and destination identities, BeforeMove/Moved and pending records.
- Beside the original journal: `journal.csv.cleanup.csv` and `journal.csv.finalization.csv` contain separate write-ahead and completion evidence.
- `quarantine-audit/`, `cleanup/`, `finalization/`, `post-cleanup-audit/` contain the respective workflow reports. Individual/manual modes may use different directories.

Keep all original plans, journals and adjacent ledgers together at their original paths. Never edit records to manufacture a successful move. An equivalent does not establish that a historical interrupted move succeeded.

The fingerprint compares selected message metadata, text, HTML and ordinary attachment bytes, not all MAPI properties. Mail without accessible Message-ID, incomplete content and unsupported formats may be skipped. Intentional cross-folder copies are not ordinary duplicate targets. Special folders are excluded from new discovery. ID matches alone do not prove content preservation. Outlook or the server may apply independent retention policies, and moving messages within a store does not guarantee reclaimed quota or continued availability in Deleted Items.

## Testing

The previous 0.4.0-beta build passed 281 automated checks and was exercised against a real mailbox through discovery, quarantine, cleanup, exception handling and post-cleanup audit. Version 0.4.0 passed all 350 automated checks on Windows, but the live workflow exposed an overly broad pending-operation block. Version 0.4.1 restricts that block to affected groups and adds regression tests. A live 0.4.1 run moved and cleaned independent copies and deferred protected candidates, but Outlook exposed changing quarantine counts after cleanup. Version 0.4.2 adds bounded identity settling before finalization. [All 383 automated checks passed on Windows in GitHub Actions](https://github.com/Atisba/Outlook-Duplicate-Auditor/actions/runs/51166892722). The new settling behavior still requires live integration testing in classic Outlook with a backed-up or disposable mailbox.

```powershell
powershell.exe -NoProfile -File .\tests\Test-AuditCore.ps1
```

[Integration checklist](TESTING.md) · [Changelog](CHANGELOG.md) · [Security](SECURITY.md) · [Contributing](CONTRIBUTING.md)

MIT license. Never publish real mailbox reports, identifiers or attachment exports.
