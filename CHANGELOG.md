# Changelog

## 0.4.2

- Require three consecutive identical read-only canonical ID inventories before finalization (10-second intervals, up to 8 samples per active folder). Reopen the exact folder and validate the item/child counts and IDs on each sample.
- After cleanup in the same cycle, wait for the journal-predicted remaining IDs; defer instead of moving unexpected reappearing copies. Avoid content/attachment reads when the current count already disagrees.
- Compare the settled identities with the subsequent audit, recheck after equivalent search, and require stable emptiness for folders just emptied by exception moves. All live fingerprint, ledger and numeric consent checks remain.
- Skip equivalent search on incomplete folder audits, stabilize the final read-only audit, and label partial totals clearly.
- Add regression cases for changing counts, equal counts with changed IDs, failed reads, bounded retries and persistent unexpected IDs. A live 0.4.1 run confirmed independent moves and cleanups while deferring protected candidates; all 383 automated checks passed on Windows in GitHub Actions; new settling behavior still requires live Outlook integration testing.

## 0.4.1

- Defer only groups related to known earlier unresolved moves, by same-store Message-ID and exact old/keeper identities. Keep independent groups eligible, retain the original plan, and report deferred candidates.
- Apply the same protection during scoped cleanup and exception finalization; retain fail-closed handling for conflicting known journals. Filter any new resume plan to the actually eligible scope.
- Continue from a saved full plan via 4 → 7, with automatic fresh journal audit and a scoped cleanup offer, without a new full scan.
- Add mixed-plan, identity collision, unknown identity, and empty-plan regression tests. The 350 checks in 0.4.0 passed on Windows; the new checks still require a Windows run.

## 0.4.0

- Remove the beta suffix and use numeric, fail-closed confirmations instead of typed keywords.
- Automate the fresh scan/verification/quarantine cycle, keep the exact generated plan and journal, and offer scoped cleanup only after a complete read-only ID audit.
- Combine cleanup and finalization with one successful-mail budget, stop continuation on cancellation or uncertain outcome, and always perform a final read-only ID audit after the chain starts.
- Combine exception/folder approval into one numeric choice while preserving separate scope options and all live content/identity checks.
- Group independently matched historical plans without guessing; protect known IDs and same-store pending Message-IDs from other known runs. Restrict additional full content verification to explicit advanced selection.
- Reduce the main menu to five actions. Keep report-only, existing-plan and manual journal modes in advanced operations.
- Add regression cases for confirmation parsing, budget exhaustion and workflow guards. The previous beta passed 281 checks; re-test this orchestration in Outlook before public release.

## 0.4.0-beta

- Add separate confirmed finalization for unjournalled copies with original-plan fingerprint matches and live same-store physical-folder equivalents. Preserve pending, CopyOnly and unrelated items.
- Add separate confirmation to move truly empty, fully accounted root quarantine folders into same-store Deleted Items; protect folders with incomplete operations. Never purge Deleted Items.
- Write durable per-source finalization ledgers; recognize completed, pending, residue and retired-folder states in audits and prevent repeated actions.
- Block obsolete move reconciliation after cleanup or finalization and exclude already processed cleanup records during restore. Reuse shared special-folder scope.
- Add pure regression tests, updated bilingual usage documentation and publication checklist. Outlook integration of the new workflow remains to be tested.

## 0.3.4-alpha

- Account for validated historical cleanup ledgers in quarantine ID and content audits; completed absent IDs are not reported as missing. Separately report completed IDs still present and pending cleanup attempts.
- Detect changes to cleanup ledgers during audit; retain source journal and plan identity checks. Unknown and unresolved original moves remain separate exceptions.
- Avoid repeating deep pair checks when no outstanding Moved rows remain. Add pure tests for missing, completed, residue, pending, CopyOnly and changed inputs. No Outlook messages or journals are modified during audit.

## 0.3.3-alpha

- Exclude default special-folder IDs, paths and subtrees in new discovery, including Trash; retain compatibility with historical reports.
- Offer an explicit RETURN confirmation in menu 5 only for journalled Moved copies originally taken from the exact current default Trash folder of the same store. Require original plan/journal binding and full live fingerprints of both copies; no fallback to arbitrary Trash items. Preserve ordinary cleanup's outside-Trash keeper requirement and separate CLEAN confirmation.
- Keep existing cleanup ledgers, limit and pending/unjournalled protections. Add guard regression tests.

## 0.3.2-alpha

- Try a previously verified equivalent locator when a direct keeper ID resolves to an excluded folder, not only when the ID cannot be opened.
- Preflight keeper locations and batch-search only unresolved candidates in approved same-store physical folders. Require exact full fingerprints and recheck both items live before any move. Record search evidence and leave unresolved copies in quarantine.
- Preserve existing cleanup ledgers and exclude all prior attempts.

## 0.3.1-alpha

- Preflight a short, explicit temporary attachment directory and add SaveAsFile diagnostics (directory existence, length, HRESULT, stage).
- On attachment save failure, retry the same exact message via current Outlook table identifiers while keeping the table open; never retry the move or weaken the fingerprint requirements. Reuse the table per folder.
- Stop after five consecutive or twenty total attachment read errors. Preserve existing cleanup ledgers and exclude previously attempted IDs.

## 0.3.0-alpha

- Add experimental interactive quarantine cleanup (main menu 5) with explicit CLEAN confirmation and default ten successful transfers. Move only positively journalled items to the same store’s default Deleted Items, verifying each full fingerprint and retained same-store counterpart live. No permanent deletion or folder removal.
- Exclude unjournalled items, pending and CopyOnly records, and plans related to pending groups or Message-IDs. Treat the prior equivalent report only as a locator; skip unavailable or changed identities.
- Persist and flush a separate per-source write-ahead cleanup ledger and a run journal; exclude prior attempts and block uncertain pending cleanup. Add pure tests for keeper scope, group protection and ledger lifecycle.
- Cleanup-aware inventory/restore still requires additional integration work; original quarantine audit remains historical.

## 0.2.6-alpha

- Automatically inspect unjournalled and pending discrepancies using the unique original plan, without repeating the deep audit of accounted pairs. Independently search same-store equivalents, record possible pending fingerprint matches, and report exact-source observations; never repair or delete based on these matches.
- Support both orientations of the two-column Outlook table array, handle ambiguous 2x2 arrays conservatively, and display the actual table fallback reason.
- Extend regression checks for all snapshot scopes, transposed/square arrays and safe fallback.

## 0.2.5-alpha

- When the keeper cannot be opened by its saved ID or its folder changed in the original store, automatically search the original mailbox for an equivalent by Message-ID and the complete unchanged fingerprint. Search physical mail folders in one pass per affected store; exclude quarantine and standard trash/drafts/outbox/junk folders.
- Record equivalent observations separately, including actual folder and ID, without changing exact-ID NeedsReview status or authorizing deletion. Add regression tests for scope, fingerprint and table parsing.

## 0.2.4-alpha

- Fix final content audit: explicitly pass AllowQuarantine to the destination snapshot only. The previous call incorrectly rejected every quarantined item before comparing its fingerprint or opening the keeper. The exact folder and fingerprint checks remain unchanged.
- Report failure stage, first distinct reasons, grouped reasons and separate quarantine/keeper counts; add a regression check for the two snapshot call sites.

## 0.2.3-alpha

- Simplify the main menu to finding/quarantining duplicates, quarantine checks, restore, and advanced operations. All command-line modes remain compatible.
- After interactive quarantine, automatically compare the exact new journal with live destination IDs; no retries or mail changes.
- Automatically inspect inventory and saved journals and suggest a final content audit only with one exactly matching full plan. Conflicting/unreadable journals and multiple matching plans require manual selection. Resume plans are not suggested for final audit.
- Add pure tests for independent, conflicting, missing and invalid journal/plan selection.

## 0.2.2-alpha

- Add read-only final content audit of completed Moved journal entries against the original verified plan, including full supported fingerprints of quarantine items and designated keepers.
- Open live table identities once and cache shared keeper snapshots; exclude unjournalled, CopyOnly and pending items, write incremental observations and report incomplete results. No deletion mode.

## 0.2.1-alpha

- Add read-only multi-journal quarantine ID audit, with exact matched, missing, unjournalled and pending counts rather than assuming equal counts imply equal identity.
- Reuse efficient identity-table canonicalization without opening attachments or capturing a candidate. Correlate older skip reports by old ID and folder path; flag incomplete audits and duplicate destination selections.

## 0.2.0-alpha

- Defer a pending transaction when one unique, fully accounted-for extra quarantine item has a different or unavailable Message-ID. Never fabricate a repaired Moved/CopyOnly journal.
- Write separate unresolved evidence and exclusion reports; produce a validated resume plan omitting prior journalled targets, the pending group and observed Message-ID/identity in the affected store. If Message-ID cannot be read, defer the whole affected store.
- Stop live quarantine on this outcome; resume only via explicit selection of the filtered plan and normal live pair verification.

## 0.1.9-alpha

- Retain the unique unjournalled quarantine item from its successful table-ID lookup and fingerprint that same object while the table remains open. Do not reopen it by its permanent ID.
- Require complete journal ID coverage and a unique candidate before reading its content; release retained COM references on success and all error paths.

## 0.1.8-alpha

- Handle alternate MAPI table identities: resolve unmatched quarantine rows to permanent item IDs while the table is alive and verify the exact parent folder. Keep all journal-ID coverage checks.
- Use positive direct lookup of the old source item to avoid a full source-folder traversal; absent/conflicting lookup requires provider CompareEntryIDs checks across the complete source table. No classification from string inequality alone.
- Preserve full fingerprint and keeper checks, and show progress during alternate-ID resolution.

## 0.1.7-alpha

- Read full folder EntryID tables in bulk with GetTable/GetArray rather than opening every item. Require matching folder/table counts, valid unique IDs and keeper membership; retain prior fingerprint checks.
- Show individual reconciliation stages and attachment read/hash progress; stop on invalid table results instead of silently falling back.

## 0.1.6-alpha

- Classify a unique extra quarantine item with its old source ID still present as `CopyOnly` only after all three live fingerprints (source, quarantine item, keeper) match the verified plan.
- Exclude `CopyOnly` records from automatic Restore; preserve the exact quarantine ID and write a separate validated resume plan omitting only the ambiguous source entry.
- After a copy-only outcome during a live Move error, stop safely and offer the resume plan in the menu; never retry the uncertain move.

## 0.1.5-alpha

- Recover missing destination ID/path on the final pending legacy journal record only from a single consistent prior destination for the exact same store, followed by full live reconciliation.
- Keep original journals immutable; write only a validated repaired copy.
- Record destination identity from the previously validated per-store snapshot; do not write blank destination values or invoke Move without confirmed identity.
- Add tests for missing fields, conflicting destinations, cross-store rejection, and unchanged original journal.

## 0.1.4-alpha

- Reconcile an incomplete move against the verified plan, exact folder/item IDs and full fingerprints; preserve the source journal and emit a separate completed journal.
- On Outlook Move errors, continue only when exact reconciliation confirms the move; otherwise stop without retrying.
- Reopen destination folders by ID for each move instead of caching COM folder objects.
- Immediate skip logging and reduced console noise for previously moved candidates.
- Synthetic tests for ambiguous and unambiguous recovery evidence.

## 0.1.3-alpha

- Restore completed quarantine transactions by exact journalled Outlook IDs and folder identities, with RESTORE confirmation and a separate write-ahead restore journal.
- Skip missing, moved or changed entries; do not guess unresolved BeforeMove operations or recreate folders.
- Read-only inventory of quarantine folders, message counts, estimated sizes and timestamps derived from names.
- Menu options 5 and 6, CLI Restore/Manage, and recent journal selection.
- Tests for journal pairing, ambiguous identities, incomplete records and quarantine timestamps.

## 0.1.2-alpha

- Quarantine menu now uses an existing verified plan.csv instead of recalculating the entire audit.
- Added explicit -PlanPath CLI and recent verification plan picker.
- Validate plan schema, SHA-256 fingerprints, unique move targets, and protect all keeper IDs.
- Live revalidation of each selected copy and its keeper before every move remains mandatory.
- Move cap counts successful moves; stale or changed entries are skipped.

## 0.1.1-alpha

- Interactive console menu when launched without parameters.
- Recent discovery report picker and manual CSV path.
- Full scan + verification workflow in one menu action.
- Quarantine limit prompt; existing confirmation remains mandatory.
- Command-line automation is unchanged.

## 0.1.0-alpha

- Local discovery with Outlook folder picker and recursive scanning.
- Run-specific CSV with candidate groups, summary and read errors; legacy CSV accepted.
- Strict report validation and independent same-folder/store grouping.
- Deep verification including HTML and SHA-256 of ordinary file attachments.
- Explicit quarantine confirmation, default 10-item limit, revalidation before each move and move journal.
- English and Russian documentation, synthetic planning tests, and Windows CI configuration.
- No permanent deletion or automated restore.
- Deep verification and quarantine still require real Outlook integration testing.
