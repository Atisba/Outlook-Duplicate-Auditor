# Integration test checklist (classic Outlook, Windows PowerShell 5.1)

Use an isolated test Outlook profile or backed-up test mailbox. Do not begin with production mail.

- Launch without arguments: verify main menu options 1–5, 0 to exit, report selection, manually entered CSV paths, bad choices, and return to menu after completion.
- Confirm direct CLI modes still work without prompting for a menu selection.
- Create two copies of a test message with an Internet Message-ID in one folder and another in a different folder.
- Run Scan; verify summary counts, exactly one RunID, distinct entry IDs and all group members.
- Run Audit with the generated CSV; verify that no item moved or changed read state.
- Save two messages with identical attachment names and sizes but different file bytes; ensure the deep verifier never puts them in the same move subgroup.
- Test different HTML formatting, read state, categories, sender/recipients and sensitivity.
- Test flagged, RTF, signed/encrypted, embedded-message and header-only mail; ensure unsupported items are skipped.
- Test missing/stale IDs or changed folders. Verify skip records and no move.
- Test two stores with same-named folders; confirm copies are not grouped across stores.
- Run Quarantine against the existing plan.csv with a single candidate; verify it does not re-audit the entire discovery CSV. Run Quarantine with a single candidate; cancel confirmation once and confirm no quarantine folder is created.
- Run Quarantine with `-MaxMoves 1` and confirm only one verified extra copy moves, a keeper remains in its source folder, and the journal contains BeforeMove and Moved entries.
- Run Manage and confirm the quarantine folder has the expected count and size.
- Run Restore with the original quarantine journal, cancel once, and verify no mailbox changes.
- Restore one test copy; verify exact original folder, BeforeRestore/Restored records and the new entry ID.
- Rerun Restore on the same journal; verify the restored record is skipped rather than copied or moved again.
- Test missing or renamed original folder, a changed quarantine folder, and incomplete BeforeMove journal; confirm no guessed recovery.
- Run Manage again; verify reduced item count and retained empty folder after all copies are restored.
- Confirm temp attachment files are removed after normal completion; verify behavior with a forced read/write failure.
- Confirm output path is unique and no source mailbox export or real personal data enters version control.

GitHub Actions tests only pure planning/report logic and parsing. All COM integration steps above are manual until a disposable Outlook test environment is available.

- Test recovery in a disposable mailbox: a completed move with a deliberately copied/truncated journal (last Moved record omitted) must resolve only the unique unjournalled item matching the verified plan. The original journal must remain unchanged.
- Test a journal with BeforeMove and no actual move; require the source ID and full fingerprint plus exact quarantine counts before closing the pending record in the new journal.
- Test multiple unknown items, a missing journalled item, moved/renamed folders, modified fingerprints and interrupted enumeration; no valid repaired journal should be produced.
- Reuse the same plan after successful reconciliation and confirm previously moved items are skipped without rehashing attachments.

- Test legacy journal whose final BeforeMove has blank Quarantine/QuarantineFolderID. Only same-store unanimous prior destination is admissible, and the original file must remain byte-identical; conflicting paths/IDs or no prior data must stop reconciliation.

- In a disposable mailbox, simulate a pending BeforeMove with exactly one extra quarantine copy while the source and keeper remain. Verify all three plan fingerprints before reporting CopyOnly; assert no mailbox changes, a separate repaired journal, and a resume plan excluding exactly that source (same StoreID and EntryID). Restore must not restore CopyOnly. Repeat with mismatching source, keeper or quarantine fingerprint and confirm fail-closed behavior. In the automatic Move-error path verify the batch stops and does not retry the ambiguous candidate.

- On a disposable mailbox compare GetTable/GetArray EntryIDs with the former exhaustive Items.Item enumeration (including an empty folder, a single item, large folders, and mixed item types). Validate identical sets and counts, fail-closed on mismatched count, duplicate IDs, and missing keeper. Record elapsed time for each folder and verify that only the keeper and ambiguous item(s) are opened for fingerprinting. Simulate an interrupted provider call; mode 7 must not modify mail or the original journal.

- Test providers returning short-term/alternate table IDs different from MailItem.EntryID. Same-folder direct source evidence must not be rejected by string mismatch. With direct old item present, require no source enumeration; resolve only unmatched quarantine IDs, ensure every prior permanent ID is covered and exactly one extra matches the plan before CopyOnly. An alias resolving to a duplicate, wrong parent, missing known ID, provider lookup/comparison failure or source-table contradiction must prevent a repaired journal. Exercise the negative-source branch with CompareEntryIDs aliases of both keeper and old item.

- Simulate a provider returning a usable table-scoped ID but blocking or failing when a permanent ID is reopened. Ensure the extra item is fingerprinted from the retained object only after complete ID coverage, with no second lookup; verify the retained reference is released on success, mismatched fingerprint, ambiguous extra items and errors.

- With exactly one extra quarantine item and all known IDs covered, simulate a different or blank Message-ID. Verify Deferred is not Moved/CopyOnly; original journal and plan stay byte-identical; only unrelated candidates enter resume-plan.csv. Verify all settled targets, the pending group, any observed Message-ID/identity in the affected store are excluded, and the entire store is excluded when Message-ID is unavailable. Check that the live Move-error path stops without adding a completed record.

- Run advanced menu 4 → 4 with one journal for each of several quarantines. Include a journal with a final incomplete BeforeMove, a quarantine with equal counts but one ID missing and one unjournalled, and a quarantine with multiple unjournalled items. Verify all discrepancies are reported without modification; repeated folder selection is rejected, child folders are flagged, and a provider failure is reported as an incomplete audit. Verify skip correlations never count as a proof of movement.

- Run advanced menu 4 → 5 with the full original verified plan and distinct quarantine journals. Test a matching pair, changed/missing keeper, changed quarantine fingerprint, unidentified item, CopyOnly and pending record, wrong plan, and limited run. Verify only Moved rows with exact plan identity and both fingerprints become PairVerified observations; no mail changes, no deletion plan, checkpoints on interruption, and incomplete folder/input-change warnings. Test providers where reopening the permanent ID fails but live table ID works.

- Run the interactive menu without arguments; verify 1 → 1 is read-only Scan + Audit, 1 → 2 requires MOVE, 3 requires RESTORE, and 0 returns from a submenu. All legacy CLI modes should behave as before.
- After an interactive move, verify the ID audit uses only the journal of that invocation and never retries or repairs an uncertain transfer. Cancellation before a journal exists must not launch it.
- Run main menu 2 with three independent quarantine journals and a single full matching plan. Verify inventory and ID audit run automatically, the selected files are printed, and the optional content audit skips on Enter or uses the chosen limit. Test unrelated plans, conflicting journals covering one folder, unreadable journals, two equally matching plans, missing journals, reports outside Documents and folder access failures. No automatic content check is authorized by a resume plan; no automatic deletion/restore occurs.

- Regression: check at least ten known moved pairs in final audit. A quarantine snapshot must accept the exact quarantine folder and still compare the original fingerprint; the keeper must be in the original folder. Verify first failure reasons are visible and review-reasons.csv counts agree with the summary.

- Move verified keeper items into another mail folder in the same test mailbox after completing a quarantine move. Run final audit with limit 10. Confirm exact-ID status remains NeedsReview, equivalent-keepers.csv identifies only same-store, non-quarantine matches with the complete original fingerprint, and no mail is modified. Test same Message-ID with changed attachment/metadata, a matching item only in another store, quarantine or Deleted Items, folder-table failure and item enumeration fallback. One equivalent may satisfy several pairs but must not be reported as proof of multiple original identities.

- With unjournalled extras and a pending record, run main menu 2, then skip the optional full-content check with Enter. Verify exception-audit hashes only the extras and exact pending source (when accessible) and searches only their equivalence criteria. Compare matching/nonmatching Message-ID and fingerprint combinations; ensure a different quarantine or store does not associate an extra with a pending record. Neither a matching extra nor an independent equivalent may rewrite the journal or authorize deletion. Verify both column-first and row-first table arrays; an ambiguous square array should fall back.

- In a disposable or backed-up test mailbox, run main menu 5, first cancel CLEAN and confirm that no messages or ledgers change. Then limit to one/test ten and confirm each copy is sent to the same store’s standard Deleted Items folder only after both live fingerprints match; observe B/A ledger entries with the new destination ID. The keeper must remain outside quarantine, trash, junk and draft folders. Check equivalent report as locator only, stale/wrong keeper, changed fingerprints, cross-store/excluded-folder targets, unjournalled, CopyOnly and pending-linked records, and repeat-run exclusion. Simulate an error after BeforeCleanup and verify future runs stop rather than retry. No permanent deletion or empty-folder operation is permitted. Since 0.3.4 mode 2 accounts for validated cleanup ledger entries; see the specific checks below.

- For 0.3.1, resume a backed-up mailbox with existing cleanup ledgers, confirm previously handled IDs are excluded, then try ten successful transfers. Check temporary directory preflight, read-only exact table-ID fallback on SaveAsFile errors, no fingerprint relaxation, stage/HRESULT logging, and halt after repeated errors. Verify table/recheck behavior on the actual Outlook provider.

- For 0.3.2, set an old keeper ID that resolves in Deleted Items (or quarantine); confirm it is rejected even when Outlook opens it. Try a safe alternate locator, then remove it and verify batch lookup only in permitted physical folders of the same store. Only matching full fingerprints may proceed to the normal fresh two-item verification and journalled Move; absent equivalents remain quarantined. Resume using prior cleanup ledgers.

- For 0.3.3, select a mailbox or a special-folder subtree in discovery and confirm standard special folders are skipped by actual ID/path, including descendants. Test historical Trash candidates against same-store plan/journal/current default Trash identity, wrong IDs, normal-folder source, CopyOnly, and changed/missing keeper fingerprints. Cancel RETURN and confirm no legacy Trash rows move. On a small backed-up test, confirm RETURN only processes the exact historical Trash rows, both fingerprints match, and completion records retain compatibility. Ordinary cleanup still requires CLEAN and a keeper outside Trash.

- For 0.3.4, use a mailbox with prior cleanup ledgers: run menu 2, verify completed absent IDs are accounted separately and genuine unjournalled/pending/remaining rows are unchanged. Test a completed old ID still present, pending BeforeCleanup present/absent, invalid/changed ledger and a completely empty accounted quarantine. Check that the ordinary content audit excludes prior cleanup records and that menu 2 does not repeat deep checks with zero outstanding Moved. No current Trash contents, originals of previously processed pairs, or permission to expunge are asserted by this audit.

## Historical 0.4.0-beta integration checklist

The options and word prompts in historical entries describe earlier builds. For current menu numbers and numeric consent, see the 0.4.0 checklist below.

These checks require Windows PowerShell 5.1 and classic Outlook with a disposable or backed-up test mailbox. Pure tests cover journal transitions, pending-group protection, invalid fingerprint, independent pending group, prior cleanup protection, repeated attempts and retired state; they are not COM integration tests.

- Complete a small ordinary quarantine and cleanup. Create an unjournalled copy with an exact full fingerprint from the plan in that quarantine, with a matching normal-folder keeper. Include a different fingerprint, a pending-associated copy, an original journalled ID, and a keeper only in Trash. Verify menu 6 performs an exception-only audit and refuses unsafe candidates. First cancel both prompts, then test one exception with EXCEPTIONS; verify its separate before/after record and exact destination in the same store. Ensure the source journal is unchanged.
- Create an empty fully accounted root quarantine, one nonempty quarantine, one with child folders and an empty one with an unresolved original BeforeMove or CopyOnly. Confirm FOLDERS moves only the empty fully accounted folder to standard Deleted Items. Check name collision, changed path, changed counts, and that no permanent deletion occurs.
- Interrupt finalization between its before/after writes on a disposable mailbox. Confirm subsequent finalization fails closed; menu 2 reports the discrepancy or incomplete audit rather than treating it as success. Do not simulate interruption on production mail.
- Run menu 2 after completion and on a second launch. Confirm historical cleanup IDs and completed exceptions are not reprocessed, retired root folders are accounted for, and the original pending operation is still visible. Check repeated menu 6 is a no-op unless new eligible exceptions appear.
- Verify old reconciliation refuses any source with cleanup/finalization ledgers. Verify restore excludes already processed IDs. Confirm no automatic action in Trash and no guarantee of current Trash contents.

Before tagging a release, run the pure test suite in Windows CI and perform the above integration tests. No production mail or reports should appear in fixtures or archives.

## 0.4.0 workflow integration checklist

- Run the new automated tests on Windows PowerShell 5.1. Confirm the previous 281 beta tests and added interaction/workflow assertions pass.
- Select 1 with a disposable mailbox. Confirm folder selection → scan → deep verification → same-run plan automatically. Cancel the numeric quarantine prompt with Enter, 0, or invalid text; check no changes occurred. Run again, set a limit of 1, approve the move, check that only its journal is audited and offered for cleanup. Cancel cleanup and verify the item remains in quarantine and finalization is not launched.
- Simulate a missing ID, unjournalled extra, pending record, CopyOnly or failed/incomplete fresh ID report. Confirm the full cycle stops before chained cleanup and directs the user to diagnostics.
- Run 5 on a compatible historical quarantine. Set a finite limit; confirm the combined total of ordinary cleanup and exception moves never exceeds that limit. When ordinary cleanup consumes the entire budget, only empty-folder moves may be offered. Exercise unlimited limit 0, no eligible ordinary copies, cancellation and repeated attachment errors, and verify automatic final ID audit after the started chain.
- Confirm numeric choices 1/both, 2/copies only, 3/folders only and 0/Enter/invalid cancel in finalization; if there are no eligible copies but checked empty folders, verify 1/0. Cancel the historical Trash-return prompt; check those records remain in quarantine.
- With independent original plans, verify plan sets are grouped by exact journal binding. An ambiguous match must not be silently selected. Choose one group and confirm other journal IDs and overlapping pending Message-IDs cannot become new cleanup candidates.
- On 2 verify inventory/ID/exception auditing is read-only and completes without asking for a deep-pair limit; 4 → 5 remains available for full content audit. Check 4 → 6 through 4 → 9 and legacy CLI modes. Verify no permanent deletion and preserve all reports.


## 0.4.1 regression checklist

- Keep an old journal with a pending move and create a new verified plan with related and independent same-store groups (including reused group numbers across runs). Confirm only the related groups are excluded, unaffected groups can be moved, and the original plan and prior journals remain unchanged. Review protected-excluded.csv.
- Select 4 → 7 with that full plan rather than repeating discovery. Confirm it offers cleanup only after a successful fresh audit. Verify that a resume-plan.csv does not trigger chained cleanup.
- In scoped cleanup and exception finalization, verify protected Message-IDs, old/keeper ID collisions, and exact same-store group propagation. Confirm independent records still receive normal live content and identity checks.
- With all candidates protected, confirm there are no mailbox changes or authorization prompts. With missing/conflicting known journals, fail closed.
- The previous version passed 350 checks. Run Test-AuditCore.ps1 again on Windows PowerShell 5.1 and exercise the above on a backed-up or disposable mailbox before release.


## 0.4.2 regression checklist

- Run Test-AuditCore.ps1 under Windows PowerShell 5.1; the 350 earlier 0.4.0 checks passed, and the later changes need a new test run.
- Simulate delayed Outlook updates after a successful cleanup: conflicting counts, then complete identical canonical ID sets on three consecutive observations. Confirm no attachment reads or new moves while the observed count is wrong.
- Keep unexpected IDs present or return errors in all eight attempts. Confirm finalization is deferred, prior MovedToDeleted records are untouched, and the final read-only report clearly distinguishes incomplete observations from empty folders.
- Simulate equal item counts but different canonical IDs, child-folder changes, errors between otherwise equal samples, and changes between settling and the content audit or equivalent search. Confirm no finalization write is offered on uncertain evidence.
- Check empty-folder retirement only after stable emptiness following exception moves. Use 4 → 4 to verify an existing journal without repeating discovery or cleanup.
