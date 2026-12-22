# Contributing

- Use classic Outlook on Windows and Windows PowerShell 5.1. Never test destructive workflows against unbacked-up production mail.
- Keep PowerShell files UTF-8 with BOM for Windows PowerShell 5.1 compatibility.
- Run `powershell.exe -NoProfile -File .\tests\Test-AuditCore.ps1`; GitHub Actions runs the same pure test suite.
- Add synthetic fixtures and regression cases for safety guards; never commit real CSV reports, mailbox addresses, EntryIDs, credentials or message contents.
- Keep operations read-only unless explicitly confirmed; preserve original journals and verify exact same-store identities. Never introduce permanent deletion.
- Before a release, complete the applicable Outlook test scenarios in TESTING.md, review the changelog and confirm there are no mailbox artifacts in the archive.
