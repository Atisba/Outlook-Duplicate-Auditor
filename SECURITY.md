# Security and privacy

This project handles private mailbox metadata and may temporarily export attachments to the current user's local temp directory to hash them. Treat all generated files as sensitive and keep real messages/reports out of issues, pull requests, test fixtures and logs.

Do not run the tool with an elevated account or bypass organizational PowerShell/Outlook policies. Review the source and verify the report before using the explicit quarantine mode.

For suspected vulnerabilities, use a private report to the repository maintainer when the repository is published. Provide a minimally reproducible synthetic case, never mailbox exports, secrets, or personal emails.

Finalization keeps separate write-ahead logs alongside source journals. Do not edit, remove or move these ledgers independently of their original reports. An interrupted or ambiguous operation is not permission to retry; inspect the exact identities and preserve the evidence. Do not reorganize a mailbox while the script runs. Outlook/server retention policies may remove items in Deleted Items independently of the tool; maintain an appropriate backup. Fingerprints compare selected content and metadata, not every MAPI property.
