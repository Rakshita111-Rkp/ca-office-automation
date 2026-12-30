# Security Policy & Controls

## 1. Credential Protection
- **Google OAuth 2.0:** Uses official least-privilege **read-only** scopes (`gmail.readonly`, `drive.readonly`). Passwords are never requested.
- **Encrypted Storage:** OAuth client secrets and tokens are stored in **Windows Credential Manager** (`keyring`) with automatic fallback to **Windows DPAPI** (`CurrentUser` scope). Zero plaintext credentials on disk.
- **GST Portal / Bank / DSC:** The app never requests, intercepts, or stores GST portal passwords, OTPs, DSC PINs, or net-banking credentials.
- **Log Redaction:** `app/security.py:redact_sensitive_text()` strips tokens/secrets/passwords from messages.

## 2. Client Data Isolation & Accounting Safety
- All extracted records, GST validation issues, GSTR-2B imports, Tally vouchers, bank accounts, statements, and reconciliations are strictly scoped by `client_id`.
- **TallyPrime Safety:** Verifies exact open company before importing; rejects ambiguous/wrong companies; enforces 11-point validation + human approval before HTTP XML import; never auto-creates ledgers or alters amounts silently; prevents duplicate imports via deterministic `voucher_uid`.
- **Bank Masking:** Bank account numbers are stored and reported masked (`XXXX1234`).
- **Path & File Safety:** Strict extension whitelisting, Windows filename sanitization, non-overwrite versioning (`_v2`, `_v3`), and path-traversal guard (`ensure_safe_path_within()`).

## 3. GitHub Repository Hygiene
- Keep the repository **PRIVATE**.
- `.gitignore` excludes `01_CLIENT_MASTER/`–`11_UNIDENTIFIED_DOCUMENTS/`, `data/`, `*.db`, `*.dpapi`, `config/settings.json`, `*client_secret*.json`, `*token*.json`, `.env`, logs, and backups.
- Never embed GitHub Personal Access Tokens in source code or remote URLs; use Git Credential Manager or SSH keys.
- If a secret is ever accidentally committed, **revoke/rotate it immediately** and rewrite history (e.g., `git filter-repo`) — deleting in a later commit does not remove it from history.

## 4. Reporting Vulnerabilities / Incident Response
If unauthorized access or data exposure is suspected:
1. Revoke OAuth access from Google Account → Security → Third-party access.
2. Disconnect Gmail/Drive inside the app (**Settings & Help → Disconnect**).
3. Rotate any affected credentials and inspect `09_AUDIT_LOGS/audit_log.csv`.
