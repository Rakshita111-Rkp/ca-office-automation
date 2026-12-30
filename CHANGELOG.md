# Changelog

## v3.0.0 — Phase 3 (TallyPrime Integration) + Phase 4 (Bank Statement Automation)
- Added versioned, reversible SQLite migrations (`app/db_migrations.py`) with automatic verified pre-migration backups & rollback.
- Added configurable TallyPrime HTTP/XML client (`app/tally_client.py`) with installation/process detection, open company listing, ledger lookup, strict company verification, balanced voucher XML generation, and real XML response parsing.
- Added TallyPrime workflow manager (`app/tally_manager.py`) with client-to-company mapping, ledger mappings (zero invented names), 11-point pre-import validation, human approval gate, duplicate prevention, retry flow, import history, and Excel error reports (`CLIENT → MMMYY → 09_PROCESSED_RECORDS\` & `06_TALLY_ERRORS\`).
- Added Bank Statement Processor (`app/bank_processor.py`) with multi-account masked registry, Excel/CSV/digital PDF/scanned PDF support, flexible column detection (separate Debit/Credit or Amount + Dr/Cr), opening/closing & running balance validation, duplicate detection, and conservative classification.
- Added Bank Reconciler (`app/bank_reconciler.py`) reconciling against extracted books & Tally vouchers, manual matching, Bank→Tally voucher queueing (`Payment`/`Receipt`/`Contra`), and Excel reports in client + central `07_BANK_STATEMENTS\` folders.
- Added `TallyPrime` and `Bank Automation` tabs to Desktop GUI (10 tabs total).
- Hardened security helpers (bank account masking, log secret redaction, path traversal protection).
- Added GitHub documentation package (`.gitignore`, `.env.example`, `README.md`, `SECURITY.md`, `INSTALLATION.md`, `BACKUP_AND_RESTORE.md`, `scripts/backup_restore.py`).
- Added `test_phase3_4.py` including a local mock HTTP TallyPrime XML server test harness.

## v2.0.0 — Phase 2 (Accounting Data Extraction & GST Return Preparation)
- Added `gst_utils.py`, `document_extractor.py`, `gst_validator.py`, `gstr2b_reconciler.py`, `gst_returns.py`, `gst_portal_assistant.py`, `phase2_engine.py`.
- Upgraded Gmail collector to also read plain-text emails from registered clients (splitting clearly numbered entries into category folders).
- Upgraded desktop GUI to 8 tabs with Active Client / FY / Return Period filter bar.

## v1.0.0 — Phase 1 (Document Collection & Organisation)
- Official read-only Gmail & Google Drive OAuth 2.0 collectors with Windows Credential Manager + DPAPI encrypted storage.
- Local folder structure (`01_CLIENT_MASTER`–`11_UNIDENTIFIED_DOCUMENTS`), `CLIENT_MASTER.xlsx`, client→`MMMYY`→9 category organisation.
- Deterministic local classification, SHA-256 & invoice duplicate detection, non-overwrite versioning, `REVIEW_REPORT.xlsx`, audit logs, backups, Windows Task Scheduler helper, and 6-tab Tkinter desktop dashboard.
