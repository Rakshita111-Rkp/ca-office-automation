# CA Office Document Automation System

A complete local-first Windows 11 desktop application for Chartered Accountant offices (~20+ clients) covering:

- **Phase 1 — Document Collection & Organisation:** Official read-only **Gmail API** (attachments + plain-text emails from registered clients) & **Google Drive API**, automatic client / accounting-month (`MMMYY`) / category sorting (`01_SALES` … `09_PROCESSED_RECORDS`, `11_UNIDENTIFIED_DOCUMENTS`), duplicate protection (source ID + SHA-256), non-overwriting file storage, Excel review reports, audit logging, and backups.
- **Phase 2 — Accounting Extraction & GST Draft Preparation:** Local extraction of Sales, Purchase, Expenses, Fixed Assets, and Bank Statements; mod-36 GSTIN checksum & arithmetic validation (`GST_REVIEW_REPORT.xlsx`); official-format **GSTR-2B reconciliation**; draft **GSTR-1** (Excel + GSTN-schema-aligned JSON), conservative **GSTR-3B** (never auto-claims uncertain/Sec 17(5) ITC), **GSTR-9** FY summary; Level-2 assisted GST portal checklist (`https://www.gst.gov.in/`).
- **Phase 3 — TallyPrime Integration:** Configurable HTTP/XML connector (never hardcoded), installation/process detection, strict client-to-company verification, explicit ledger mapping (never invents ledgers), 11-point pre-import validation, XML preview, human approval gate, duplicate voucher guard, actual Tally response parsing, retry flow, import history, and Excel error reports (`CLIENT → MMMYY → 09_PROCESSED_RECORDS\` & `06_TALLY_ERRORS\`).
- **Phase 4 — Bank Statement Automation:** Multi-account masked registry (`XXXX1234`), Excel/CSV/digital PDF/scanned PDF statement import, flexible bank column matcher (separate Debit/Credit OR single Amount + Dr/Cr), opening + credits − debits = closing balance verification, conservative transaction classification, reconciliation against books & imported Tally vouchers, manual matching, bank-to-Tally voucher queueing (`Payment`/`Receipt`/`Contra`), and Excel bank reconciliation reports.

## Quick Start

See [INSTALLATION.md](INSTALLATION.md), [SETUP_GUIDE.md](SETUP_GUIDE.md), [PHASE2_GUIDE.md](PHASE2_GUIDE.md), [SECURITY.md](SECURITY.md), and [BACKUP_AND_RESTORE.md](BACKUP_AND_RESTORE.md).

```powershell
pip install -r requirements.txt
python main.py --init
python main.py
```

Or double-click `Start_CA_Automation.bat`.

## Testing

```powershell
python test_suite.py       # Phase 1 tests (10/10)
python test_phase2.py      # Phase 2 tests (10/10)
python test_phase3_4.py    # Phase 3 + Phase 4 tests w/ mock HTTP TallyPrime XML server (8/8)
```

## Safety & Human Control Guarantees

- Never asks for or stores Google, Gmail, GST Portal, DSC, OTP, or bank passwords in plaintext.
- Never posts unapproved TallyPrime vouchers or creates/modifies Tally ledgers automatically.
- Never uploads or files GST returns or makes tax payments automatically.
- Strictly separates all client data by `client_id`.
- Excludes all real client data, DBs, credentials, tokens, logs, and backups from Git via `.gitignore`.
