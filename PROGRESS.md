# CA Office Automation — Development Progress

Working copy: `C:\Users\raksh\projects\CA_OFFICE_AUTOMATION`  
Blocks 1–5 & 7 verified via automated test suite (`test_suite.py` through `test_blocks1_7_smoke.py`).

| Block | Status | Notes |
|---|---|---|
| Block 1: Dashboard | Done & Tested | Per-client/month overview sorted attention-first + `expected_documents` checklist (Migration v3) |
| Block 2: CA-Friendly Screens | Done & Tested | `ca_corrections.py` Export/Import GUI buttons, safe Reassign-by-copy in Review tab, plain-language errors |
| Block 3: PDF Reports | Done & Tested | `app/pdf_reports.py` + `reportlab>=4.0.0` in `requirements.txt` + GST & Bank PDF buttons ("Draft - not filed") |
| Block 4: Scanned Documents | Done (code verified) | Local Tesseract TSV OCR + confidence scoring (<70% flagged for review) + `OCR_SETUP.md` (Tesseract not installed on this laptop) |
| Block 5: Accounting Flow | Done & Tested | Verified Sales/Purchase/Expense/Fixed Asset/Bank reach Tally queue; closed gap so `reject_voucher()` logs to `tally_import_history` + `06_TALLY_ERRORS` + added GUI Reject button |
| Block 6: Removed | Removed | Client documents arrive strictly via Gmail and Google Drive only (no document import workflow beyond Gmail/Drive) |
| Block 7: Move to Another Laptop | Done | Removed hardcoded email default in `app/config.py`, added `scripts/setup_new_laptop.ps1` + `MIGRATION_GUIDE.md` |
