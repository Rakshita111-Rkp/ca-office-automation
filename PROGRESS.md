# CA Office Automation — Development Progress

Working copy: `C:\Users\raksh\projects\CA_OFFICE_AUTOMATION` (dev only; NOT synced to live `Documents\CA_OFFICE_AUTOMATION`).  
All new blocks below are marked **UNTESTED** (no tests run per instructions).

| Block | Status | Notes |
|---|---|---|
| Block 1: Dashboard | Done (UNTESTED) | Per-client/month overview sorted attention-first + `expected_documents` checklist (Migration v3) |
| Block 2: CA-Friendly Screens | Done (UNTESTED) | `ca_corrections.py` Export/Import GUI buttons, safe Reassign-by-copy in Review tab, plain-language errors |
| Block 3: PDF Reports | Done (UNTESTED) | `app/pdf_reports.py` + `reportlab>=4.0.0` in `requirements.txt` + GST & Bank PDF buttons ("Draft - not filed") |
| Block 4: Scanned Documents | Done (UNTESTED) | Local Tesseract TSV OCR + confidence scoring (<70% flagged for review) + `OCR_SETUP.md` (Tesseract not installed on this laptop) |
| Block 5: Accounting Flow | Done (UNTESTED) | Verified Sales/Purchase/Expense/Fixed Asset/Bank reach Tally queue; closed gap so `reject_voucher()` logs to `tally_import_history` + `06_TALLY_ERRORS` + added GUI Reject button |
| Block 6: WhatsApp (Manual) | In progress | Per-client manual file import (source = `WhatsApp manual`) |
| Block 7: Move to Another Laptop | Pending | Setup script, migration guide, remove hardcoded paths |
