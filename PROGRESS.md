# CA Office Automation — Development Progress

Working copy: `C:\Users\raksh\projects\CA_OFFICE_AUTOMATION` (dev only; NOT synced to live `Documents\CA_OFFICE_AUTOMATION`).  
All new blocks below are marked **UNTESTED** (no tests run per instructions).

| Block | Status | Notes |
|---|---|---|
| Block 1: Dashboard | Done (UNTESTED) | Per-client/month overview sorted attention-first + `expected_documents` checklist (Migration v3) |
| Block 2: CA-Friendly Screens | Done (UNTESTED) | `ca_corrections.py` Export/Import GUI buttons, safe Reassign-by-copy in Review tab, plain-language errors |
| Block 3: PDF Reports | Done (UNTESTED) | `app/pdf_reports.py` + `reportlab>=4.0.0` in `requirements.txt` + GST & Bank PDF buttons ("Draft - not filed") |
| Block 4: Scanned Documents | In progress | Local Tesseract OCR + low-confidence review flagging |
| Block 5: Accounting Flow | Pending | Audit & close gaps reaching Tally approval queue + error reports |
| Block 6: WhatsApp (Manual) | Pending | Per-client manual file import (source = `WhatsApp manual`) |
| Block 7: Move to Another Laptop | Pending | Setup script, migration guide, remove hardcoded paths |
