# Supervised CA Pilot Checklist (2–3 Clients)

## A. One-Time Setup Before Starting
- [ ] Enable Windows **Device Encryption** (*Settings → Privacy & security → Device encryption*) and store the 48-digit recovery key off the laptop.
- [ ] Replace dummy rows in `01_CLIENT_MASTER\CLIENT_MASTER.xlsx` with **2–3 real pilot clients** (exact sender email(s), checksum-valid GSTIN, optional Drive folder link) → click **Sync from Excel**.
- [ ] Confirm Gmail & Drive OAuth are connected (**note:** Testing-mode tokens expire every **7 days** — reconnect weekly).
- [ ] Create a baseline backup: `python scripts\backup_restore.py backup`.

## B. Monthly Workflow (Repeat Separately for Each Client)
1. **Collect Documents:** Click **Sync Now** → check `08_REPORTS\REVIEW_REPORT.xlsx` for missing clients, unreadable scans, or duplicates.
2. **Verify Isolation:** Select **Active Client**, **FY**, and **Return Period** in the top bar (never mix client files).
3. **Extract & Validate:** Run **Monthly GST Workflow (Draft Only)** → open `08_REPORTS\GST_REVIEW_REPORT.xlsx`.
4. **CA Corrections (if needed):**
   - Export `<CLIENT>_<MONTH>_CA_CORRECTIONS.xlsx` via `CACorrectionWorkflow`.
   - Fill verified values (never guess; leave blank if unconfirmed; original documents in `02_CLIENT_DOCUMENTS\` are never modified).
   - Import back — review any rejected rows and verify `ca_correction_audit` trail.
   - Re-run validation and draft generation.
5. **GSTR-2B Reconciliation:** Download official GSTR-2B (`.json` or `.xlsx`) from `gst.gov.in` → **Import GSTR-2B & Reconcile...** → review:
   - *Books Only*, *GSTR-2B Only*, *Mismatches*, and *Manual Review (Note / ISD)* (Credit/Debit notes net in GSTR-3B **only** when matched & eligible; ISD is flagged for manual handling).
6. **Review Drafts:** Inspect `GSTR1_DRAFT.xlsx`, `GSTR3B_DRAFT.xlsx`, and `GSTR1_UPLOAD.json` inside `04_GST_RETURNS\<CLIENT>\<MONTH>\`.
7. **Official Offline Tool Check:** Validate `*_GSTR1_UPLOAD.json` inside **GST Returns Offline Tool V3.2.4** (`C:\GST Offline Tool\offline.bat`) before any upload.

## C. Human Approval Gates (Mandatory — Never Bypass)
- [ ] CA confirms all flagged errors, Sec 17(5) ITC eligibility, Credit/Debit note refs (`orig_inv_no`/`orig_inv_date`), goods `UQC`/`qty`, and export shipping bill details.
- [ ] CA manually logs into `https://www.gst.gov.in/` (app never stores GST passwords or OTPs).
- [ ] CA manually uploads, checks summary, pays tax (if any), and signs via **DSC/EVC**.
- [ ] Record **Approve Selected Draft**, **Confirm Uploaded (Ref#)**, and **Confirm Filed (ARN#)** inside the app.

## D. Backup & Restore
- **Backup:** `python scripts\backup_restore.py backup` (saves ZIP in `10_BACKUPS\`, zero OAuth secrets inside).
- **Verify:** `python scripts\backup_restore.py verify --backup-file "10_BACKUPS\<file>.zip"`
- **Restore (test copy first!):** `python scripts\backup_restore.py restore-db --backup-file "10_BACKUPS\pre_migration_v2_<stamp>.db" --target-db "C:\Temp\restore_test.db"`
- Never overwrite your only existing backup.
