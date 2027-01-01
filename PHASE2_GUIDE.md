# Phase 2 Guide — Accounting Extraction & GST Return Preparation

This document explains how **Phase 2** works inside the **CA Office Document Automation System** for a supervised **2–3 client CA pilot**.

> **Important:** Phase 2 prepares **DRAFT returns and review reports only**. It **never** logs into `gst.gov.in`, never stores GST passwords or OTPs, never auto-claims uncertain/blocked ITC, and never submits or files a return without explicit CA approval.

---

## 1. What Phase 2 Does

For **one selected Active Client + Financial Year + Return Period** (strictly isolated — clients are never mixed):

1. **Extracts Accounting Data (`app/document_extractor.py`)**
   - Reads classified documents from `02_CLIENT_DOCUMENTS\<CLIENT>\<MMMYY>\`.
   - Extracts Sales, Purchase, Expenses, Fixed Assets, and tabular Bank Statement rows into SQLite and Excel files inside `03_PROCESSED_DATA\<CLIENT>\<MMMYY>\` (e.g., `CL001_DEC26_SALES.xlsx`, `_PURCHASE.xlsx`).
   - Leaves missing values **blank / `None`** — never invents amounts, dates, HSN/SAC, or invoice numbers.

2. **Validates GST & Accounting Data (`app/gst_validator.py`)**
   - Checks client and counterparty GSTIN format & mod-36 checksum.
   - Checks missing invoice numbers, dates, Place of Supply, supplier GSTIN, and amounts.
   - Checks duplicate invoice numbers, arithmetic/tax total mismatches (`> ₹1.00`), wrong IGST vs CGST/SGST tax head, odd tax rates, unreadable documents, and potential **Sec 17(5) blocked ITC** (restaurant, vehicle, personal, etc.).
   - Writes **`08_REPORTS\GST_REVIEW_REPORT.xlsx`** and client-level `<CLIENT>_<MONTH>_REVIEW_REPORT.xlsx`.

3. **Reconciles GSTR-2B (`app/gstr2b_reconciler.py`)**
   - Imports official **GSTR-2B `.json` or `.xlsx`** downloaded from `gst.gov.in`.
   - Classifies every row into: *Matched*, *Books Only (Not in GSTR-2B)*, *GSTR-2B Only (Not in Books)*, *GSTIN Mismatch*, *Invoice Number Mismatch*, *Taxable Value Difference*, *Tax Amount Difference*, or *ITC Eligibility Issue*.
   - Exports `<CLIENT>_<MONTH>_GSTR2B_RECONCILIATION.xlsx`.

4. **Prepares Draft Returns (`app/gst_returns.py`)**
   - **GSTR-1 Draft Excel** (`SUMMARY`, `B2B`, `B2CL`, `B2CS`, `CDNR`, `EXP`, `HSN_SAC`, `DOC_ISSUE`).
   - **GSTR-1 JSON (`*_GSTR1_UPLOAD.json`):**
     - B2CL threshold: **`₹1,00,000`** (Notification No. 12/2024 – Central Tax, effective `082024`).
     - Table 12 bifurcated into **`hsn.hsn_b2b`** and **`hsn.hsn_b2c`** (mandatory from `052025` in installed Offline Tool V3.2.4), including **`val`**, **`rt`**, **`uqc`**, **`qty`**.
     - Includes `b2b`, `b2cl`, `b2cs` (`INTRA` without `iamt`, `INTER` without `camt`/`samt`), `cdnr`, `exp`, and Table 13 `doc_issue` with natural numeric sorting and real cancelled counts.
     - Reconciles HSN totals vs invoice totals; flags missing HSN/SAC, UQC, qty, CDNUR, and missing export shipping bills.
   - **GSTR-3B Draft Excel:** Conservative — **only GSTR-2B-matched, non-blocked ITC** is included in Eligible ITC; uncertain/unmatched/Sec 17(5) ITC is held back for CA review.
   - **GSTR-9 Annual Draft Excel:** Aggregates 12 months for the selected FY with applicability note.

5. **Portal Checklist & Approval Gates (`app/gst_portal_assistant.py`)**
   - Generates `<CLIENT>_<MONTH>_PORTAL_CHECKLIST.txt`.
   - Tracks explicit human **Approval** (`Approved by CA`), **Upload Reference**, and **Filing ARN**.

---

## 2. How to Run the Monthly Phase 2 Workflow

1. Open the desktop app (**`Start_CA_Automation.bat`**).
2. In the **top bar**, select **Active Client**, **FY**, and **Return Period** (e.g., `DEC26`).
3. Click **`Run Monthly GST Workflow (Draft Only)`**.
4. Open **`GST Returns & 2B`** tab to:
   - Load official GSTR-2B (`.json` or `.xlsx`) via **`Import GSTR-2B & Reconcile...`**.
   - Click **`Open GST_REVIEW_REPORT.xlsx`** to inspect every error, missing value, or Sec 17(5) warning.
   - Review `GSTR1_DRAFT.xlsx` and `GSTR3B_DRAFT.xlsx` inside `04_GST_RETURNS\<CLIENT>\<MONTH>\`.
5. Validate `*_GSTR1_UPLOAD.json` inside the **official GST Returns Offline Tool V3.2.4** (`C:\GST Offline Tool\offline.bat`) **before** any manual upload to `https://www.gst.gov.in/`.
6. After your manual login, review, upload, and DSC/EVC filing, click **`Approve Selected Draft`**, **`Confirm Uploaded (Ref#)`**, and **`Confirm Filed (ARN#)`** in the app.

---

## 3. Record Statuses & Traceability

- **Processed records:** Saved under `03_PROCESSED_DATA\<CLIENT>\<MONTH>\` referencing original `document_name` and `invoice_number`.
- **Needs CA review / Invalid / Unmatched:** Flagged in `GST_REVIEW_REPORT.xlsx` and `GSTR2B_RECONCILIATION.xlsx`; original documents stay untouched in `02_CLIENT_DOCUMENTS\`.
- **Draft returns:** Always marked `DRAFT ONLY` and `Pending Approval` / `Not Uploaded` / `Not Filed` until confirmed manually.

---

## 4. Current Known Limitations (V3.2.4 Pilot)

- **`CDNR` original invoice references** (`inum`/`idt`), **goods `UQC`/`qty`**, and **export shipping bill details** (`sbpcode`/`sbnum`/`sbdt`) are not yet stored in SQLite `extracted_records` (to avoid schema changes) and must be completed manually in the Offline Tool when applicable.
- **Unregistered CDN (`CDNUR`)**, **SEZ**, **Deemed Exports**, **Table 11 advances**, and **Table 14/15 ECO** are flagged rather than auto-mapped.
- **`GSTR-2B` reconciliation** parses `docdata.b2b` only (not yet `cdnr`/`isd`).
- **Scanned image PDFs** require manual review (Tesseract OCR not installed).
- **Official Offline Tool GUI acceptance** must be confirmed manually on each new format before live portal upload.
