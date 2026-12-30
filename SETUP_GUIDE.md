# CA Office Document Automation — Setup Guide (Non-Technical)

Welcome! This application collects client documents from **Gmail** (`hackerkp76@gmail.com`) and **Google Drive** and organises them automatically into clean client-wise, month-wise (`DEC26`, `JAN27`, ...), and category-wise folders on your laptop.

> **Important:** This app uses **read-only** Google permissions. It will **never** ask for your Google password, **never** delete emails or Drive files, and **never** edit TallyPrime or file GST returns.

---

## Step 1: Open the Desktop Application

Double-click **`Start_CA_Automation.bat`** inside this folder (`CA_OFFICE_AUTOMATION`).

---

## Step 2: Add Your 20 Real Clients

1. Go to the **Clients** tab (or open `01_CLIENT_MASTER\CLIENT_MASTER.xlsx`).
2. Replace or edit the 3 sample clients (`CL001`–`CL003`) and add your real clients.
3. For best accuracy, fill in:
   - **Client ID** (unique, e.g., `CL001` to `CL020`)
   - **Client Name**
   - **GSTIN** *(helps accurately separate Sales vs Purchase invoices!)*
   - **Email Address** *(sender email(s) your client uses; separate multiple emails with commas)*
   - **Google Drive Folder Link** *(paste the shared folder link from Google Drive)*
   - **Status** (`Active` or `Inactive`)
4. Save the Excel file, then click **Sync from Excel** in the app.

---

## Step 3: One-Time Google Cloud Setup (5–10 Minutes)

Because Google requires official authorization for apps that read your Gmail & Drive, you must create a free personal Google Cloud credential file **once**:

1. Open [Google Cloud Console](https://console.cloud.google.com/) and sign in with **`hackerkp76@gmail.com`**.
2. Click **Select a project** (top bar) → **New Project** → name it **`CA Office Automation`** → click **Create**.
3. Go to **APIs & Services → Library**:
   - Search **`Gmail API`** → click **Enable**.
   - Search **`Google Drive API`** → click **Enable**.
4. Go to **Google Auth Platform / OAuth consent screen**:
   - Choose **External** → click **Create**.
   - App name: `CA Office Automation`
   - Support email & Developer email: `hackerkp76@gmail.com`
   - Save through the steps.
   - Under **Audience / Test users**, click **Add Users** and add **`hackerkp76@gmail.com`** → Save.
5. Go to **APIs & Services → Credentials** → **+ Create Credentials → OAuth client ID**:
   - Application type: **Desktop app** *(important!)*
   - Name: `CA Laptop App`
   - Click **Create** → click **Download JSON**.
6. Now open your desktop app → go to **Settings & Help** tab → click **Import Google Credentials JSON...** → select the downloaded file.
   - The app encrypts and stores it securely in Windows Credential Manager / DPAPI.
   - You can delete the downloaded JSON from your `Downloads` folder afterwards if you want.

---

## Step 4: Authorize Gmail & Google Drive

1. Go to the **Dashboard** tab.
2. Click **Connect Gmail** → your browser opens → sign in as **`hackerkp76@gmail.com`** → click **Continue / Allow** (if you see "Google hasn't verified this app", click **Advanced → Go to CA Office Automation (unsafe)** — this is normal for your own personal app in Testing mode).
3. Click **Connect Google Drive** → authorize Drive read-only access the same way.
4. Click **Sync Now** to test your first real sync!

---

## Step 5: Automatic Sync (Two Easy Options)

- **While the app is open:** Click **Start Automatic Sync** on the Dashboard (choose 5, 15, 30, or 60 minutes).
- **Even when the app is closed:** Go to **Settings & Help → Enable Scheduled Sync** to register a Windows Task Scheduler background job.

---

## Where Your Files Are Saved

| Folder | Purpose |
|---|---|
| `01_CLIENT_MASTER\` | `CLIENT_MASTER.xlsx` (client list) |
| `02_CLIENT_DOCUMENTS\` | Organised client folders → `MMMYY` → `01_SALES` to `09_PROCESSED_RECORDS` |
| `08_REPORTS\` | `REVIEW_REPORT.xlsx` (items needing human review) |
| `09_AUDIT_LOGS\` | `audit_log.csv` and `app.log` (full download/move history) |
| `10_BACKUPS\` | Automatic timestamped ZIP backups of DB, settings, & client master |
| `11_UNIDENTIFIED_DOCUMENTS\` | Documents whose client could not be confidently matched |

---

## Optional: Scanned Images / Scanned PDF OCR

Text-based PDFs, Excel files, Word documents, and CSVs are read directly. For photographed/scanned images, if you ever want automatic text reading locally, you can install **Tesseract OCR for Windows** — the app will detect it automatically without uploading files anywhere. Until then, scanned images are safely preserved and flagged in `REVIEW_REPORT.xlsx`.


---

## PHASE 2: Accounting Data Extraction, GSTR-2B Reconciliation & GST Return Drafts

Your app now includes **Level 1 & Level 2 GST Automation** — while keeping **Level 3 (login, OTP, DSC/EVC, payment, and filing)** 100% under your personal control.

### How to Use Phase 2 Every Month
1. Use the **top filter bar** in the app to select:
   - **Active Client** (strictly isolates every report — clients are never mixed)
   - **FY** (e.g., `FY2026-27`)
   - **Return Period** (e.g., `DEC26`)
2. Click **`Run Monthly GST Workflow (Draft Only)`** — or run individual steps inside the **Accounting Data** and **GST Returns & 2B** tabs:
   - **Extract Data:** Reads Sales, Purchase, Expenses, Fixed Assets, and Bank Statements (`.xlsx`/`.csv`) and saves Excel sheets in `03_PROCESSED_DATA\<CLIENT>\<MONTH>\` (e.g. `CL001_DEC26_SALES.xlsx`).
   - **Validate Data:** Checks GSTIN format & checksum, missing invoice nos/dates/POS, duplicate invoices, arithmetic mismatches, wrong IGST/CGST+SGST head, and Sec 17(5) blocked ITC → creates **`GST_REVIEW_REPORT.xlsx`**.
   - **Import GSTR-2B & Reconcile:** Browse your official GSTR-2B `.json` or `.xlsx` downloaded from `gst.gov.in` → creates **`<CLIENT>_<MONTH>_GSTR2B_RECONCILIATION.xlsx`**.
   - **Draft GSTR-1:** Creates Excel draft + official-schema-aligned **`<CLIENT>_<MONTH>_GSTR1_UPLOAD.json`** inside `04_GST_RETURNS\<CLIENT>\<MONTH>\`.
   - **Draft GSTR-3B:** Creates conservative Excel draft (uncertain / unmatched / Sec 17(5) ITC is **never auto-claimed**).
   - **Draft GSTR-9 (FY):** Aggregates all 12 months for the selected Financial Year and notes applicability for CA confirmation.
3. **Human Approval & Portal Upload (`https://www.gst.gov.in/`):**
   - Always validate the generated GSTR-1 JSON inside the **official GST Returns Offline Tool** from `gst.gov.in` before uploading.
   - Click **`Open gst.gov.in`**, log in manually (this app never asks for or stores GST passwords/OTPs), upload the JSON via **Prepare Offline**, verify values, and sign via DSC/EVC yourself.
   - Back in the app, click **`Approve Selected Draft`**, **`Confirm Uploaded (Ref#)`**, and **`Confirm Filed (ARN#)`** to record official confirmation.
