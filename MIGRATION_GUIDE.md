# Migration Guide — Moving CA Office Automation to Another Windows 11 Laptop

## Important Security Note About Tokens
Gmail and Google Drive OAuth tokens are encrypted using **Windows Credential Manager / Windows DPAPI**, which is tied to your **old laptop and Windows user account**.

> **Windows-encrypted tokens will NOT carry over to a new laptop.**  
> You must re-import your Google Cloud OAuth Desktop JSON and click **Connect Gmail** / **Connect Google Drive** once on the new laptop.

---

## 1. Before Leaving the Old Laptop
1. Open the app and create a fresh backup (**Settings & Help → Backup Now**).
2. Copy these safely via encrypted USB / external drive (never email or public cloud):
   - Latest backup ZIP from `Documents\CA_OFFICE_AUTOMATION\10_BACKUPS\`
   - Client document & report folders (`01_CLIENT_MASTER` through `09_AUDIT_LOGS`)
   - Your Google Cloud OAuth Desktop client JSON file (kept privately)
   - Your code folder (`CA_OFFICE_AUTOMATION`) or pull it from your private GitHub repository
3. Do **not** copy `.venv` / `.test_venv` or Credential Manager token files.

## 2. Install on the New Laptop
1. Install **Python 3.11+** from `https://www.python.org/downloads/` (tick **Add python.exe to PATH**).
2. Open PowerShell inside the `CA_OFFICE_AUTOMATION` folder and run (does not change your system execution policy):
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\setup_new_laptop.ps1
   ```
   Or manually:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe main.py --init
   ```
3. *(Optional)* Install **Tesseract OCR** (and Poppler if needed) following [OCR_SETUP.md](OCR_SETUP.md).
4. Enable **Device Encryption / BitLocker** in Windows Settings → Privacy & security.

## 3. Restore Your Data & Backups
1. Close the app if running.
2. Restore the database (`data\ca_automation.db`), `config\settings.json`, and `01_CLIENT_MASTER\CLIENT_MASTER.xlsx` from your backup ZIP (see `BACKUP_AND_RESTORE.md` for full restore commands).
3. Copy `02_CLIENT_DOCUMENTS` through `09_AUDIT_LOGS` into `Documents\CA_OFFICE_AUTOMATION\`.
4. Note: `app/config.py` automatically detects `%USERPROFILE%\Documents\CA_OFFICE_AUTOMATION` — no computer-specific paths need editing.

## 4. Reconnect Gmail and Google Drive
1. Launch the app (`Start_CA_Automation.bat` or `.\.venv\Scripts\python.exe main.py`).
2. Go to **Settings & Help → Import Google Credentials JSON...** and select your OAuth Desktop JSON.
3. Update **Expected Gmail Account** if needed and click **Save**.
4. Return to **Dashboard** and click **Connect Gmail**, then **Connect Google Drive**, and authorize read-only access in the browser.
5. Re-enable **Windows Scheduled Sync** in **Settings & Help** if you use it.

## 5. Verify TallyPrime Company Mapping
1. Open **TallyPrime** on the new laptop (or note its LAN IP/host and XML port, typically `9000`).
2. For each client in the **TallyPrime** tab:
   - Check **Host**, **Port**, and exact **Client Company** name.
   - Click **Save Mapping** → **Detect & Test Tally**.
   - Confirm **Map Ledgers** entries still match the exact ledger names in the live company.
3. Never post vouchers to a live company until tested on a backup copy of the Tally company first.
