# Installation & Troubleshooting Guide (Windows 11)

## Prerequisites
- **Windows 11** with **Python 3.11+** (tested on Python 3.13.7)
- **Git** (optional, for version control / GitHub sync)
- **TallyPrime** (optional until using live Phase 3 import; enable Client/Server XML port in TallyPrime)
- **Tesseract OCR** (optional, only if scanning image-only PDFs locally)

## Setup Steps

1. Clone or copy the repository to a **local, non-cloud-synced** folder (recommended: `C:\Users\<USER>\Documents\CA_OFFICE_AUTOMATION`).
2. Install required Python packages:
   ```powershell
   pip install -r requirements.txt
   ```
3. Initialize folders, `CLIENT_MASTER.xlsx`, and SQLite schema:
   ```powershell
   python main.py --init
   ```
4. Launch the desktop app by double-clicking **`Start_CA_Automation.bat`** (or `python main.py`).
5. Follow [SETUP_GUIDE.md](SETUP_GUIDE.md) to import your Google Cloud OAuth Desktop JSON and connect Gmail & Google Drive.

## TallyPrime Connectivity Setup (Phase 3)
1. Open **TallyPrime** on the laptop.
2. Press **F1 (Help) → Settings → Connectivity → Client/Server configuration**.
3. Set **TallyPrime acts as:** `Both` (or `Server`), note the **Port** (commonly `9000`).
4. Open the specific client's Tally company.
5. Inside this app → **TallyPrime** tab → enter Host (`127.0.0.1`), Port (`9000`), exact Company Name → **Save Mapping → Detect & Test Tally**.

## Troubleshooting
- **Google Drive 403 `accessNotConfigured`:** Enable **Google Drive API** inside your Google Cloud project and wait 1–2 minutes.
- **TallyPrime Not Reachable:** Confirm TallyPrime is open, Client/Server HTTP port matches, and Windows Firewall allows local `127.0.0.1` traffic.
- **Scanned PDF shows unreadable pages:** Install Tesseract OCR for Windows or export the statement from the bank as Excel/CSV.
