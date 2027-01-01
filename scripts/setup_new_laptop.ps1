# CA Office Automation — New Laptop Setup Script (Windows 11)
# Run without changing Windows execution policy:
#   powershell -ExecutionPolicy Bypass -File .\scripts\setup_new_laptop.ps1

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
Set-Location $ProjectRoot

Write-Host "=== CA Office Automation: New Laptop Setup ===" -ForegroundColor Cyan
Write-Host "Project folder: $ProjectRoot"

# 1. Verify Python
$py = Get-Command python -ErrorAction SilentlyContinue
if (-not $py) {
    Write-Host "ERROR: Python was not found in PATH." -ForegroundColor Red
    Write-Host "Install Python 3.11+ from https://www.python.org/downloads/ (tick 'Add python.exe to PATH') and rerun this script."
    exit 1
}
$ver = & python --version 2>&1
Write-Host "Found: $ver" -ForegroundColor Green

# 2. Create virtual environment if missing (invoked directly, no Activate.ps1 needed)
$venvPy = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
if (-not (Test-Path $venvPy)) {
    Write-Host "Creating virtual environment in .venv ..."
    & python -m venv .venv
}

# 3. Install dependencies
Write-Host "Installing Python dependencies from requirements.txt ..."
& $venvPy -m pip install --upgrade pip
& $venvPy -m pip install -r (Join-Path $ProjectRoot "requirements.txt")

# 4. Initialize folders and local database
Write-Host "Initializing CA_OFFICE_AUTOMATION folders and database ..."
& $venvPy (Join-Path $ProjectRoot "main.py") --init

Write-Host ""
Write-Host "=== Setup Complete ===" -ForegroundColor Green
Write-Host "Next manual steps (see MIGRATION_GUIDE.md):"
Write-Host "  1. Restore your backup ZIP from 10_BACKUPS and copy your client folders."
Write-Host "  2. Re-import your Google Cloud OAuth Desktop JSON in 'Settings & Help'."
Write-Host "  3. Reconnect Gmail and Google Drive (Windows-encrypted tokens do NOT transfer to a new laptop)."
Write-Host "  4. In the TallyPrime tab, re-verify host, port, company name, and ledger mappings for each client."
Write-Host "  5. Optional: Install local Tesseract OCR for scanned documents (see OCR_SETUP.md)."
Write-Host "  6. Enable Windows Device Encryption / BitLocker on the new laptop."
