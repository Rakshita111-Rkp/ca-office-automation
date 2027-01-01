# CA Office Automation — Safe Dev -> Live Sync Script (Windows 11)
#
# USAGE (does NOT change Windows execution policy):
#   Dry-run preview (recommended first):
#     powershell -ExecutionPolicy Bypass -File "C:\Users\raksh\projects\CA_OFFICE_AUTOMATION\scripts\sync_to_live.ps1" -DryRun
#
#   Real sync (run ONLY after dry-run looks right and app is closed):
#     powershell -ExecutionPolicy Bypass -File "C:\Users\raksh\projects\CA_OFFICE_AUTOMATION\scripts\sync_to_live.ps1"
#
# ROLLBACK STEPS (if anything goes wrong after a real sync):
#   1. Close CA Office Automation if running.
#   2. Find the latest backup folder under:
#        %USERPROFILE%\Documents\CA_OFFICE_AUTOMATION\10_BACKUPS\pre_sync_YYYYMMDD_HHMMSS\
#   3. Copy back the backed-up code and DB:
#        robocopy "<BACKUP>\app" "<LIVE>\app" /MIR
#        robocopy "<BACKUP>\scripts" "<LIVE>\scripts" /MIR
#        Copy-Item "<BACKUP>\root_files\*" "<LIVE>\" -Force
#        Copy-Item "<BACKUP>\data\ca_automation.db*" "<LIVE>\data\" -Force
#   4. Restart Start_CA_Automation.bat.

param(
    [switch]$DryRun,
    [string]$DevRoot = (Split-Path -Parent $PSScriptRoot),
    [string]$LiveRoot = (Join-Path $env:USERPROFILE "Documents\CA_OFFICE_AUTOMATION")
)

$ErrorActionPreference = "Stop"

Write-Host "=== CA Office Automation: Sync Dev -> Live ===" -ForegroundColor Cyan
Write-Host "Dev  Root : $DevRoot"
Write-Host "Live Root : $LiveRoot"
Write-Host "Mode      : $(if ($DryRun) { 'DRY RUN (no files will be modified)' } else { 'LIVE SYNC' })"
Write-Host ""

if (-not (Test-Path $DevRoot)) { throw "Dev folder not found: $DevRoot" }
if (-not (Test-Path $LiveRoot)) { throw "Live folder not found: $LiveRoot" }
if ((Resolve-Path $DevRoot).Path -eq (Resolve-Path $LiveRoot).Path) {
    throw "DevRoot and LiveRoot are the same folder. Aborting."
}

# 1. Require the live app to be closed before backing up or copying
$running = Get-CimInstance Win32_Process -Filter "Name LIKE 'python%'" | Where-Object {
    $_.CommandLine -and $_.CommandLine -match "main\.py" -and $_.CommandLine -match "CA_OFFICE_AUTOMATION"
}
if ($running) {
    Write-Host "ERROR: CA Office Automation appears to be running:" -ForegroundColor Red
    $running | ForEach-Object { Write-Host "  PID $($_.ProcessId): $($_.CommandLine)" }
    throw "Please close CA Office Automation completely and run this script again."
}
Write-Host "[OK] No running CA Office Automation process detected." -ForegroundColor Green

# 2. Identify the exact Python environment the live app uses
$liveVenvPy = Join-Path $LiveRoot ".venv\Scripts\python.exe"
$livePy = $null
if (Test-Path $liveVenvPy) {
    $livePy = $liveVenvPy
} else {
    $cmdPy = Get-Command python -ErrorAction SilentlyContinue
    if ($cmdPy) {
        $livePy = $cmdPy.Source
    }
}
if (-not $livePy) {
    throw "Could not determine which Python executable the live app uses (.venv missing and python not found in PATH)."
}
Write-Host "[OK] Live app Python environment: $livePy" -ForegroundColor Green

# Explicitly list what gets copied (NEVER touches data, config, client folders 01-11, .venv, .test_venv, .git, backups_local)
$RootFilesToCopy = @(
    "main.py",
    "requirements.txt",
    "Start_CA_Automation.bat",
    "README.md",
    "INSTALLATION.md",
    "BACKUP_AND_RESTORE.md",
    "CHANGELOG.md",
    "SECURITY.md",
    "SETUP_GUIDE.md",
    "PHASE2_GUIDE.md",
    "PILOT_CHECKLIST.md",
    "OCR_SETUP.md",
    "MIGRATION_GUIDE.md",
    "PROGRESS.md",
    ".env.example",
    ".gitignore",
    "test_suite.py",
    "test_phase2.py",
    "test_gstr1_json.py",
    "test_phase2_e2e.py",
    "test_pilot_readiness.py",
    "test_phase3_4.py",
    "test_blocks1_7_smoke.py"
)

# 3. Back up live database and code first
$stamp = Get-Date -Format "yyyyMMdd_HHmmss"
$BackupDir = Join-Path $LiveRoot "10_BACKUPS\pre_sync_$stamp"
$liveDb = Join-Path $LiveRoot "data\ca_automation.db"

if ($DryRun) {
    Write-Host "[DRY RUN] Would create backup at: $BackupDir" -ForegroundColor Yellow
    if (Test-Path $liveDb) { Write-Host "[DRY RUN] Would back up SQLite DB: $liveDb (and any -wal/-shm)" }
    Write-Host "[DRY RUN] Would back up existing live app\, scripts\, and root code/doc files."
} else {
    New-Item -ItemType Directory -Force -Path $BackupDir | Out-Null
    New-Item -ItemType Directory -Force -Path (Join-Path $BackupDir "data") | Out-Null
    New-Item -ItemType Directory -Force -Path (Join-Path $BackupDir "root_files") | Out-Null

    if (Test-Path $liveDb) {
        Copy-Item $liveDb (Join-Path $BackupDir "data\ca_automation.db") -Force
        foreach ($ext in @("-wal", "-shm")) {
            if (Test-Path "$liveDb$ext") {
                Copy-Item "$liveDb$ext" (Join-Path $BackupDir "data\ca_automation.db$ext") -Force
            }
        }
        $bkpCheck = Get-Item (Join-Path $BackupDir "data\ca_automation.db")
        if ($bkpCheck.Length -le 0) { throw "Database backup is empty — aborting sync." }
    }

    if (Test-Path (Join-Path $LiveRoot "app")) {
        & robocopy (Join-Path $LiveRoot "app") (Join-Path $BackupDir "app") /E /XD "__pycache__" /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "Backup robocopy failed for app\ (exit $LASTEXITCODE)" }
    }
    if (Test-Path (Join-Path $LiveRoot "scripts")) {
        & robocopy (Join-Path $LiveRoot "scripts") (Join-Path $BackupDir "scripts") /E /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "Backup robocopy failed for scripts\ (exit $LASTEXITCODE)" }
    }
    foreach ($f in $RootFilesToCopy) {
        $lf = Join-Path $LiveRoot $f
        if (Test-Path $lf) {
            Copy-Item $lf (Join-Path $BackupDir "root_files\$f") -Force
        }
    }
    Write-Host "[OK] Live database and code backed up to: $BackupDir" -ForegroundColor Green
}

# 4. Copy ONLY app\*.py, scripts\*.ps1, and allowlisted root code/doc/test files
if ($DryRun) {
    Write-Host "[DRY RUN] Would copy app\*.py from $DevRoot\app -> $LiveRoot\app (excluding __pycache__)" -ForegroundColor Yellow
    & robocopy (Join-Path $DevRoot "app") (Join-Path $LiveRoot "app") *.py /E /L /XD "__pycache__" /NJH /NJS /NP
    if ($LASTEXITCODE -ge 8) { throw "Dry-run robocopy failed for app\ (exit $LASTEXITCODE)" }

    Write-Host "[DRY RUN] Would copy scripts\*.ps1 from $DevRoot\scripts -> $LiveRoot\scripts" -ForegroundColor Yellow
    & robocopy (Join-Path $DevRoot "scripts") (Join-Path $LiveRoot "scripts") *.ps1 /E /L /NJH /NJS /NP
    if ($LASTEXITCODE -ge 8) { throw "Dry-run robocopy failed for scripts\ (exit $LASTEXITCODE)" }

    foreach ($f in $RootFilesToCopy) {
        $src = Join-Path $DevRoot $f
        if (Test-Path $src) {
            Write-Host "[DRY RUN] Would copy: $f"
        }
    }
} else {
    & robocopy (Join-Path $DevRoot "app") (Join-Path $LiveRoot "app") *.py /E /XD "__pycache__" /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "robocopy failed for app\ (exit $LASTEXITCODE)" }

    New-Item -ItemType Directory -Force -Path (Join-Path $LiveRoot "scripts") | Out-Null
    & robocopy (Join-Path $DevRoot "scripts") (Join-Path $LiveRoot "scripts") *.ps1 /E /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "robocopy failed for scripts\ (exit $LASTEXITCODE)" }

    foreach ($f in $RootFilesToCopy) {
        $src = Join-Path $DevRoot $f
        if (Test-Path $src) {
            Copy-Item $src (Join-Path $LiveRoot $f) -Force
        }
    }
    Write-Host "[OK] Code, docs, and scripts copied safely (data, config, client folders, and .test_venv untouched)." -ForegroundColor Green
}

# 5. Install any missing requirements into the live app's Python environment
$reqFile = Join-Path $(if ($DryRun) { $DevRoot } else { $LiveRoot }) "requirements.txt"
if ($DryRun) {
    Write-Host "[DRY RUN] Would install requirements into: $livePy" -ForegroundColor Yellow
    Write-Host "[DRY RUN] Command: `"$livePy`" -m pip install -r `"$reqFile`""
} else {
    Write-Host "Installing requirements into live Python: $livePy ..."
    & $livePy -m pip install -r $reqFile
    if ($LASTEXITCODE -ne 0) {
        throw "pip install failed (exit $LASTEXITCODE). Roll back using backup at: $BackupDir"
    }
    Write-Host "[OK] Requirements installed/verified in live Python." -ForegroundColor Green
}

Write-Host ""
if ($DryRun) {
    Write-Host "=== DRY RUN COMPLETE — NO FILES WERE CHANGED ===" -ForegroundColor Cyan
} else {
    Write-Host "=== SYNC COMPLETE ===" -ForegroundColor Green
    Write-Host "Backup saved at: $BackupDir"
}
Write-Host ""
Write-Host "ROLLBACK COMMANDS (if needed):" -ForegroundColor Yellow
Write-Host "  1. Close CA Office Automation."
Write-Host "  2. Run:"
Write-Host "     robocopy `"$BackupDir\app`" `"$LiveRoot\app`" /E"
Write-Host "     robocopy `"$BackupDir\scripts`" `"$LiveRoot\scripts`" /E"
Write-Host "     Copy-Item `"$BackupDir\root_files\*`" `"$LiveRoot\`" -Force"
Write-Host "     Copy-Item `"$BackupDir\data\ca_automation.db*`" `"$LiveRoot\data\`" -Force"
Write-Host "  3. Restart Start_CA_Automation.bat."
