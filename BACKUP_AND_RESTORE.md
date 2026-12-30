# Backup & Restore Guide

## Automatic Backups
- Every sync with newly downloaded files creates a timestamped ZIP in `10_BACKUPS\ca_automation_backup_YYYYMMDD_HHMMSS.zip` containing:
  - `data/ca_automation.db`
  - `config/settings.json`
  - `01_CLIENT_MASTER/CLIENT_MASTER.xlsx`
  - `08_REPORTS/REVIEW_REPORT.xlsx`
  - `09_AUDIT_LOGS/audit_log.csv`
- **No OAuth tokens, client secrets, or passwords are ever included in backups.**
- Every database migration automatically creates a verified SQLite online backup: `10_BACKUPS\pre_migration_v<N>_<timestamp>.db`.

## Manual Backup & Verification

```powershell
# Create a backup ZIP
python scripts\backup_restore.py backup

# Verify a ZIP or .db backup (also checks that zero secrets leaked inside ZIP)
python scripts\backup_restore.py verify --backup-file "10_BACKUPS\ca_automation_backup_YYYYMMDD_HHMMSS.zip"
```

## Safe Restoration (Always Test on a Copy First!)

1. Close the desktop application (`Start_CA_Automation.bat`).
2. Test restoring the SQLite backup to a **temporary test path** first:
   ```powershell
   python scripts\backup_restore.py restore-db --backup-file "10_BACKUPS\pre_migration_v1_XXXX.db" --target-db "C:\Temp\test_restore.db"
   python scripts\backup_restore.py verify --backup-file "C:\Temp\test_restore.db"
   ```
3. Once verified, back up your current `data\ca_automation.db` under a new name (`ca_automation.old.db`) — **never overwrite your only backup**.
4. Copy the verified backup into `data\ca_automation.db` and relaunch the app.
5. Re-authorize Gmail/Drive only if restoring onto a different Windows laptop/user profile (since Windows Credential Manager / DPAPI binds secrets to your Windows user account).
