"""Standalone backup, verify, test-restore, and restore utility for CA Office Automation."""

from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from app.config import AppPaths, load_settings
from app.db_migrations import restore_database_from_backup
from app.sync_engine import SyncEngine


def main() -> int:
    parser = argparse.ArgumentParser(description="CA Office Automation Backup & Restore Tool")
    parser.add_argument("action", choices=["backup", "verify", "restore-db"], help="Action to perform")
    parser.add_argument("--root", default=str(ROOT_DIR), help="Automation root directory")
    parser.add_argument("--backup-file", default="", help="Path to .zip or .db backup file")
    parser.add_argument("--target-db", default="", help="Destination DB path for restore-db (use a test copy first!)")
    args = parser.parse_args()

    paths = AppPaths(args.root)
    if args.action == "backup":
        engine = SyncEngine(paths, load_settings(paths))
        zip_path = engine.backup_mgr.create_backup(keep_count=30)
        print(f"BACKUP CREATED: {zip_path}")
        return 0

    if args.action == "verify":
        bf = Path(args.backup_file)
        if not bf.exists():
            print(f"ERROR: Backup not found: {bf}")
            return 1
        if bf.suffix.lower() == ".zip":
            with zipfile.ZipFile(bf, "r") as zf:
                bad = zf.testzip()
                if bad:
                    print(f"ERROR: Corrupted member in zip: {bad}")
                    return 1
                names = zf.namelist()
                print(f"ZIP OK ({len(names)} files): {names}")
                # Verify no credentials/tokens leaked inside backup
                forbidden = [n for n in names if any(k in n.lower() for k in ("dpapi", "token", "client_secret"))]
                if forbidden:
                    print(f"WARNING: Sensitive files found inside backup: {forbidden}")
                    return 2
        else:
            import sqlite3
            conn = sqlite3.connect(str(bf))
            res = conn.execute("PRAGMA integrity_check;").fetchone()
            conn.close()
            if not res or res[0] != "ok":
                print(f"ERROR: SQLite integrity check failed: {res}")
                return 1
            print(f"SQLITE BACKUP OK: {bf}")
        return 0

    if args.action == "restore-db":
        if not args.backup_file or not args.target_db:
            print("ERROR: --backup-file and --target-db are required.")
            return 1
        restore_database_from_backup(Path(args.backup_file), Path(args.target_db))
        print(f"RESTORED SAFELY TO: {args.target_db}")
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
