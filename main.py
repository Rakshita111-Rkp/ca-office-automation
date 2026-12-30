"""Entry point for CA Office Document Automation System.

Usage:
    python main.py              -> Launch Desktop Dashboard GUI
    python main.py --init       -> Initialize folder structure, CLIENT_MASTER.xlsx, and DB
    python main.py --sync-now   -> Run one sync cycle headless (for Windows Task Scheduler)
    python main.py --backup     -> Create a timestamped ZIP backup of DB & config
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from app.config import AppPaths, load_settings
from app.sync_engine import SyncEngine


def main() -> int:
    parser = argparse.ArgumentParser(description="CA Office Document Automation System")
    parser.add_argument("--root", type=str, default=str(ROOT_DIR), help="Automation root folder")
    parser.add_argument("--init", action="store_true", help="Initialize folders and CLIENT_MASTER.xlsx")
    parser.add_argument("--sync-now", action="store_true", help="Run sync once without GUI")
    parser.add_argument("--backup", action="store_true", help="Create backup ZIP")
    args = parser.parse_args()

    paths = AppPaths(args.root)
    settings = load_settings(paths)
    engine = SyncEngine(paths, settings)
    engine.initialize_environment()

    if args.init:
        print(f"Initialized CA Office Automation at: {paths.root}")
        print(f"CLIENT_MASTER.xlsx: {paths.client_master_file}")
        return 0

    if args.backup:
        zip_path = engine.backup_mgr.create_backup(keep_count=settings.backup_keep_count)
        print(f"Backup created: {zip_path}")
        return 0

    if args.sync_now:
        summary = engine.run_sync(trigger_type="scheduled")
        print(f"Sync status: {summary.status} | {summary.summary_text}")
        if summary.errors:
            for e in summary.errors:
                print(f"ERROR: {e}")
        return 0 if summary.status in ("success", "partial") else 1

    # Default: launch desktop GUI
    from app.gui import launch_gui
    launch_gui(engine)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
