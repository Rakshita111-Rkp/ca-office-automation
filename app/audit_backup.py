"""Audit logging (append-only CSV + SQLite + app.log) and configuration/database backups."""

from __future__ import annotations

import csv
import logging
import sqlite3
import tempfile
import zipfile
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Optional

from .config import AppPaths
from .database import Database, utc_now_iso
from .security import redact_sensitive_text

AUDIT_CSV_HEADERS = [
    "Timestamp",
    "Event Type",
    "Status",
    "Source",
    "Client ID",
    "Filename",
    "Source ID",
    "Destination Path",
    "Details",
]


def setup_file_logging(paths: AppPaths) -> logging.Logger:
    """Configure rotating application log file inside 09_AUDIT_LOGS/app.log."""
    paths.audit_logs_dir.mkdir(parents=True, exist_ok=True)
    root_logger = logging.getLogger("ca_office_automation")
    root_logger.setLevel(logging.INFO)
    if not root_logger.handlers:
        handler = RotatingFileHandler(
            str(paths.app_log_file),
            maxBytes=2 * 1024 * 1024,
            backupCount=5,
            encoding="utf-8",
        )
        fmt = logging.Formatter(
            "%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        handler.setFormatter(fmt)
        root_logger.addHandler(handler)
    return root_logger


class AuditLogger:
    """Writes every download, classification, file movement, and error to SQLite and CSV."""

    def __init__(self, paths: AppPaths, db: Database) -> None:
        self.paths = paths
        self.db = db
        self.paths.audit_logs_dir.mkdir(parents=True, exist_ok=True)
        self.logger = setup_file_logging(paths)

    def record(
        self,
        event_type: str,
        status: str,
        source: str = "",
        client_id: str = "",
        filename: str = "",
        source_id: str = "",
        destination_path: str = "",
        details: str = "",
    ) -> None:
        # Redact any accidental tokens/secrets/passwords before persisting anywhere
        safe_source_id = redact_sensitive_text(source_id)
        safe_dest = redact_sensitive_text(destination_path)
        safe_details = redact_sensitive_text(details)

        # 1. SQLite audit_events table
        self.db.log_audit(
            event_type=event_type,
            status=status,
            source=source,
            client_id=client_id,
            filename=filename,
            source_id=safe_source_id,
            destination_path=safe_dest,
            details=safe_details,
        )

        # 2. Append-only CSV log
        csv_path = self.paths.audit_csv_file
        write_header = not csv_path.exists()
        with open(csv_path, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            if write_header:
                writer.writerow(AUDIT_CSV_HEADERS)
            writer.writerow(
                [
                    utc_now_iso(),
                    event_type,
                    status,
                    source,
                    client_id,
                    filename,
                    safe_source_id,
                    safe_dest,
                    safe_details,
                ]
            )

        # 3. Rotating text log
        level = logging.ERROR if status.lower() in ("error", "failed") else logging.INFO
        self.logger.log(
            level,
            "[%s] %s | src=%s | client=%s | file=%s | dest=%s | %s",
            event_type,
            status,
            source,
            client_id,
            filename,
            safe_dest,
            safe_details,
        )


class BackupManager:
    """Creates timestamped ZIP backups of app DB, settings, CLIENT_MASTER.xlsx, and review report.

    Never stores plain-text credentials (OAuth tokens stay in Windows Credential Manager / DPAPI vault).
    """

    def __init__(self, paths: AppPaths, audit: Optional[AuditLogger] = None) -> None:
        self.paths = paths
        self.audit = audit

    def create_backup(self, keep_count: int = 20) -> Path:
        self.paths.backups_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        zip_path = self.paths.backups_dir / f"ca_automation_backup_{stamp}.zip"

        # Handle rapid consecutive backups in same second
        counter = 1
        while zip_path.exists():
            zip_path = self.paths.backups_dir / f"ca_automation_backup_{stamp}_{counter}.zip"
            counter += 1

        candidates = [
            (self.paths.db_file, "data/ca_automation.db"),
            (self.paths.settings_file, "config/settings.json"),
            (self.paths.client_master_file, "01_CLIENT_MASTER/CLIENT_MASTER.xlsx"),
            (self.paths.review_report_file, "08_REPORTS/REVIEW_REPORT.xlsx"),
            (self.paths.audit_csv_file, "09_AUDIT_LOGS/audit_log.csv"),
        ]

        included = 0
        temp_db_snapshot: Optional[Path] = None
        try:
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for src_path, arc_name in candidates:
                    if not src_path.exists():
                        continue
                    if src_path == self.paths.db_file:
                        # Use SQLite online backup API so WAL-mode frames are safely included
                        fd, tmp_name = tempfile.mkstemp(prefix="ca_bk_snap_", suffix=".db")
                        import os
                        os.close(fd)
                        temp_db_snapshot = Path(tmp_name)
                        src_conn = sqlite3.connect(str(src_path), timeout=30)
                        dst_conn = sqlite3.connect(str(temp_db_snapshot), timeout=30)
                        try:
                            src_conn.backup(dst_conn)
                        finally:
                            dst_conn.close()
                            src_conn.close()
                        zf.write(temp_db_snapshot, arcname=arc_name)
                        included += 1
                    else:
                        zf.write(src_path, arcname=arc_name)
                        included += 1
        finally:
            if temp_db_snapshot and temp_db_snapshot.exists():
                try:
                    temp_db_snapshot.unlink()
                except Exception:
                    pass

        # Prune old backups cleanly
        backups = sorted(
            self.paths.backups_dir.glob("ca_automation_backup_*.zip"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for old in backups[max(1, keep_count):]:
            try:
                old.unlink()
            except Exception:
                pass

        if self.audit:
            self.audit.record(
                event_type="BACKUP",
                status="success",
                destination_path=str(zip_path),
                details=f"Backed up {included} configuration/database files.",
            )
        return zip_path
