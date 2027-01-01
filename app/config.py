"""Configuration, constants, and path definitions for CA Office Document Automation."""

from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Dict, List

APP_NAME = "CA Office Document Automation"
DEFAULT_EMAIL_ACCOUNT = os.environ.get("CA_DEFAULT_EMAIL_ACCOUNT", "")

# Default local storage path (strictly local, avoids OneDrive cloud sync for client confidentiality)
DEFAULT_ROOT_DIR = Path(os.environ.get("USERPROFILE", str(Path.home()))) / "Documents" / "CA_OFFICE_AUTOMATION"

# Top-level folders required by specification
TOP_LEVEL_FOLDERS: List[str] = [
    "01_CLIENT_MASTER",
    "02_CLIENT_DOCUMENTS",
    "03_PROCESSED_DATA",
    "04_GST_RETURNS",
    "05_TALLY_IMPORTS",
    "06_TALLY_ERRORS",
    "07_BANK_STATEMENTS",
    "08_REPORTS",
    "09_AUDIT_LOGS",
    "10_BACKUPS",
    "11_UNIDENTIFIED_DOCUMENTS",
]

# Monthly category subfolders required inside each client's MMMYY folder
MONTH_CATEGORY_FOLDERS: List[str] = [
    "01_SALES",
    "02_PURCHASE",
    "03_EXPENSES",
    "04_FIXED_ASSETS",
    "05_BANK_STATEMENTS",
    "06_GST_DOCUMENTS",
    "07_OTHER_DOCUMENTS",
    "08_REVIEW_REQUIRED",
    "09_PROCESSED_RECORDS",
]

CATEGORY_LABELS: Dict[str, str] = {
    "01_SALES": "Sales Invoice",
    "02_PURCHASE": "Purchase Invoice",
    "03_EXPENSES": "Expense Bill",
    "04_FIXED_ASSETS": "Fixed Asset Invoice",
    "05_BANK_STATEMENTS": "Bank Statement",
    "06_GST_DOCUMENTS": "GST Document",
    "07_OTHER_DOCUMENTS": "Other Document",
    "08_REVIEW_REQUIRED": "Review Required",
    "09_PROCESSED_RECORDS": "Processed Record",
}

CLIENT_MASTER_COLUMNS: List[str] = [
    "Client ID",
    "Client Name",
    "GSTIN",
    "Email Address",
    "WhatsApp Number",
    "Google Drive Folder Link",
    "Tally Company Name",
    "Status",
]

REVIEW_REPORT_COLUMNS: List[str] = [
    "Client name",
    "Original filename",
    "Source (Gmail or Google Drive)",
    "Detected category",
    "Detected month",
    "Issue",
    "Reason",
    "Review status",
    "Invoice number",
    "Saved path",
    "Source ID",
    "Logged at",
]

# Supported document extensions
SUPPORTED_EXTENSIONS = {
    ".pdf",
    ".xls",
    ".xlsx",
    ".xlsm",
    ".csv",
    ".doc",
    ".docx",
    ".txt",
    ".png",
    ".jpg",
    ".jpeg",
    ".tif",
    ".tiff",
    ".bmp",
    ".webp",
}

# Google Docs/Sheets/Slides export mapping (read-only export)
GOOGLE_EXPORT_MIME_TYPES = {
    "application/vnd.google-apps.document": (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".docx",
    ),
    "application/vnd.google-apps.spreadsheet": (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xlsx",
    ),
    "application/vnd.google-apps.presentation": (
        "application/pdf",
        ".pdf",
    ),
}

# Official least-privilege read-only OAuth scopes (never modifies or deletes user data)
GMAIL_SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",
]

DRIVE_SCOPES = [
    "https://www.googleapis.com/auth/drive.readonly",
    "https://www.googleapis.com/auth/userinfo.email",
    "openid",
]


@dataclass
class AppSettings:
    """Non-sensitive application configuration stored in config/settings.json."""

    expected_gmail_account: str = DEFAULT_EMAIL_ACCOUNT
    sync_interval_minutes: int = 15
    gmail_lookback_days: int = 30
    gmail_max_messages_per_sync: int = 200
    drive_max_files_per_sync: int = 500
    auto_backup_on_sync: bool = True
    backup_keep_count: int = 20
    auto_sync_enabled_on_startup: bool = False
    client_master_filename: str = "CLIENT_MASTER.xlsx"
    review_report_filename: str = "REVIEW_REPORT.xlsx"
    extra_supported_senders_only: bool = False
    include_drive_shared_with_me: bool = True
    skip_small_inline_images_kb: int = 15  # Ignore email signature logos (<15 KB)
    ignored_email_senders: List[str] = field(default_factory=list)


class AppPaths:
    """Resolves every folder and file path relative to the automation root."""

    def __init__(self, root_dir: Path | str | None = None) -> None:
        if root_dir is not None:
            self.root = Path(root_dir).expanduser().resolve()
        else:
            # Infer root as parent of 'app' package directory
            self.root = Path(__file__).resolve().parent.parent

        self.client_master_dir = self.root / "01_CLIENT_MASTER"
        self.client_documents_dir = self.root / "02_CLIENT_DOCUMENTS"
        self.processed_data_dir = self.root / "03_PROCESSED_DATA"
        self.gst_returns_dir = self.root / "04_GST_RETURNS"
        self.tally_imports_dir = self.root / "05_TALLY_IMPORTS"
        self.tally_errors_dir = self.root / "06_TALLY_ERRORS"
        self.bank_statements_dir = self.root / "07_BANK_STATEMENTS"
        self.reports_dir = self.root / "08_REPORTS"
        self.audit_logs_dir = self.root / "09_AUDIT_LOGS"
        self.backups_dir = self.root / "10_BACKUPS"
        self.unidentified_dir = self.root / "11_UNIDENTIFIED_DOCUMENTS"

        self.config_dir = self.root / "config"
        self.data_dir = self.root / "data"
        self.staging_dir = self.data_dir / "_staging"

        self.settings_file = self.config_dir / "settings.json"
        self.db_file = self.data_dir / "ca_automation.db"
        self.client_master_file = self.client_master_dir / "CLIENT_MASTER.xlsx"
        self.review_report_file = self.reports_dir / "REVIEW_REPORT.xlsx"
        self.audit_csv_file = self.audit_logs_dir / "audit_log.csv"
        self.app_log_file = self.audit_logs_dir / "app.log"
        self.credentials_fallback_dir = self.data_dir / "_secure_vault"

    def ensure_internal_dirs(self) -> None:
        for path in [
            self.root,
            self.config_dir,
            self.data_dir,
            self.staging_dir,
            self.credentials_fallback_dir,
        ]:
            path.mkdir(parents=True, exist_ok=True)


def load_settings(paths: AppPaths) -> AppSettings:
    """Load settings from config/settings.json, creating defaults if missing."""
    paths.ensure_internal_dirs()
    if not paths.settings_file.exists():
        settings = AppSettings()
        save_settings(paths, settings)
        return settings
    try:
        raw = json.loads(paths.settings_file.read_text(encoding="utf-8"))
        valid_fields = {f.name for f in AppSettings.__dataclass_fields__.values()}
        filtered = {k: v for k, v in raw.items() if k in valid_fields}
        return AppSettings(**filtered)
    except Exception:
        return AppSettings()


def save_settings(paths: AppPaths, settings: AppSettings) -> None:
    """Persist non-sensitive settings to config/settings.json."""
    paths.ensure_internal_dirs()
    paths.settings_file.write_text(
        json.dumps(asdict(settings), indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
