"""Local folder structure management and safe, non-overwriting file storage."""

from __future__ import annotations

import hashlib
import re
import shutil
from datetime import date, datetime
from pathlib import Path
from typing import Optional, Tuple

from .config import (
    AppPaths,
    MONTH_CATEGORY_FOLDERS,
    TOP_LEVEL_FOLDERS,
)

# Windows reserved characters and device names
_ILLEGAL_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

_MONTH_ABBR = [
    "", "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
]


def format_mmmyy(dt: date | datetime) -> str:
    """Format a date/datetime as MMMYY (e.g., DEC26, JAN27)."""
    return f"{_MONTH_ABBR[dt.month]}{dt.year % 100:02d}"


def sanitize_filename(name: str, max_length: int = 150) -> str:
    """Preserve original filename while removing characters disallowed on Windows."""
    if not name or not name.strip():
        return "unnamed_document"
    cleaned = _ILLEGAL_CHARS_RE.sub("_", name.strip())
    cleaned = cleaned.rstrip(" .")
    if not cleaned:
        cleaned = "unnamed_document"

    p = Path(cleaned)
    stem = p.stem or "document"
    suffix = p.suffix

    if stem.upper() in _RESERVED_NAMES:
        stem = f"_{stem}"

    # Truncate stem only if extremely long (keep Windows path limit safe)
    allowed_stem_len = max(20, max_length - len(suffix))
    if len(stem) > allowed_stem_len:
        stem = stem[:allowed_stem_len].rstrip(" .")

    return f"{stem}{suffix}"


def sanitize_folder_name(name: str, max_length: int = 60) -> str:
    cleaned = _ILLEGAL_CHARS_RE.sub("_", name.strip())
    cleaned = re.sub(r"\s+", " ", cleaned)
    cleaned = re.sub(r"[^A-Za-z0-9 _\-]", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip(" ._")
    return (cleaned[:max_length].rstrip(" ._")) or "CLIENT"


def compute_sha256(file_path: Path | str) -> str:
    """Compute SHA-256 hash of a file in streaming chunks."""
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class FolderManager:
    """Manages CA_OFFICE_AUTOMATION directory layout and safe file placement."""

    def __init__(self, paths: AppPaths) -> None:
        self.paths = paths

    def ensure_base_structure(self) -> None:
        """Create CA_OFFICE_AUTOMATION and all 11 required top-level folders."""
        self.paths.ensure_internal_dirs()
        for folder_name in TOP_LEVEL_FOLDERS:
            (self.paths.root / folder_name).mkdir(parents=True, exist_ok=True)

    def get_client_folder_name(self, client_id: str, client_name: str) -> str:
        safe_id = sanitize_folder_name(client_id, max_length=20).upper()
        safe_name = sanitize_folder_name(client_name, max_length=45)
        return f"{safe_id}_{safe_name}"

    def ensure_client_folder(self, client_id: str, client_name: str) -> Path:
        self.ensure_base_structure()
        folder = self.paths.client_documents_dir / self.get_client_folder_name(client_id, client_name)
        folder.mkdir(parents=True, exist_ok=True)
        return folder

    def ensure_month_structure(
        self, client_id: str, client_name: str, month_code: str
    ) -> Path:
        """Ensure client folder -> MMMYY folder -> all 9 required category subfolders."""
        client_dir = self.ensure_client_folder(client_id, client_name)
        safe_month = month_code.upper().strip() or "UNKNOWN_MONTH"
        if safe_month != "UNKNOWN_MONTH" and not re.fullmatch(r"[A-Z]{3}\d{2}", safe_month):
            safe_month = "UNKNOWN_MONTH"
        month_dir = client_dir / safe_month
        month_dir.mkdir(parents=True, exist_ok=True)
        for sub in MONTH_CATEGORY_FOLDERS:
            (month_dir / sub).mkdir(parents=True, exist_ok=True)
        return month_dir

    def get_target_directory(
        self,
        client_id: Optional[str],
        client_name: Optional[str],
        month_code: str,
        category_folder: str,
    ) -> Path:
        """Resolve destination folder, routing unidentified docs to 11_UNIDENTIFIED_DOCUMENTS."""
        self.ensure_base_structure()
        if not client_id or not client_name:
            safe_month = month_code.upper().strip() or "UNKNOWN_MONTH"
            if safe_month != "UNKNOWN_MONTH" and not re.fullmatch(r"[A-Z]{3}\d{2}", safe_month):
                safe_month = "UNKNOWN_MONTH"
            target = self.paths.unidentified_dir / safe_month
            target.mkdir(parents=True, exist_ok=True)
            return target

        month_dir = self.ensure_month_structure(client_id, client_name, month_code)
        cat = category_folder if category_folder in MONTH_CATEGORY_FOLDERS else "08_REVIEW_REQUIRED"
        target = month_dir / cat
        target.mkdir(parents=True, exist_ok=True)
        return target

    def save_file_safely(
        self,
        source_temp_path: Path | str,
        target_dir: Path,
        original_filename: str,
    ) -> Tuple[Path, str]:
        """Copy file to target_dir preserving original filename without EVER overwriting.

        If a file with the same name already exists, appends _v2, _v3, ... to the stem.
        Returns (final_saved_path, saved_filename).
        """
        target_dir.mkdir(parents=True, exist_ok=True)
        clean_name = sanitize_filename(original_filename)
        candidate = target_dir / clean_name

        if not candidate.exists():
            shutil.copy2(source_temp_path, candidate)
            return candidate, candidate.name

        stem = Path(clean_name).stem
        suffix = Path(clean_name).suffix
        counter = 2
        while True:
            new_name = f"{stem}_v{counter}{suffix}"
            candidate = target_dir / new_name
            if not candidate.exists():
                shutil.copy2(source_temp_path, candidate)
                return candidate, candidate.name
            counter += 1
