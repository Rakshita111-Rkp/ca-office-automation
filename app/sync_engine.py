"""Unified sync pipeline combining Gmail, Google Drive, and local test ingestion."""

from __future__ import annotations

import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional

from .audit_backup import AuditLogger, BackupManager
from .classifier import classify_document
from .client_master import ClientMasterManager
from .config import AppPaths, AppSettings, CATEGORY_LABELS, save_settings
from .database import Database
from .db_migrations import apply_migrations
from .drive_collector import DriveCollector
from .duplicate_detector import DuplicateDetector
from .folder_manager import FolderManager, compute_sha256
from .gmail_collector import CollectedItem, GmailCollector
from .review_report import ReviewReportGenerator
from .security import SecureCredentialStore
from .text_extractor import extract_document_content


@dataclass
class SyncSummary:
    run_id: int = 0
    status: str = "success"  # success, partial, failed
    downloaded: int = 0
    duplicates: int = 0
    failed: int = 0
    review_flagged: int = 0
    unidentified: int = 0
    errors: List[str] = field(default_factory=list)
    review_report_path: str = ""
    backup_path: str = ""
    summary_text: str = ""


class SyncEngine:
    """Orchestrates end-to-end collection, deduplication, classification, filing, reporting, and backup."""

    def __init__(self, paths: AppPaths, settings: AppSettings) -> None:
        self.paths = paths
        self.settings = settings
        self.db = Database(paths.db_file)
        # Apply versioned Phase 3 + Phase 4 migrations safely (creates verified backup first!)
        apply_migrations(paths.db_file, paths.backups_dir)
        self.cred_store = SecureCredentialStore(paths.credentials_fallback_dir)
        self.folder_mgr = FolderManager(paths)
        self.audit = AuditLogger(paths, self.db)
        self.backup_mgr = BackupManager(paths, self.audit)
        self.client_mgr = ClientMasterManager(paths, self.db, self.folder_mgr)
        self.deduper = DuplicateDetector(self.db)
        self.report_gen = ReviewReportGenerator(paths, self.db)
        self.gmail = GmailCollector(paths, settings, self.cred_store)
        self.drive = DriveCollector(paths, settings, self.cred_store)
        self._sync_lock = threading.Lock()

    def initialize_environment(self) -> None:
        """Ensure folders, settings.json, CLIENT_MASTER.xlsx (3 dummy clients), DB, and initial report exist."""
        self.folder_mgr.ensure_base_structure()
        if not self.paths.settings_file.exists():
            save_settings(self.paths, self.settings)
        self.client_mgr.ensure_client_master_exists(create_initial_folders=True)
        if not self.paths.review_report_file.exists():
            self.report_gen.generate()
        gst_review_file = self.paths.reports_dir / "GST_REVIEW_REPORT.xlsx"
        if not gst_review_file.exists():
            from .gst_validator import _write_review_workbook
            _write_review_workbook(gst_review_file, self.db.get_gst_validation_issues(), "All Clients")
        # Clean orphaned temporary staging files older than 2 hours left after a hard crash
        try:
            import time
            cutoff = time.time() - 7200
            for stale in self.paths.staging_dir.glob("*"):
                if stale.is_file() and stale.stat().st_mtime < cutoff:
                    stale.unlink(missing_ok=True)
        except Exception:
            pass

    def process_collected_item(
        self,
        item: CollectedItem,
        clients: List[Dict],
        summary: SyncSummary,
    ) -> None:
        """Process a single collected file from ANY source through the exact same pipeline."""
        temp_path = Path(item.temp_file_path)
        try:
            # 1. Source ID duplicate guard
            if self.deduper.check_source_already_processed(item.source_unique_id):
                summary.duplicates += 1
                self.audit.record(
                    event_type="DUPLICATE_SKIPPED",
                    status="skipped",
                    source=item.source,
                    filename=item.original_filename,
                    source_id=item.source_unique_id,
                    details="Already processed (matching source ID).",
                )
                return

            # 2. Content SHA-256 duplicate guard
            file_hash = compute_sha256(temp_path)
            file_size = temp_path.stat().st_size
            hash_check = self.deduper.check_file_hash_duplicate(file_hash)
            if hash_check.is_exact_duplicate:
                summary.duplicates += 1
                self.db.record_source_event(
                    source=item.source,
                    source_unique_id=item.source_unique_id,
                    original_filename=item.original_filename,
                    status="duplicate",
                    source_message_id=item.source_message_id,
                    source_attachment_id=item.source_attachment_id,
                    source_location=item.source_location,
                    source_date=item.source_date,
                    file_hash=file_hash,
                    file_size=file_size,
                    error_message=hash_check.reason,
                )
                self.audit.record(
                    event_type="DUPLICATE_SKIPPED",
                    status="skipped",
                    source=item.source,
                    filename=item.original_filename,
                    source_id=item.source_unique_id,
                    destination_path=hash_check.matched_path,
                    details=hash_check.reason,
                )
                return

            # 3. Local text extraction (PDF / Excel / CSV / DOCX / Image)
            extraction = extract_document_content(temp_path)

            # 4. Classification (client, accounting month from doc, category, invoice no.)
            cls = classify_document(
                extraction=extraction,
                clients=clients,
                original_filename=item.original_filename,
                source=item.source,
                sender_email=item.sender_email,
                email_subject=item.email_subject,
                drive_folder_id=item.drive_folder_id,
                drive_folder_path=item.drive_folder_path,
            )

            # 5. Possible duplicate invoice check (same client + same invoice no. + different hash)
            inv_dup = self.deduper.check_possible_duplicate_invoice(
                client_id=cls.client_id,
                invoice_number=cls.invoice_number,
                file_hash=file_hash,
            )
            if inv_dup.is_possible_duplicate_invoice:
                cls.issues.append(("Possible Duplicate Invoice", inv_dup.reason))
                cls.needs_review = True
                if cls.client_id:
                    cls.detected_category = "08_REVIEW_REQUIRED"

            # 6. Resolve destination directory & save without overwriting
            target_dir = self.folder_mgr.get_target_directory(
                client_id=cls.client_id,
                client_name=cls.client_name if cls.client_id else None,
                month_code=cls.detected_month,
                category_folder=cls.detected_category,
            )
            saved_path, saved_filename = self.folder_mgr.save_file_safely(
                temp_path, target_dir, item.original_filename
            )

            # 7. Record in SQLite
            combined_reasons = " | ".join(f"{code}: {reason}" for code, reason in cls.issues)
            doc_id = self.db.insert_document(
                {
                    "client_id": cls.client_id,
                    "client_name": cls.client_name,
                    "original_filename": item.original_filename,
                    "saved_filename": saved_filename,
                    "saved_path": str(saved_path),
                    "source": item.source,
                    "source_unique_id": item.source_unique_id,
                    "source_message_id": item.source_message_id,
                    "source_location": item.source_location,
                    "source_date": item.source_date,
                    "file_hash": file_hash,
                    "file_size": file_size,
                    "detected_category": cls.detected_category if cls.client_id else "UNIDENTIFIED",
                    "detected_month": cls.detected_month,
                    "invoice_number": cls.invoice_number,
                    "document_date": cls.document_date,
                    "confidence": cls.confidence,
                    "needs_review": cls.needs_review,
                    "review_reason": combined_reasons,
                }
            )
            self.db.record_source_event(
                source=item.source,
                source_unique_id=item.source_unique_id,
                original_filename=item.original_filename,
                status="downloaded",
                source_message_id=item.source_message_id,
                source_attachment_id=item.source_attachment_id,
                source_location=item.source_location,
                source_date=item.source_date,
                file_hash=file_hash,
                file_size=file_size,
            )

            # 8. Insert Review Queue entries for every flagged issue
            if cls.issues:
                summary.review_flagged += 1
                for issue_code, issue_reason in cls.issues:
                    self.db.insert_review_issue(
                        {
                            "document_id": doc_id,
                            "client_name": cls.client_name,
                            "original_filename": item.original_filename,
                            "source": item.source,
                            "detected_category": (
                                CATEGORY_LABELS.get(cls.detected_category, cls.detected_category)
                                if cls.client_id else "Unidentified Client"
                            ),
                            "detected_month": cls.detected_month,
                            "issue": issue_code,
                            "reason": issue_reason,
                            "review_status": "Pending Review",
                            "invoice_number": cls.invoice_number,
                            "saved_path": str(saved_path),
                            "source_id": item.source_unique_id,
                        }
                    )

            if not cls.client_id:
                summary.unidentified += 1
            summary.downloaded += 1

            self.audit.record(
                event_type="DOCUMENT_SAVED",
                status="review_required" if cls.needs_review else "success",
                source=item.source,
                client_id=cls.client_id or "UNIDENTIFIED",
                filename=saved_filename,
                source_id=item.source_unique_id,
                destination_path=str(saved_path),
                details=(
                    f"Month={cls.detected_month} ({cls.month_source}) | "
                    f"Category={cls.detected_category} | Inv={cls.invoice_number or 'N/A'} | "
                    f"ClientMatch={cls.client_match_method}"
                    + (f" | Review={combined_reasons}" if combined_reasons else "")
                ),
            )
        except Exception as exc:
            summary.failed += 1
            err_msg = f"Failed to process '{item.original_filename}' ({item.source}): {exc}"
            summary.errors.append(err_msg)
            self.db.record_source_event(
                source=item.source,
                source_unique_id=item.source_unique_id,
                original_filename=item.original_filename,
                status="failed",
                source_message_id=item.source_message_id,
                source_attachment_id=item.source_attachment_id,
                source_location=item.source_location,
                source_date=item.source_date,
                error_message=str(exc),
            )
            self.audit.record(
                event_type="PROCESS_ERROR",
                status="failed",
                source=item.source,
                filename=item.original_filename,
                source_id=item.source_unique_id,
                details=str(exc),
            )
        finally:
            # Clean up temporary staging file
            if temp_path.exists() and self.paths.staging_dir in temp_path.parents:
                try:
                    temp_path.unlink()
                except Exception:
                    pass

    def run_sync(
        self,
        trigger_type: str = "manual",
        include_gmail: bool = True,
        include_drive: bool = True,
        extra_items: Optional[List[CollectedItem]] = None,
        progress_cb: Optional[Callable[[str], None]] = None,
    ) -> SyncSummary:
        """Execute a full sync across connected sources (non-overlapping via lock)."""
        if not self._sync_lock.acquire(blocking=False):
            return SyncSummary(
                status="failed",
                errors=["A sync is already running. Please wait for it to finish."],
                summary_text="Sync already in progress.",
            )

        summary = SyncSummary()
        try:
            self.initialize_environment()
            summary.run_id = self.db.start_sync_run(trigger_type=trigger_type)

            # Refresh client master from Excel first so edits take effect immediately
            try:
                loaded, warnings = self.client_mgr.sync_excel_to_db(create_folders=True)
                for w in warnings:
                    self.audit.record("CLIENT_MASTER_WARNING", "warning", details=w)
            except Exception as exc:
                msg = f"CLIENT_MASTER.xlsx read warning: {exc}"
                summary.errors.append(msg)
                self.audit.record("CLIENT_MASTER_ERROR", "failed", details=str(exc))

            clients = self.db.get_clients(active_only=False)
            collected: List[CollectedItem] = list(extra_items or [])
            any_source_attempted = bool(extra_items)
            any_source_ok = bool(extra_items)

            # Source A: Gmail
            if include_gmail:
                if self.gmail.is_connected():
                    any_source_attempted = True
                    gm_items, gm_errors = self.gmail.collect_attachments(
                        clients=clients,
                        is_already_processed=self.deduper.check_source_already_processed,
                        progress_cb=progress_cb,
                    )
                    collected.extend(gm_items)
                    if not gm_errors:
                        any_source_ok = True
                    elif gm_items:
                        any_source_ok = True
                    for err in gm_errors:
                        summary.failed += 1
                        summary.errors.append(err["error"])
                        self.db.record_source_event(
                            source="Gmail",
                            source_unique_id=err.get("source_id") or f"gmail_err:{summary.run_id}:{summary.failed}",
                            original_filename=err.get("filename") or "Gmail Sync",
                            status="failed",
                            error_message=err["error"],
                        )
                        self.audit.record(
                            event_type="GMAIL_ERROR",
                            status="failed",
                            source="Gmail",
                            filename=err.get("filename", ""),
                            source_id=err.get("source_id", ""),
                            details=err["error"],
                        )
                elif not include_drive and not extra_items:
                    summary.errors.append("Gmail is not connected yet.")

            # Source B: Google Drive
            if include_drive:
                if self.drive.is_connected():
                    any_source_attempted = True
                    gd_items, gd_errors = self.drive.collect_files(
                        clients=clients,
                        is_already_processed=self.deduper.check_source_already_processed,
                        progress_cb=progress_cb,
                    )
                    collected.extend(gd_items)
                    if not gd_errors:
                        any_source_ok = True
                    elif gd_items:
                        any_source_ok = True
                    for err in gd_errors:
                        summary.failed += 1
                        summary.errors.append(err["error"])
                        self.db.record_source_event(
                            source="Google Drive",
                            source_unique_id=err.get("source_id") or f"drive_err:{summary.run_id}:{summary.failed}",
                            original_filename=err.get("filename") or "Google Drive Sync",
                            status="failed",
                            error_message=err["error"],
                        )
                        self.audit.record(
                            event_type="DRIVE_ERROR",
                            status="failed",
                            source="Google Drive",
                            filename=err.get("filename", ""),
                            source_id=err.get("source_id", ""),
                            details=err["error"],
                        )
                elif not include_gmail and not extra_items:
                    summary.errors.append("Google Drive is not connected yet.")

            if not any_source_attempted:
                msg = (
                    "No data sources are connected yet. Please click 'Connect Gmail' "
                    "and/or 'Connect Google Drive' to authorize access."
                )
                summary.status = "failed"
                summary.errors.append(msg)
                summary.summary_text = msg
                self.db.finish_sync_run(
                    summary.run_id, "failed", 0, 0, 0, 0, summary=msg, error_details=msg
                )
                return summary

            # Process every collected item through the unified pipeline
            total = len(collected)
            for idx, item in enumerate(collected, start=1):
                if progress_cb:
                    progress_cb(f"Processing ({idx}/{total}): {item.original_filename}")
                self.process_collected_item(item, clients, summary)

            # Regenerate Excel Review Report
            if progress_cb:
                progress_cb("Updating Excel Review Report...")
            report_path = self.report_gen.generate()
            summary.review_report_path = str(report_path)

            # Determine run status
            if summary.failed > 0 and any_source_ok:
                summary.status = "partial"
            elif summary.failed > 0 and not any_source_ok:
                summary.status = "failed"
            else:
                summary.status = "success"

            # Automatic backup of DB + config + CLIENT_MASTER.xlsx
            if self.settings.auto_backup_on_sync and summary.downloaded > 0:
                if progress_cb:
                    progress_cb("Creating backup of app data & configuration...")
                bk = self.backup_mgr.create_backup(keep_count=self.settings.backup_keep_count)
                summary.backup_path = str(bk)

            summary.summary_text = (
                f"Downloaded: {summary.downloaded} | "
                f"Duplicates skipped: {summary.duplicates} | "
                f"Needs review: {summary.review_flagged} | "
                f"Unidentified: {summary.unidentified} | "
                f"Failed: {summary.failed}"
            )
            self.db.finish_sync_run(
                summary.run_id,
                summary.status,
                summary.downloaded,
                summary.duplicates,
                summary.failed,
                summary.review_flagged,
                summary=summary.summary_text,
                error_details=" ; ".join(summary.errors[:10]),
            )
            self.audit.record(
                event_type="SYNC_COMPLETED",
                status=summary.status,
                details=summary.summary_text,
            )
            return summary
        finally:
            self._sync_lock.release()
