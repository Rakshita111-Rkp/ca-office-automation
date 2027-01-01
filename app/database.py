"""SQLite local tracking database for CA Office Document Automation."""

from __future__ import annotations

import sqlite3
import threading
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional


def utc_now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


class Database:
    """Thread-safe SQLite database wrapper storing clients, documents, sync history, review queue, and audit logs."""

    def __init__(self, db_path: Path | str) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self.init_schema()

    @contextmanager
    def connect(self) -> Iterator[sqlite3.Connection]:
        with self._lock:
            conn = sqlite3.connect(str(self.db_path), timeout=30)
            conn.row_factory = sqlite3.Row
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA foreign_keys=ON;")
            try:
                yield conn
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.close()

    def init_schema(self) -> None:
        with self.connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS clients (
                    client_id TEXT PRIMARY KEY,
                    client_name TEXT NOT NULL,
                    gstin TEXT DEFAULT '',
                    email_address TEXT DEFAULT '',
                    whatsapp_number TEXT DEFAULT '',
                    drive_folder_link TEXT DEFAULT '',
                    drive_folder_id TEXT DEFAULT '',
                    tally_company_name TEXT DEFAULT '',
                    status TEXT DEFAULT 'Active',
                    folder_path TEXT DEFAULT '',
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS source_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    source TEXT NOT NULL,                  -- 'Gmail' or 'Google Drive' or 'Local Test'
                    source_unique_id TEXT NOT NULL UNIQUE, -- gmail:msg_id:att_id or drive:file_id:rev
                    source_message_id TEXT DEFAULT '',     -- Gmail message ID or Drive file ID
                    source_attachment_id TEXT DEFAULT '',  -- Gmail attachment ID (if Gmail)
                    source_location TEXT DEFAULT '',       -- Sender email/subject or Drive folder path
                    source_date TEXT DEFAULT '',
                    original_filename TEXT NOT NULL,
                    file_hash TEXT DEFAULT '',
                    file_size INTEGER DEFAULT 0,
                    status TEXT NOT NULL,                  -- 'downloaded', 'duplicate', 'failed'
                    error_message TEXT DEFAULT '',
                    processed_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS documents (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id TEXT,
                    client_name TEXT DEFAULT 'UNIDENTIFIED',
                    original_filename TEXT NOT NULL,
                    saved_filename TEXT NOT NULL,
                    saved_path TEXT NOT NULL,
                    source TEXT NOT NULL,
                    source_unique_id TEXT NOT NULL,
                    source_message_id TEXT DEFAULT '',
                    source_location TEXT DEFAULT '',
                    source_date TEXT DEFAULT '',
                    file_hash TEXT NOT NULL,
                    file_size INTEGER DEFAULT 0,
                    detected_category TEXT NOT NULL,
                    detected_month TEXT NOT NULL,          -- MMMYY or UNKNOWN_MONTH
                    invoice_number TEXT DEFAULT '',
                    document_date TEXT DEFAULT '',
                    confidence TEXT DEFAULT '',
                    needs_review INTEGER DEFAULT 0,
                    review_reason TEXT DEFAULT '',
                    created_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_documents_hash ON documents(file_hash);
                CREATE INDEX IF NOT EXISTS idx_documents_client_inv ON documents(client_id, invoice_number);
                CREATE INDEX IF NOT EXISTS idx_source_records_hash ON source_records(file_hash);

                CREATE TABLE IF NOT EXISTS review_issues (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    document_id INTEGER,
                    client_name TEXT DEFAULT 'UNIDENTIFIED',
                    original_filename TEXT NOT NULL,
                    source TEXT NOT NULL,
                    detected_category TEXT DEFAULT '',
                    detected_month TEXT DEFAULT '',
                    issue TEXT NOT NULL,
                    reason TEXT NOT NULL,
                    review_status TEXT DEFAULT 'Pending Review',
                    invoice_number TEXT DEFAULT '',
                    saved_path TEXT DEFAULT '',
                    source_id TEXT DEFAULT '',
                    created_at TEXT NOT NULL,
                    resolved_at TEXT DEFAULT '',
                    FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE SET NULL
                );

                CREATE TABLE IF NOT EXISTS sync_runs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    started_at TEXT NOT NULL,
                    finished_at TEXT DEFAULT '',
                    trigger_type TEXT DEFAULT 'manual',    -- 'manual', 'auto', 'scheduled', 'test'
                    status TEXT NOT NULL,                  -- 'running', 'success', 'partial', 'failed'
                    downloaded_count INTEGER DEFAULT 0,
                    duplicate_count INTEGER DEFAULT 0,
                    failed_count INTEGER DEFAULT 0,
                    review_count INTEGER DEFAULT 0,
                    summary TEXT DEFAULT '',
                    error_details TEXT DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS audit_events (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    timestamp TEXT NOT NULL,
                    event_type TEXT NOT NULL,
                    source TEXT DEFAULT '',
                    client_id TEXT DEFAULT '',
                    filename TEXT DEFAULT '',
                    source_id TEXT DEFAULT '',
                    destination_path TEXT DEFAULT '',
                    status TEXT NOT NULL,
                    details TEXT DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS app_state (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );

                -- ============================================================
                -- PHASE 2 TABLES (STRICTLY CLIENT-ISOLATED BY client_id)
                -- ============================================================
                CREATE TABLE IF NOT EXISTS extracted_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id TEXT NOT NULL,
                    document_id INTEGER,
                    return_period TEXT NOT NULL,       -- MMMYY e.g. DEC26
                    financial_year TEXT NOT NULL,      -- e.g. FY2026-27
                    record_type TEXT NOT NULL,         -- SALES, PURCHASE, EXPENSE, FIXED_ASSET
                    doc_subtype TEXT DEFAULT 'INVOICE',-- INVOICE, CREDIT_NOTE, DEBIT_NOTE, EXPORT
                    document_name TEXT DEFAULT '',
                    party_name TEXT DEFAULT '',        -- Supplier/Vendor/Customer name
                    party_gstin TEXT DEFAULT '',       -- Extracted GSTIN
                    invoice_number TEXT DEFAULT '',
                    invoice_date TEXT DEFAULT '',      -- DD-MM-YYYY
                    place_of_supply TEXT DEFAULT '',   -- e.g. 27-Maharashtra
                    nature_of_supply TEXT DEFAULT '',  -- INTRA / INTER / EXPORT / UNCERTAIN
                    expense_category TEXT DEFAULT '',  -- Electricity / Rent / etc.
                    asset_description TEXT DEFAULT '',
                    hsn_sac TEXT DEFAULT '',
                    tax_rate REAL,
                    taxable_value REAL,
                    cgst REAL,
                    sgst REAL,
                    igst REAL,
                    cess REAL,
                    invoice_total REAL,
                    reverse_charge TEXT DEFAULT 'N',
                    itc_status TEXT DEFAULT 'Pending Review', -- Eligible, Ineligible, Uncertain - Review Required
                    extraction_confidence TEXT DEFAULT 'LOW',
                    notes TEXT DEFAULT '',
                    extracted_at TEXT NOT NULL,
                    UNIQUE(client_id, document_id, record_type)
                );

                CREATE INDEX IF NOT EXISTS idx_extracted_client_period
                    ON extracted_records(client_id, return_period, record_type);

                CREATE TABLE IF NOT EXISTS bank_transactions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id TEXT NOT NULL,
                    document_id INTEGER,
                    return_period TEXT NOT NULL,
                    txn_date TEXT DEFAULT '',
                    description TEXT DEFAULT '',
                    debit REAL,
                    credit REAL,
                    balance REAL,
                    source_filename TEXT DEFAULT '',
                    extracted_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_bank_client_period
                    ON bank_transactions(client_id, return_period);

                CREATE TABLE IF NOT EXISTS gst_validation_issues (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id TEXT NOT NULL,
                    client_name TEXT NOT NULL,
                    financial_year TEXT NOT NULL,
                    return_period TEXT NOT NULL,
                    document_id INTEGER,
                    extracted_record_id INTEGER,
                    document_name TEXT DEFAULT '',
                    invoice_number TEXT DEFAULT '',
                    detected_issue TEXT NOT NULL,
                    reason TEXT NOT NULL,
                    suggested_action TEXT DEFAULT '',
                    approval_status TEXT DEFAULT 'Pending CA Review',
                    severity TEXT DEFAULT 'WARNING',   -- ERROR, WARNING, INFO
                    created_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_gst_issues_client_period
                    ON gst_validation_issues(client_id, return_period);

                CREATE TABLE IF NOT EXISTS gstr2b_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id TEXT NOT NULL,
                    return_period TEXT NOT NULL,
                    supplier_gstin TEXT DEFAULT '',
                    supplier_name TEXT DEFAULT '',
                    invoice_number TEXT DEFAULT '',
                    invoice_date TEXT DEFAULT '',
                    invoice_type TEXT DEFAULT 'R',
                    taxable_value REAL DEFAULT 0,
                    igst REAL DEFAULT 0,
                    cgst REAL DEFAULT 0,
                    sgst REAL DEFAULT 0,
                    cess REAL DEFAULT 0,
                    invoice_total REAL DEFAULT 0,
                    itc_availability TEXT DEFAULT 'Yes',
                    source_file TEXT DEFAULT '',
                    imported_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_gstr2b_client_period
                    ON gstr2b_records(client_id, return_period);

                CREATE TABLE IF NOT EXISTS gst_return_status (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id TEXT NOT NULL,
                    financial_year TEXT NOT NULL,
                    return_period TEXT NOT NULL,       -- MMMYY or 'ANNUAL' for GSTR-9
                    return_type TEXT NOT NULL,         -- GSTR1, GSTR3B, GSTR2B_RECON, GSTR9
                    prep_status TEXT DEFAULT 'Not Prepared',
                    recon_status TEXT DEFAULT 'Pending',
                    approval_status TEXT DEFAULT 'Pending Approval',
                    portal_upload_status TEXT DEFAULT 'Not Uploaded',
                    filing_status TEXT DEFAULT 'Not Filed',
                    output_file TEXT DEFAULT '',
                    json_file TEXT DEFAULT '',
                    reference_no TEXT DEFAULT '',
                    approved_by TEXT DEFAULT '',
                    notes TEXT DEFAULT '',
                    updated_at TEXT NOT NULL,
                    UNIQUE(client_id, financial_year, return_period, return_type)
                );
                """
            )

    # --- Clients ---
    def upsert_client(self, client: Dict[str, Any]) -> None:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                """
                INSERT INTO clients (
                    client_id, client_name, gstin, email_address, whatsapp_number,
                    drive_folder_link, drive_folder_id, tally_company_name, status,
                    folder_path, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(client_id) DO UPDATE SET
                    client_name=excluded.client_name,
                    gstin=excluded.gstin,
                    email_address=excluded.email_address,
                    whatsapp_number=excluded.whatsapp_number,
                    drive_folder_link=excluded.drive_folder_link,
                    drive_folder_id=excluded.drive_folder_id,
                    tally_company_name=excluded.tally_company_name,
                    status=excluded.status,
                    folder_path=excluded.folder_path,
                    updated_at=excluded.updated_at
                """,
                (
                    client["client_id"],
                    client["client_name"],
                    client.get("gstin", ""),
                    client.get("email_address", ""),
                    client.get("whatsapp_number", ""),
                    client.get("drive_folder_link", ""),
                    client.get("drive_folder_id", ""),
                    client.get("tally_company_name", ""),
                    client.get("status", "Active"),
                    client.get("folder_path", ""),
                    now,
                ),
            )

    def get_clients(self, active_only: bool = False) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            if active_only:
                rows = conn.execute(
                    "SELECT * FROM clients WHERE LOWER(status) = 'active' ORDER BY client_id"
                ).fetchall()
            else:
                rows = conn.execute("SELECT * FROM clients ORDER BY client_id").fetchall()
            return [dict(r) for r in rows]

    def delete_client(self, client_id: str) -> None:
        with self.connect() as conn:
            conn.execute("DELETE FROM clients WHERE client_id = ?", (client_id,))

    # --- Source Records & Duplicate Checking ---
    def has_source_unique_id(self, source_unique_id: str) -> bool:
        with self.connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM source_records WHERE source_unique_id = ? AND status IN ('downloaded', 'duplicate')",
                (source_unique_id,),
            ).fetchone()
            return row is not None

    def find_document_by_hash(self, file_hash: str) -> Optional[Dict[str, Any]]:
        with self.connect() as conn:
            row = conn.execute(
                "SELECT * FROM documents WHERE file_hash = ? ORDER BY id ASC LIMIT 1",
                (file_hash,),
            ).fetchone()
            return dict(row) if row else None

    def find_documents_by_invoice(
        self, client_id: str, invoice_number: str
    ) -> List[Dict[str, Any]]:
        if not client_id or not invoice_number:
            return []
        norm = invoice_number.strip().upper()
        with self.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM documents WHERE client_id = ? AND UPPER(TRIM(invoice_number)) = ?",
                (client_id, norm),
            ).fetchall()
            return [dict(r) for r in rows]

    def record_source_event(
        self,
        source: str,
        source_unique_id: str,
        original_filename: str,
        status: str,
        source_message_id: str = "",
        source_attachment_id: str = "",
        source_location: str = "",
        source_date: str = "",
        file_hash: str = "",
        file_size: int = 0,
        error_message: str = "",
    ) -> None:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                """
                INSERT INTO source_records (
                    source, source_unique_id, source_message_id, source_attachment_id,
                    source_location, source_date, original_filename, file_hash,
                    file_size, status, error_message, processed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(source_unique_id) DO UPDATE SET
                    status=excluded.status,
                    file_hash=CASE WHEN excluded.file_hash != '' THEN excluded.file_hash ELSE source_records.file_hash END,
                    error_message=excluded.error_message,
                    processed_at=excluded.processed_at
                """,
                (
                    source,
                    source_unique_id,
                    source_message_id,
                    source_attachment_id,
                    source_location,
                    source_date,
                    original_filename,
                    file_hash,
                    file_size,
                    status,
                    error_message,
                    now,
                ),
            )

    def insert_document(self, doc: Dict[str, Any]) -> int:
        now = utc_now_iso()
        with self.connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO documents (
                    client_id, client_name, original_filename, saved_filename, saved_path,
                    source, source_unique_id, source_message_id, source_location, source_date,
                    file_hash, file_size, detected_category, detected_month, invoice_number,
                    document_date, confidence, needs_review, review_reason, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    doc.get("client_id"),
                    doc.get("client_name", "UNIDENTIFIED"),
                    doc["original_filename"],
                    doc["saved_filename"],
                    doc["saved_path"],
                    doc["source"],
                    doc["source_unique_id"],
                    doc.get("source_message_id", ""),
                    doc.get("source_location", ""),
                    doc.get("source_date", ""),
                    doc["file_hash"],
                    doc.get("file_size", 0),
                    doc["detected_category"],
                    doc["detected_month"],
                    doc.get("invoice_number", ""),
                    doc.get("document_date", ""),
                    doc.get("confidence", ""),
                    1 if doc.get("needs_review") else 0,
                    doc.get("review_reason", ""),
                    now,
                ),
            )
            return int(cur.lastrowid)

    def get_documents(self, limit: int = 500) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM documents ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
            return [dict(r) for r in rows]

    # --- Review Issues ---
    def insert_review_issue(self, issue: Dict[str, Any]) -> int:
        now = utc_now_iso()
        with self.connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO review_issues (
                    document_id, client_name, original_filename, source,
                    detected_category, detected_month, issue, reason,
                    review_status, invoice_number, saved_path, source_id, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    issue.get("document_id"),
                    issue.get("client_name", "UNIDENTIFIED"),
                    issue["original_filename"],
                    issue["source"],
                    issue.get("detected_category", ""),
                    issue.get("detected_month", ""),
                    issue["issue"],
                    issue["reason"],
                    issue.get("review_status", "Pending Review"),
                    issue.get("invoice_number", ""),
                    issue.get("saved_path", ""),
                    issue.get("source_id", ""),
                    now,
                ),
            )
            return int(cur.lastrowid)

    def get_review_issues(self, status_filter: Optional[str] = None) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            if status_filter:
                rows = conn.execute(
                    "SELECT * FROM review_issues WHERE review_status = ? ORDER BY id DESC",
                    (status_filter,),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM review_issues ORDER BY id DESC"
                ).fetchall()
            return [dict(r) for r in rows]

    def update_review_status(self, issue_id: int, new_status: str) -> None:
        resolved_at = utc_now_iso() if new_status.lower() in ("resolved", "ignored", "verified") else ""
        with self.connect() as conn:
            conn.execute(
                "UPDATE review_issues SET review_status = ?, resolved_at = ? WHERE id = ?",
                (new_status, resolved_at, issue_id),
            )

    # --- Sync Runs ---
    def start_sync_run(self, trigger_type: str = "manual") -> int:
        with self.connect() as conn:
            cur = conn.execute(
                "INSERT INTO sync_runs (started_at, trigger_type, status) VALUES (?, ?, 'running')",
                (utc_now_iso(), trigger_type),
            )
            return int(cur.lastrowid)

    def finish_sync_run(
        self,
        run_id: int,
        status: str,
        downloaded: int,
        duplicates: int,
        failed: int,
        review_count: int,
        summary: str = "",
        error_details: str = "",
    ) -> None:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                """
                UPDATE sync_runs SET
                    finished_at = ?, status = ?, downloaded_count = ?,
                    duplicate_count = ?, failed_count = ?, review_count = ?,
                    summary = ?, error_details = ?
                WHERE id = ?
                """,
                (now, status, downloaded, duplicates, failed, review_count, summary, error_details, run_id),
            )
            if status in ("success", "partial"):
                conn.execute(
                    """
                    INSERT INTO app_state (key, value, updated_at)
                    VALUES ('last_successful_sync', ?, ?)
                    ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at
                    """,
                    (now, now),
                )

    def get_recent_sync_runs(self, limit: int = 20) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM sync_runs ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
            return [dict(r) for r in rows]

    # --- Audit ---
    def log_audit(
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
        with self.connect() as conn:
            conn.execute(
                """
                INSERT INTO audit_events (
                    timestamp, event_type, source, client_id, filename,
                    source_id, destination_path, status, details
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    utc_now_iso(),
                    event_type,
                    source,
                    client_id,
                    filename,
                    source_id,
                    destination_path,
                    status,
                    details,
                ),
            )

    def get_audit_events(self, limit: int = 200) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM audit_events ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
            return [dict(r) for r in rows]

    # --- State & Dashboard Stats ---
    def get_state(self, key: str, default: str = "") -> str:
        with self.connect() as conn:
            row = conn.execute("SELECT value FROM app_state WHERE key = ?", (key,)).fetchone()
            return row["value"] if row else default

    def set_state(self, key: str, value: str) -> None:
        with self.connect() as conn:
            conn.execute(
                """
                INSERT INTO app_state (key, value, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at
                """,
                (key, value, utc_now_iso()),
            )

    def get_dashboard_stats(self) -> Dict[str, Any]:
        with self.connect() as conn:
            downloaded = conn.execute("SELECT COUNT(*) FROM documents").fetchone()[0]
            failed = conn.execute(
                "SELECT COUNT(*) FROM source_records WHERE status = 'failed'"
            ).fetchone()[0]
            duplicates = conn.execute(
                "SELECT COUNT(*) FROM source_records WHERE status = 'duplicate'"
            ).fetchone()[0]
            review_pending = conn.execute(
                "SELECT COUNT(*) FROM review_issues WHERE review_status = 'Pending Review'"
            ).fetchone()[0]
            active_clients = conn.execute(
                "SELECT COUNT(*) FROM clients WHERE LOWER(status) = 'active'"
            ).fetchone()[0]
            unidentified = conn.execute(
                "SELECT COUNT(*) FROM documents WHERE client_id IS NULL OR client_id = ''"
            ).fetchone()[0]
            last_sync_row = conn.execute(
                "SELECT value FROM app_state WHERE key = 'last_successful_sync'"
            ).fetchone()
            last_sync = last_sync_row["value"] if last_sync_row else "Never"

            return {
                "downloaded_count": downloaded,
                "failed_count": failed,
                "duplicate_count": duplicates,
                "review_count": review_pending,
                "active_clients": active_clients,
                "unidentified_count": unidentified,
                "last_successful_sync": last_sync,
            }

    # =========================================================================
    # PHASE 2 DATA ACCESS METHODS (ALWAYS SCOPED BY client_id!)
    # =========================================================================
    def get_documents_for_client(
        self, client_id: str, return_period: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            if return_period and return_period.upper() != "ALL":
                rows = conn.execute(
                    "SELECT * FROM documents WHERE client_id = ? AND UPPER(detected_month) = ? ORDER BY id ASC",
                    (client_id, return_period.upper()),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM documents WHERE client_id = ? ORDER BY id ASC",
                    (client_id,),
                ).fetchall()
            return [dict(r) for r in rows]

    def upsert_extracted_record(self, rec: Dict[str, Any]) -> int:
        now = utc_now_iso()
        with self.connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO extracted_records (
                    client_id, document_id, return_period, financial_year, record_type,
                    doc_subtype, document_name, party_name, party_gstin, invoice_number,
                    invoice_date, place_of_supply, nature_of_supply, expense_category,
                    asset_description, hsn_sac, tax_rate, taxable_value, cgst, sgst,
                    igst, cess, invoice_total, reverse_charge, itc_status,
                    extraction_confidence, notes, extracted_at,
                    orig_inv_no, orig_inv_date, uqc, qty, sbpcode, sbnum, sbdt
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(client_id, document_id, record_type) DO UPDATE SET
                    return_period=excluded.return_period,
                    financial_year=excluded.financial_year,
                    doc_subtype=excluded.doc_subtype,
                    document_name=excluded.document_name,
                    party_name=excluded.party_name,
                    party_gstin=excluded.party_gstin,
                    invoice_number=excluded.invoice_number,
                    invoice_date=excluded.invoice_date,
                    place_of_supply=excluded.place_of_supply,
                    nature_of_supply=excluded.nature_of_supply,
                    expense_category=excluded.expense_category,
                    asset_description=excluded.asset_description,
                    hsn_sac=excluded.hsn_sac,
                    tax_rate=excluded.tax_rate,
                    taxable_value=excluded.taxable_value,
                    cgst=excluded.cgst,
                    sgst=excluded.sgst,
                    igst=excluded.igst,
                    cess=excluded.cess,
                    invoice_total=excluded.invoice_total,
                    reverse_charge=excluded.reverse_charge,
                    itc_status=excluded.itc_status,
                    extraction_confidence=excluded.extraction_confidence,
                    notes=excluded.notes,
                    extracted_at=excluded.extracted_at,
                    orig_inv_no=CASE WHEN excluded.orig_inv_no != '' THEN excluded.orig_inv_no ELSE extracted_records.orig_inv_no END,
                    orig_inv_date=CASE WHEN excluded.orig_inv_date != '' THEN excluded.orig_inv_date ELSE extracted_records.orig_inv_date END,
                    uqc=CASE WHEN excluded.uqc != '' THEN excluded.uqc ELSE extracted_records.uqc END,
                    qty=COALESCE(excluded.qty, extracted_records.qty),
                    sbpcode=CASE WHEN excluded.sbpcode != '' THEN excluded.sbpcode ELSE extracted_records.sbpcode END,
                    sbnum=CASE WHEN excluded.sbnum != '' THEN excluded.sbnum ELSE extracted_records.sbnum END,
                    sbdt=CASE WHEN excluded.sbdt != '' THEN excluded.sbdt ELSE extracted_records.sbdt END
                """,
                (
                    rec["client_id"],
                    rec.get("document_id"),
                    rec["return_period"],
                    rec["financial_year"],
                    rec["record_type"],
                    rec.get("doc_subtype", "INVOICE"),
                    rec.get("document_name", ""),
                    rec.get("party_name", ""),
                    rec.get("party_gstin", ""),
                    rec.get("invoice_number", ""),
                    rec.get("invoice_date", ""),
                    rec.get("place_of_supply", ""),
                    rec.get("nature_of_supply", ""),
                    rec.get("expense_category", ""),
                    rec.get("asset_description", ""),
                    rec.get("hsn_sac", ""),
                    rec.get("tax_rate"),
                    rec.get("taxable_value"),
                    rec.get("cgst"),
                    rec.get("sgst"),
                    rec.get("igst"),
                    rec.get("cess"),
                    rec.get("invoice_total"),
                    rec.get("reverse_charge", "N"),
                    rec.get("itc_status", "Pending Review"),
                    rec.get("extraction_confidence", "LOW"),
                    rec.get("notes", ""),
                    now,
                    rec.get("orig_inv_no", ""),
                    rec.get("orig_inv_date", ""),
                    rec.get("uqc", ""),
                    rec.get("qty"),
                    rec.get("sbpcode", ""),
                    rec.get("sbnum", ""),
                    rec.get("sbdt", ""),
                ),
            )
            return int(cur.lastrowid)

    def get_extracted_records(
        self,
        client_id: str,
        return_period: Optional[str] = None,
        financial_year: Optional[str] = None,
        record_type: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        query = "SELECT * FROM extracted_records WHERE client_id = ?"
        params: List[Any] = [client_id]
        if return_period and return_period.upper() not in ("ALL", "ANNUAL"):
            query += " AND UPPER(return_period) = ?"
            params.append(return_period.upper())
        if financial_year and financial_year.upper() != "ALL":
            query += " AND financial_year = ?"
            params.append(financial_year)
        if record_type and record_type.upper() != "ALL":
            query += " AND UPPER(record_type) = ?"
            params.append(record_type.upper())
        query += " ORDER BY record_type, invoice_date, invoice_number, id"
        with self.connect() as conn:
            return [dict(r) for r in conn.execute(query, params).fetchall()]

    def replace_bank_transactions_for_doc(
        self, client_id: str, document_id: int, return_period: str, txns: List[Dict[str, Any]], source_filename: str
    ) -> int:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                "DELETE FROM bank_transactions WHERE client_id = ? AND document_id = ?",
                (client_id, document_id),
            )
            for t in txns:
                conn.execute(
                    """
                    INSERT INTO bank_transactions (
                        client_id, document_id, return_period, txn_date, description,
                        debit, credit, balance, source_filename, extracted_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        client_id,
                        document_id,
                        return_period,
                        t.get("txn_date", ""),
                        t.get("description", ""),
                        t.get("debit"),
                        t.get("credit"),
                        t.get("balance"),
                        source_filename,
                        now,
                    ),
                )
            return len(txns)

    def get_bank_transactions(self, client_id: str, return_period: Optional[str] = None) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            if return_period and return_period.upper() != "ALL":
                rows = conn.execute(
                    "SELECT * FROM bank_transactions WHERE client_id = ? AND UPPER(return_period) = ? ORDER BY id ASC",
                    (client_id, return_period.upper()),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM bank_transactions WHERE client_id = ? ORDER BY id ASC",
                    (client_id,),
                ).fetchall()
            return [dict(r) for r in rows]

    def replace_gst_validation_issues(
        self, client_id: str, return_period: str, issues: List[Dict[str, Any]]
    ) -> None:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                "DELETE FROM gst_validation_issues WHERE client_id = ? AND UPPER(return_period) = ?",
                (client_id, return_period.upper()),
            )
            for iss in issues:
                conn.execute(
                    """
                    INSERT INTO gst_validation_issues (
                        client_id, client_name, financial_year, return_period,
                        document_id, extracted_record_id, document_name, invoice_number,
                        detected_issue, reason, suggested_action, approval_status,
                        severity, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        client_id,
                        iss["client_name"],
                        iss["financial_year"],
                        return_period.upper(),
                        iss.get("document_id"),
                        iss.get("extracted_record_id"),
                        iss.get("document_name", ""),
                        iss.get("invoice_number", ""),
                        iss["detected_issue"],
                        iss["reason"],
                        iss.get("suggested_action", ""),
                        iss.get("approval_status", "Pending CA Review"),
                        iss.get("severity", "WARNING"),
                        now,
                    ),
                )

    def get_gst_validation_issues(
        self, client_id: Optional[str] = None, return_period: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        query = "SELECT * FROM gst_validation_issues WHERE 1=1"
        params: List[Any] = []
        if client_id and client_id.upper() != "ALL":
            query += " AND client_id = ?"
            params.append(client_id)
        if return_period and return_period.upper() != "ALL":
            query += " AND UPPER(return_period) = ?"
            params.append(return_period.upper())
        query += " ORDER BY id DESC"
        with self.connect() as conn:
            return [dict(r) for r in conn.execute(query, params).fetchall()]

    def update_gst_issue_approval(self, issue_id: int, new_status: str) -> None:
        with self.connect() as conn:
            conn.execute(
                "UPDATE gst_validation_issues SET approval_status = ? WHERE id = ?",
                (new_status, issue_id),
            )

    def replace_gstr2b_records(
        self, client_id: str, return_period: str, rows: List[Dict[str, Any]], source_file: str
    ) -> int:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                "DELETE FROM gstr2b_records WHERE client_id = ? AND UPPER(return_period) = ?",
                (client_id, return_period.upper()),
            )
            for r in rows:
                conn.execute(
                    """
                    INSERT INTO gstr2b_records (
                        client_id, return_period, supplier_gstin, supplier_name,
                        invoice_number, invoice_date, invoice_type, taxable_value,
                        igst, cgst, sgst, cess, invoice_total, itc_availability,
                        source_file, imported_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        client_id,
                        return_period.upper(),
                        r.get("supplier_gstin", ""),
                        r.get("supplier_name", ""),
                        r.get("invoice_number", ""),
                        r.get("invoice_date", ""),
                        r.get("invoice_type", "R"),
                        float(r.get("taxable_value") or 0),
                        float(r.get("igst") or 0),
                        float(r.get("cgst") or 0),
                        float(r.get("sgst") or 0),
                        float(r.get("cess") or 0),
                        float(r.get("invoice_total") or 0),
                        r.get("itc_availability", "Yes"),
                        source_file,
                        now,
                    ),
                )
            return len(rows)

    def get_gstr2b_records(self, client_id: str, return_period: str) -> List[Dict[str, Any]]:
        with self.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM gstr2b_records WHERE client_id = ? AND UPPER(return_period) = ? ORDER BY supplier_gstin, invoice_number",
                (client_id, return_period.upper()),
            ).fetchall()
            return [dict(r) for r in rows]

    def upsert_gst_return_status(self, row: Dict[str, Any]) -> None:
        now = utc_now_iso()
        with self.connect() as conn:
            conn.execute(
                """
                INSERT INTO gst_return_status (
                    client_id, financial_year, return_period, return_type,
                    prep_status, recon_status, approval_status, portal_upload_status,
                    filing_status, output_file, json_file, reference_no,
                    approved_by, notes, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(client_id, financial_year, return_period, return_type) DO UPDATE SET
                    prep_status=excluded.prep_status,
                    recon_status=excluded.recon_status,
                    approval_status=excluded.approval_status,
                    portal_upload_status=excluded.portal_upload_status,
                    filing_status=excluded.filing_status,
                    output_file=CASE WHEN excluded.output_file != '' THEN excluded.output_file ELSE gst_return_status.output_file END,
                    json_file=CASE WHEN excluded.json_file != '' THEN excluded.json_file ELSE gst_return_status.json_file END,
                    reference_no=CASE WHEN excluded.reference_no != '' THEN excluded.reference_no ELSE gst_return_status.reference_no END,
                    approved_by=CASE WHEN excluded.approved_by != '' THEN excluded.approved_by ELSE gst_return_status.approved_by END,
                    notes=excluded.notes,
                    updated_at=excluded.updated_at
                """,
                (
                    row["client_id"],
                    row["financial_year"],
                    row["return_period"].upper(),
                    row["return_type"].upper(),
                    row.get("prep_status", "Not Prepared"),
                    row.get("recon_status", "Pending"),
                    row.get("approval_status", "Pending Approval"),
                    row.get("portal_upload_status", "Not Uploaded"),
                    row.get("filing_status", "Not Filed"),
                    row.get("output_file", ""),
                    row.get("json_file", ""),
                    row.get("reference_no", ""),
                    row.get("approved_by", ""),
                    row.get("notes", ""),
                    now,
                ),
            )

    def get_gst_return_statuses(
        self, client_id: Optional[str] = None, financial_year: Optional[str] = None, return_period: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        query = "SELECT * FROM gst_return_status WHERE 1=1"
        params: List[Any] = []
        if client_id and client_id.upper() != "ALL":
            query += " AND client_id = ?"
            params.append(client_id)
        if financial_year and financial_year.upper() != "ALL":
            query += " AND financial_year = ?"
            params.append(financial_year)
        if return_period and return_period.upper() != "ALL":
            query += " AND UPPER(return_period) = ?"
            params.append(return_period.upper())
        query += " ORDER BY client_id, return_period, return_type"
        with self.connect() as conn:
            return [dict(r) for r in conn.execute(query, params).fetchall()]

    def get_client_month_summary(self, client_id: str, return_period: str) -> Dict[str, Any]:
        """KPI summary strictly scoped to one client & return period (never mixes clients)."""
        with self.connect() as conn:
            docs_total = conn.execute(
                "SELECT COUNT(*) FROM documents WHERE client_id = ? AND UPPER(detected_month) = ?",
                (client_id, return_period.upper()),
            ).fetchone()[0]
            docs_review = conn.execute(
                "SELECT COUNT(*) FROM documents WHERE client_id = ? AND UPPER(detected_month) = ? AND needs_review = 1",
                (client_id, return_period.upper()),
            ).fetchone()[0]
            sales = conn.execute(
                "SELECT COALESCE(SUM(invoice_total), 0), COALESCE(SUM(taxable_value), 0) FROM extracted_records WHERE client_id = ? AND UPPER(return_period) = ? AND record_type = 'SALES'",
                (client_id, return_period.upper()),
            ).fetchone()
            purchase = conn.execute(
                "SELECT COALESCE(SUM(invoice_total), 0), COALESCE(SUM(taxable_value), 0) FROM extracted_records WHERE client_id = ? AND UPPER(return_period) = ? AND record_type = 'PURCHASE'",
                (client_id, return_period.upper()),
            ).fetchone()
            expenses = conn.execute(
                "SELECT COALESCE(SUM(invoice_total), 0) FROM extracted_records WHERE client_id = ? AND UPPER(return_period) = ? AND record_type = 'EXPENSE'",
                (client_id, return_period.upper()),
            ).fetchone()[0]
            gst_issues = conn.execute(
                "SELECT COUNT(*) FROM gst_validation_issues WHERE client_id = ? AND UPPER(return_period) = ? AND approval_status = 'Pending CA Review'",
                (client_id, return_period.upper()),
            ).fetchone()[0]
            has_2b = conn.execute(
                "SELECT COUNT(*) FROM gstr2b_records WHERE client_id = ? AND UPPER(return_period) = ?",
                (client_id, return_period.upper()),
            ).fetchone()[0]
            return {
                "docs_received": docs_total,
                "docs_classified": max(0, docs_total - docs_review),
                "docs_review": docs_review,
                "monthly_sales_total": round(float(sales[0] or 0), 2),
                "monthly_sales_taxable": round(float(sales[1] or 0), 2),
                "monthly_purchase_total": round(float(purchase[0] or 0), 2),
                "monthly_purchase_taxable": round(float(purchase[1] or 0), 2),
                "monthly_expenses_total": round(float(expenses or 0), 2),
                "pending_gst_issues": gst_issues,
                "gstr2b_rows": has_2b,
            }
