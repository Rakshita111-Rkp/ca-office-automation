"""Safe, versioned, reversible SQLite database migrations with automatic backup & rollback.

Guarantees:
- Creates a timestamped SQLite backup BEFORE applying any new migration.
- Verifies backup integrity (non-empty valid SQLite file) before migrating.
- Preserves 100% of existing Phase 1 & Phase 2 tables and rows.
- Supports clean rollback of the latest migration version for recovery/testing.
"""

from __future__ import annotations

import shutil
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Callable, List, Optional, Tuple

MigrationFn = Callable[[sqlite3.Connection], None]


def _backup_db_before_migration(db_path: Path, backups_dir: Path, target_version: int) -> Path:
    backups_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = backups_dir / f"pre_migration_v{target_version}_{stamp}.db"
    counter = 1
    while backup_path.exists():
        backup_path = backups_dir / f"pre_migration_v{target_version}_{stamp}_{counter}.db"
        counter += 1

    if db_path.exists() and db_path.stat().st_size > 0:
        # Use SQLite online backup API so WAL state is cleanly captured
        src = sqlite3.connect(str(db_path), timeout=30)
        dst = sqlite3.connect(str(backup_path), timeout=30)
        try:
            src.backup(dst)
        finally:
            dst.close()
            src.close()
        # Verify backup integrity
        chk = sqlite3.connect(str(backup_path))
        try:
            res = chk.execute("PRAGMA integrity_check;").fetchone()
            if not res or res[0] != "ok":
                raise RuntimeError(f"Pre-migration backup integrity check failed: {res}")
        finally:
            chk.close()
    return backup_path


# ---------------------------------------------------------------------------
# Migration V1: Phase 3 (TallyPrime Integration) + Phase 4 (Bank Automation)
# ---------------------------------------------------------------------------
def _up_v1_phase3_4(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
        -- TallyPrime connection configuration (per client or global 'DEFAULT')
        CREATE TABLE IF NOT EXISTS tally_connections (
            scope_id TEXT PRIMARY KEY,              -- 'DEFAULT' or client_id
            host TEXT NOT NULL DEFAULT '127.0.0.1',
            port INTEGER NOT NULL DEFAULT 9000,
            timeout_seconds INTEGER NOT NULL DEFAULT 15,
            install_path TEXT DEFAULT '',
            tally_company_name TEXT DEFAULT '',
            tally_company_guid TEXT DEFAULT '',
            financial_year TEXT DEFAULT '',
            verified_at TEXT DEFAULT '',
            updated_at TEXT NOT NULL
        );

        -- Client-specific approved ledger mappings (NEVER invents ledger names)
        CREATE TABLE IF NOT EXISTS ledger_mappings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            mapping_key TEXT NOT NULL,              -- e.g., SALES_DEFAULT, PURCHASE_DEFAULT, CGST_OUTPUT, BANK_CHARGES
            ledger_name TEXT NOT NULL,              -- Exact ledger name in client's Tally company
            ledger_group TEXT DEFAULT '',           -- e.g., Sales Accounts, Bank Accounts, Duties & Taxes
            tax_type TEXT DEFAULT '',               -- CGST / SGST / IGST / CESS / ''
            verified_in_tally INTEGER DEFAULT 0,
            updated_at TEXT NOT NULL,
            UNIQUE(client_id, mapping_key)
        );
        CREATE INDEX IF NOT EXISTS idx_ledger_map_client ON ledger_mappings(client_id);

        -- Proposed Tally vouchers (Phase 2 invoices + Phase 4 bank entries)
        CREATE TABLE IF NOT EXISTS tally_vouchers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            voucher_uid TEXT NOT NULL UNIQUE,       -- Deterministic dedupe key preventing double import
            client_id TEXT NOT NULL,
            financial_year TEXT NOT NULL,
            return_period TEXT NOT NULL,            -- MMMYY
            source_type TEXT NOT NULL,              -- EXTRACTED / BANK / MANUAL
            source_ref_id TEXT DEFAULT '',          -- extracted_records.id or bank_entries.id
            voucher_type TEXT NOT NULL,             -- Sales, Purchase, Payment, Receipt, Contra, Journal, Debit Note, Credit Note
            voucher_number TEXT DEFAULT '',
            voucher_date TEXT NOT NULL,             -- DD-MM-YYYY
            party_ledger TEXT DEFAULT '',
            amount REAL NOT NULL DEFAULT 0,
            narration TEXT DEFAULT '',
            lines_json TEXT NOT NULL,               -- JSON array of {ledger, is_deemed_positive, amount}
            xml_payload TEXT DEFAULT '',
            validation_status TEXT DEFAULT 'Pending', -- Valid / Failed
            validation_errors TEXT DEFAULT '',
            approval_status TEXT DEFAULT 'Pending Approval', -- Pending Approval / Approved / Rejected
            approved_by TEXT DEFAULT '',
            approved_at TEXT DEFAULT '',
            import_status TEXT DEFAULT 'Not Imported', -- Not Imported / Imported / Failed / Retry Pending
            tally_company TEXT DEFAULT '',
            tally_last_vch_id TEXT DEFAULT '',
            error_message TEXT DEFAULT '',
            attempt_count INTEGER DEFAULT 0,
            imported_at TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );
        CREATE INDEX IF NOT EXISTS idx_tv_client_period ON tally_vouchers(client_id, return_period);
        CREATE INDEX IF NOT EXISTS idx_tv_status ON tally_vouchers(import_status, approval_status);

        -- Immutable history of every Tally import attempt (supports audit & retry tracking)
        CREATE TABLE IF NOT EXISTS tally_import_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            voucher_id INTEGER NOT NULL,
            client_id TEXT NOT NULL,
            tally_company TEXT NOT NULL,
            voucher_number TEXT DEFAULT '',
            voucher_date TEXT DEFAULT '',
            voucher_type TEXT DEFAULT '',
            amount REAL DEFAULT 0,
            attempt_no INTEGER NOT NULL,
            import_status TEXT NOT NULL,            -- Success / Failed / Blocked
            tally_response TEXT DEFAULT '',
            error_details TEXT DEFAULT '',
            approved_by TEXT DEFAULT '',
            attempted_at TEXT NOT NULL,
            FOREIGN KEY (voucher_id) REFERENCES tally_vouchers(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_tih_client ON tally_import_history(client_id, import_status);

        -- Multi-account bank registry per client (masked account number ONLY!)
        CREATE TABLE IF NOT EXISTS bank_accounts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            account_label TEXT NOT NULL,            -- e.g., HDFC Current A/c
            bank_name TEXT NOT NULL,
            account_number_masked TEXT NOT NULL,    -- e.g., XXXXXXXX1234
            account_last4 TEXT DEFAULT '',
            ifsc TEXT DEFAULT '',
            tally_bank_ledger TEXT DEFAULT '',
            status TEXT DEFAULT 'Active',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            UNIQUE(client_id, bank_name, account_last4)
        );
        CREATE INDEX IF NOT EXISTS idx_ba_client ON bank_accounts(client_id);

        -- Bank statement headers (supports Excel, CSV, digital PDF, scanned PDF)
        CREATE TABLE IF NOT EXISTS bank_statements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            bank_account_id INTEGER,
            return_period TEXT NOT NULL,            -- e.g. H1_FY2026-27 or DEC26
            source_filename TEXT NOT NULL,
            saved_path TEXT DEFAULT '',
            file_hash TEXT NOT NULL,
            file_format TEXT NOT NULL,              -- XLSX / CSV / PDF / SCANNED_PDF
            statement_period TEXT DEFAULT '',
            opening_balance REAL,
            closing_balance REAL,
            total_debits REAL DEFAULT 0,
            total_credits REAL DEFAULT 0,
            calculated_closing REAL,
            is_balanced INTEGER,                    -- 1=balanced, 0=mismatch, NULL=missing op/cl
            unreadable_pages TEXT DEFAULT '',
            validation_notes TEXT DEFAULT '',
            recon_status TEXT DEFAULT 'Pending',
            imported_at TEXT NOT NULL,
            FOREIGN KEY (bank_account_id) REFERENCES bank_accounts(id) ON DELETE SET NULL
        );
        CREATE INDEX IF NOT EXISTS idx_bs_client ON bank_statements(client_id);

        -- Bank transaction entries (Phase 4 full 9-field schema + classification + reconciliation)
        CREATE TABLE IF NOT EXISTS bank_entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            statement_id INTEGER NOT NULL,
            client_id TEXT NOT NULL,
            bank_account_id INTEGER,
            dedupe_key TEXT NOT NULL,               -- Prevents duplicate txns across overlapping statements
            txn_date TEXT DEFAULT '',               -- DD-MM-YYYY
            value_date TEXT DEFAULT '',             -- DD-MM-YYYY
            description TEXT NOT NULL,              -- Preserved verbatim!
            reference_no TEXT DEFAULT '',
            cheque_no TEXT DEFAULT '',
            debit REAL,
            credit REAL,
            running_balance REAL,
            account_identifier TEXT DEFAULT '',     -- Masked account id
            category TEXT DEFAULT 'Other / Unclassified',
            category_confidence TEXT DEFAULT 'LOW',
            needs_confirmation INTEGER DEFAULT 1,
            counterparty_ledger TEXT DEFAULT '',
            recon_status TEXT DEFAULT 'Unmatched',  -- Matched / Unmatched / Amount Mismatch / Date Mismatch / Possible Duplicate / Unidentified / Reconciled (Manual)
            matched_source_type TEXT DEFAULT '',    -- EXTRACTED / TALLY / MANUAL
            matched_ref_id TEXT DEFAULT '',
            recon_notes TEXT DEFAULT '',
            tally_voucher_id INTEGER,
            created_at TEXT NOT NULL,
            FOREIGN KEY (statement_id) REFERENCES bank_statements(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_be_client_stmt ON bank_entries(client_id, statement_id);
        CREATE INDEX IF NOT EXISTS idx_be_dedupe ON bank_entries(client_id, dedupe_key);
        """
    )


def _down_v1_phase3_4(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
        DROP TABLE IF EXISTS bank_entries;
        DROP TABLE IF EXISTS bank_statements;
        DROP TABLE IF EXISTS bank_accounts;
        DROP TABLE IF EXISTS tally_import_history;
        DROP TABLE IF EXISTS tally_vouchers;
        DROP TABLE IF EXISTS ledger_mappings;
        DROP TABLE IF EXISTS tally_connections;
        """
    )


# ---------------------------------------------------------------------------
# Migration V2: Additive Phase 2 pilot fields + CA correction audit trail
# ---------------------------------------------------------------------------
_V2_EXTRACTED_COLUMNS = [
    ("orig_inv_no", "TEXT DEFAULT ''"),
    ("orig_inv_date", "TEXT DEFAULT ''"),
    ("uqc", "TEXT DEFAULT ''"),
    ("qty", "REAL"),
    ("sbpcode", "TEXT DEFAULT ''"),
    ("sbnum", "TEXT DEFAULT ''"),
    ("sbdt", "TEXT DEFAULT ''"),
]


def _up_v2_phase2_pilot_fields(conn: sqlite3.Connection) -> None:
    existing_cols = {
        r[1] for r in conn.execute("PRAGMA table_info(extracted_records)").fetchall()
    }
    for col_name, col_def in _V2_EXTRACTED_COLUMNS:
        if col_name not in existing_cols:
            conn.execute(f"ALTER TABLE extracted_records ADD COLUMN {col_name} {col_def};")

    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS ca_correction_audit (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            extracted_record_id INTEGER NOT NULL,
            field_name TEXT NOT NULL,
            old_value TEXT DEFAULT '',
            new_value TEXT DEFAULT '',
            corrected_by TEXT DEFAULT '',
            corrected_at TEXT NOT NULL,
            source_excel TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            FOREIGN KEY (extracted_record_id) REFERENCES extracted_records(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_ca_corr_client ON ca_correction_audit(client_id, extracted_record_id);
        """
    )


def _down_v2_phase2_pilot_fields(conn: sqlite3.Connection) -> None:
    # SQLite keeps added columns safely nullable/defaulted for full backward compatibility;
    # drop only the new audit table on rollback.
    conn.execute("DROP TABLE IF EXISTS ca_correction_audit;")


# ---------------------------------------------------------------------------
# Migration V3: Expected-documents checklist per client (Block 1 Dashboard)
# ---------------------------------------------------------------------------
def _up_v3_expected_documents(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS expected_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            category_code TEXT NOT NULL,          -- e.g. 01_SALES, 02_PURCHASE, 05_BANK_STATEMENTS
            label TEXT NOT NULL,
            expected_monthly INTEGER DEFAULT 1,   -- 1=expected every month, 0=optional
            updated_at TEXT NOT NULL,
            UNIQUE(client_id, category_code)
        );
        """
    )


def _down_v3_expected_documents(conn: sqlite3.Connection) -> None:
    conn.execute("DROP TABLE IF EXISTS expected_documents;")


MIGRATIONS: List[Tuple[int, str, MigrationFn, MigrationFn]] = [
    (1, "phase3_tally_and_phase4_bank_automation", _up_v1_phase3_4, _down_v1_phase3_4),
    (2, "pilot_phase2_missing_fields_and_correction_audit", _up_v2_phase2_pilot_fields, _down_v2_phase2_pilot_fields),
    (3, "block1_expected_documents_checklist", _up_v3_expected_documents, _down_v3_expected_documents),
]


def _ensure_migrations_table(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS schema_migrations (
            version INTEGER PRIMARY KEY,
            name TEXT NOT NULL,
            applied_at TEXT NOT NULL,
            backup_file TEXT DEFAULT ''
        );
        """
    )


def get_current_schema_version(db_path: Path) -> int:
    if not db_path.exists():
        return 0
    conn = sqlite3.connect(str(db_path))
    try:
        _ensure_migrations_table(conn)
        row = conn.execute("SELECT COALESCE(MAX(version), 0) FROM schema_migrations").fetchone()
        return int(row[0] or 0)
    finally:
        conn.close()


def apply_migrations(db_path: Path, backups_dir: Path) -> List[dict]:
    """Apply all pending migrations safely with pre-migration backup & atomic transaction."""
    db_path.parent.mkdir(parents=True, exist_ok=True)
    applied: List[dict] = []

    conn = sqlite3.connect(str(db_path), timeout=30)
    try:
        _ensure_migrations_table(conn)
        existing_versions = {
            int(r[0]) for r in conn.execute("SELECT version FROM schema_migrations").fetchall()
        }
        conn.close()
    except Exception:
        conn.close()
        raise

    for version, name, up_fn, _down_fn in MIGRATIONS:
        if version in existing_versions:
            continue
        backup_path = _backup_db_before_migration(db_path, backups_dir, version)
        conn = sqlite3.connect(str(db_path), timeout=30)
        try:
            conn.execute("PRAGMA foreign_keys=ON;")
            conn.execute("BEGIN")
            up_fn(conn)
            conn.execute(
                "INSERT INTO schema_migrations (version, name, applied_at, backup_file) VALUES (?, ?, ?, ?)",
                (version, name, datetime.now().astimezone().isoformat(timespec="seconds"), str(backup_path)),
            )
            conn.commit()
            applied.append({"version": version, "name": name, "backup_file": str(backup_path)})
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    return applied


def rollback_last_migration(db_path: Path) -> Optional[dict]:
    """Revert the most recently applied migration cleanly."""
    conn = sqlite3.connect(str(db_path), timeout=30)
    try:
        _ensure_migrations_table(conn)
        row = conn.execute(
            "SELECT version, name, backup_file FROM schema_migrations ORDER BY version DESC LIMIT 1"
        ).fetchone()
        if not row:
            return None
        ver, name, backup_file = int(row[0]), str(row[1]), str(row[2] or "")
        spec = next((m for m in MIGRATIONS if m[0] == ver), None)
        if not spec:
            raise ValueError(f"No rollback handler registered for migration v{ver} ({name}).")
        conn.execute("BEGIN")
        spec[3](conn)
        conn.execute("DELETE FROM schema_migrations WHERE version = ?", (ver,))
        conn.commit()
        return {"version": ver, "name": name, "backup_file": backup_file}
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def restore_database_from_backup(backup_db_path: Path, target_db_path: Path) -> None:
    """Safely restore a SQLite database copy after checking integrity first."""
    if not backup_db_path.exists():
        raise FileNotFoundError(f"Backup file not found: {backup_db_path}")
    chk = sqlite3.connect(str(backup_db_path))
    try:
        res = chk.execute("PRAGMA integrity_check;").fetchone()
        if not res or res[0] != "ok":
            raise RuntimeError(f"Backup file failed integrity check: {res}")
    finally:
        chk.close()
    target_db_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(backup_db_path, target_db_path)
