"""Phase 3 TallyPrime workflow manager: mappings, 11-point validation, previews, approval gate, import, error reports, retry."""

from __future__ import annotations

import hashlib
import json
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .audit_backup import AuditLogger
from .config import AppPaths
from .database import Database, utc_now_iso
from .folder_manager import sanitize_folder_name
from .gst_utils import mmmyy_to_fy, round2, to_ddmmyyyy, validate_gstin
from .tally_client import (
    build_voucher_import_xml,
    detect_tally_installation,
    fetch_company_ledgers,
    list_open_companies,
    send_voucher_to_tally,
    verify_company_open,
)

# Standard configurable ledger mapping keys (user provides REAL Tally ledger names — zero fake defaults!)
LEDGER_MAPPING_KEYS: List[Tuple[str, str, str]] = [
    ("SALES_DEFAULT", "Sales Accounts", ""),
    ("PURCHASE_DEFAULT", "Purchase Accounts", ""),
    ("FIXED_ASSET_DEFAULT", "Fixed Assets", ""),
    ("CGST_OUTPUT", "Duties & Taxes", "CGST"),
    ("SGST_OUTPUT", "Duties & Taxes", "SGST"),
    ("IGST_OUTPUT", "Duties & Taxes", "IGST"),
    ("CGST_INPUT", "Duties & Taxes", "CGST"),
    ("SGST_INPUT", "Duties & Taxes", "SGST"),
    ("IGST_INPUT", "Duties & Taxes", "IGST"),
    ("CESS_OUTPUT", "Duties & Taxes", "CESS"),
    ("CESS_INPUT", "Duties & Taxes", "CESS"),
    ("ROUND_OFF", "Indirect Expenses", ""),
    ("BANK_CHARGES", "Indirect Expenses", ""),
    ("INTEREST_INCOME", "Indirect Incomes", ""),
    ("SALARY_EXPENSE", "Indirect Expenses", ""),
    ("RENT_EXPENSE", "Indirect Expenses", ""),
    ("ELECTRICITY_EXPENSE", "Indirect Expenses", ""),
    ("TAX_PAYMENT", "Duties & Taxes", ""),
    ("CASH_LEDGER", "Cash-in-Hand", ""),
]


def _make_voucher_uid(client_id: str, source_type: str, source_ref: str, voucher_type: str, voucher_no: str, vdate: str, amount: float) -> str:
    seed = f"{client_id.upper()}|{source_type}|{source_ref}|{voucher_type}|{voucher_no}|{vdate}|{amount:.2f}"
    return "CAOA_" + hashlib.sha256(seed.encode("utf-8")).hexdigest()[:24].upper()


def _date_in_fy(ddmmyyyy: str, fy_label: str) -> Optional[bool]:
    if not ddmmyyyy or not fy_label:
        return None
    try:
        dt = datetime.strptime(ddmmyyyy, "%d-%m-%Y")
        import re
        m = re.search(r"(20\d{2})", fy_label)
        if not m:
            return None
        start_yr = int(m.group(1))
        start = datetime(start_yr, 4, 1)
        end = datetime(start_yr + 1, 3, 31, 23, 59, 59)
        return start <= dt <= end
    except Exception:
        return None


def _style_excel(ws, headers: List[str], num_cols: List[int]) -> None:
    hdr_fill = PatternFill("solid", fgColor="1B4F72")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ci in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=ci)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 26
    for ri in range(2, ws.max_row + 1):
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=ri, column=ci)
            c.border = border
            if ci in num_cols and isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(vertical="center", wrap_text=True)
    for ci in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = max(14, min(42, len(headers[ci - 1]) + 8))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"


class TallyManager:
    """High-level Phase 3 TallyPrime manager enforcing client isolation, validation, and human approval."""

    def __init__(self, paths: AppPaths, db: Database, audit: AuditLogger) -> None:
        self.paths = paths
        self.db = db
        self.audit = audit

    # --- Connection & Company Mapping ---
    def get_connection_settings(self, scope_id: str = "DEFAULT") -> Dict[str, Any]:
        with self.db.connect() as conn:
            row = conn.execute("SELECT * FROM tally_connections WHERE scope_id = ?", (scope_id,)).fetchone()
            if row:
                return dict(row)
            if scope_id != "DEFAULT":
                row_def = conn.execute("SELECT * FROM tally_connections WHERE scope_id = 'DEFAULT'").fetchone()
                if row_def:
                    d = dict(row_def)
                    d["scope_id"] = scope_id
                    return d
        return {
            "scope_id": scope_id,
            "host": "127.0.0.1",
            "port": 9000,
            "timeout_seconds": 15,
            "install_path": "",
            "tally_company_name": "",
            "tally_company_guid": "",
            "financial_year": "",
            "verified_at": "",
        }

    def save_connection_settings(
        self,
        scope_id: str,
        host: str,
        port: int,
        timeout_seconds: int = 15,
        install_path: str = "",
        tally_company_name: str = "",
        tally_company_guid: str = "",
        financial_year: str = "",
        verified_at: str = "",
    ) -> None:
        now = utc_now_iso()
        with self.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO tally_connections (
                    scope_id, host, port, timeout_seconds, install_path,
                    tally_company_name, tally_company_guid, financial_year,
                    verified_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(scope_id) DO UPDATE SET
                    host=excluded.host,
                    port=excluded.port,
                    timeout_seconds=excluded.timeout_seconds,
                    install_path=excluded.install_path,
                    tally_company_name=excluded.tally_company_name,
                    tally_company_guid=excluded.tally_company_guid,
                    financial_year=excluded.financial_year,
                    verified_at=excluded.verified_at,
                    updated_at=excluded.updated_at
                """,
                (
                    scope_id,
                    (host or "127.0.0.1").strip(),
                    int(port),
                    int(timeout_seconds),
                    (install_path or "").strip(),
                    (tally_company_name or "").strip(),
                    (tally_company_guid or "").strip(),
                    (financial_year or "").strip(),
                    verified_at,
                    now,
                ),
            )
            # Keep clients.tally_company_name synced when updating a client mapping
            if scope_id != "DEFAULT" and tally_company_name:
                conn.execute(
                    "UPDATE clients SET tally_company_name = ?, updated_at = ? WHERE client_id = ?",
                    (tally_company_name.strip(), now, scope_id),
                )
        self.audit.record(
            event_type="TALLY_CONFIG_SAVED",
            status="success",
            client_id=scope_id,
            details=f"Host={host}:{port} | Company={tally_company_name or '(default)'} | FY={financial_year}",
        )

    def get_client_company_name(self, client_id: str) -> Tuple[str, str]:
        """Return (company_name, guid) from tally_connections or fallback to clients.tally_company_name."""
        cfg = self.get_connection_settings(client_id)
        if cfg.get("tally_company_name"):
            return cfg["tally_company_name"].strip(), (cfg.get("tally_company_guid") or "").strip()
        for c in self.db.get_clients():
            if c["client_id"] == client_id:
                return (c.get("tally_company_name") or "").strip(), ""
        return "", ""

    def test_connection(self, scope_id: str = "DEFAULT") -> Dict[str, Any]:
        cfg = self.get_connection_settings(scope_id)
        install = detect_tally_installation(cfg.get("install_path", ""))
        ok, companies, err = list_open_companies(cfg["host"], cfg["port"], cfg["timeout_seconds"])
        self.audit.record(
            event_type="TALLY_CONNECTION_TEST",
            status="success" if ok else "failed",
            client_id=scope_id,
            details=(
                f"Open companies: {[c['name'] for c in companies]}"
                if ok
                else f"{err}"
            ),
        )
        return {
            "installed": install["installed"],
            "executable_path": install["executable_path"],
            "process_running": install["process_running"],
            "connected": ok,
            "open_companies": companies,
            "error": err,
            "host": cfg["host"],
            "port": cfg["port"],
        }

    # --- Ledger Mappings (NEVER invents ledger names) ---
    def set_ledger_mapping(
        self, client_id: str, mapping_key: str, ledger_name: str, ledger_group: str = "", tax_type: str = "", verified: bool = False
    ) -> None:
        now = utc_now_iso()
        with self.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO ledger_mappings (client_id, mapping_key, ledger_name, ledger_group, tax_type, verified_in_tally, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(client_id, mapping_key) DO UPDATE SET
                    ledger_name=excluded.ledger_name,
                    ledger_group=excluded.ledger_group,
                    tax_type=excluded.tax_type,
                    verified_in_tally=excluded.verified_in_tally,
                    updated_at=excluded.updated_at
                """,
                (client_id, mapping_key.strip().upper(), ledger_name.strip(), ledger_group, tax_type, 1 if verified else 0, now),
            )

    def get_ledger_mappings(self, client_id: str) -> Dict[str, Dict[str, Any]]:
        with self.db.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM ledger_mappings WHERE client_id = ? ORDER BY mapping_key", (client_id,)
            ).fetchall()
            return {r["mapping_key"]: dict(r) for r in rows}

    def _get_ledger_name(self, mappings: Dict[str, Dict[str, Any]], key: str) -> str:
        item = mappings.get(key.upper())
        return (item["ledger_name"].strip() if item and item.get("ledger_name") else "")

    # --- Build Proposed Vouchers from Phase 2 Extracted Records ---
    def prepare_vouchers_from_extracted(self, client_id: str, return_period: str) -> Dict[str, Any]:
        """Build draft TallyPrime vouchers from verified Phase 2 extracted_records.

        Never invents ledger names — missing mappings cause clear Validation Failed errors.
        """
        rp = return_period.upper()
        fy = mmmyy_to_fy(rp)
        client = next((c for c in self.db.get_clients() if c["client_id"] == client_id), None)
        if not client:
            raise ValueError(f"Client '{client_id}' not found.")
        company_name, _guid = self.get_client_company_name(client_id)
        mappings = self.get_ledger_mappings(client_id)
        records = self.db.get_extracted_records(client_id, rp)

        created_count = 0
        skipped_existing = 0
        for r in records:
            rtype = r["record_type"]
            subtype = r.get("doc_subtype", "INVOICE")
            if rtype == "SALES":
                vtype = "Credit Note" if subtype == "CREDIT_NOTE" else ("Debit Note" if subtype == "DEBIT_NOTE" else "Sales")
            elif rtype == "PURCHASE":
                vtype = "Debit Note" if subtype == "DEBIT_NOTE" else ("Credit Note" if subtype == "CREDIT_NOTE" else "Purchase")
            elif rtype == "FIXED_ASSET":
                vtype = "Purchase"
            elif rtype == "EXPENSE":
                vtype = "Purchase"
            else:
                continue

            vnum = (r.get("invoice_number") or "").strip()
            vdate = to_ddmmyyyy(r.get("invoice_date") or "")
            party = (r.get("party_name") or "").strip()
            taxable = round2(r.get("taxable_value") or 0)
            cgst = round2(r.get("cgst") or 0)
            sgst = round2(r.get("sgst") or 0)
            igst = round2(r.get("igst") or 0)
            cess = round2(r.get("cess") or 0)
            total = round2(r.get("invoice_total") or (taxable + cgst + sgst + igst + cess))

            # Build balanced double-entry lines using ONLY explicitly mapped ledgers
            lines: List[Dict[str, Any]] = []
            missing_ledgers: List[str] = []

            if rtype == "SALES":
                acct_ledger = self._get_ledger_name(mappings, "SALES_DEFAULT")
                if not acct_ledger:
                    missing_ledgers.append("SALES_DEFAULT")
                is_cn = vtype == "Credit Note"
                lines.append({"ledger": party or "[MISSING_PARTY_LEDGER]", "is_deemed_positive": not is_cn, "amount": total})
                if taxable > 0:
                    lines.append({"ledger": acct_ledger or "[UNMAPPED:SALES_DEFAULT]", "is_deemed_positive": is_cn, "amount": taxable})
                for amt, key in ((cgst, "CGST_OUTPUT"), (sgst, "SGST_OUTPUT"), (igst, "IGST_OUTPUT"), (cess, "CESS_OUTPUT")):
                    if amt > 0:
                        lname = self._get_ledger_name(mappings, key)
                        if not lname:
                            missing_ledgers.append(key)
                        lines.append({"ledger": lname or f"[UNMAPPED:{key}]", "is_deemed_positive": is_cn, "amount": amt})
                diff = round2(total - (taxable + cgst + sgst + igst + cess))
                if abs(diff) > 0 and abs(diff) <= 1.0:
                    ro_name = self._get_ledger_name(mappings, "ROUND_OFF")
                    if not ro_name:
                        missing_ledgers.append("ROUND_OFF")
                    dr_flag = (diff < 0) if not is_cn else (diff > 0)
                    lines.append({"ledger": ro_name or "[UNMAPPED:ROUND_OFF]", "is_deemed_positive": dr_flag, "amount": abs(diff)})
            else:
                # Purchase / Fixed Asset / Expense
                base_key = "FIXED_ASSET_DEFAULT" if rtype == "FIXED_ASSET" else ("ELECTRICITY_EXPENSE" if "electricity" in (r.get("expense_category") or "").lower() else "PURCHASE_DEFAULT")
                acct_ledger = self._get_ledger_name(mappings, base_key)
                if not acct_ledger:
                    missing_ledgers.append(base_key)
                is_dn = vtype == "Debit Note"
                lines.append({"ledger": party or "[MISSING_PARTY_LEDGER]", "is_deemed_positive": is_dn, "amount": total})
                base_val = taxable if taxable > 0 else total
                lines.append({"ledger": acct_ledger or f"[UNMAPPED:{base_key}]", "is_deemed_positive": not is_dn, "amount": base_val})
                for amt, key in ((cgst, "CGST_INPUT"), (sgst, "SGST_INPUT"), (igst, "IGST_INPUT"), (cess, "CESS_INPUT")):
                    if amt > 0:
                        lname = self._get_ledger_name(mappings, key)
                        if not lname:
                            missing_ledgers.append(key)
                        lines.append({"ledger": lname or f"[UNMAPPED:{key}]", "is_deemed_positive": not is_dn, "amount": amt})
                if taxable > 0:
                    diff = round2(total - (taxable + cgst + sgst + igst + cess))
                    if abs(diff) > 0 and abs(diff) <= 1.0:
                        ro_name = self._get_ledger_name(mappings, "ROUND_OFF")
                        if not ro_name:
                            missing_ledgers.append("ROUND_OFF")
                        dr_flag = (diff > 0) if not is_dn else (diff < 0)
                        lines.append({"ledger": ro_name or "[UNMAPPED:ROUND_OFF]", "is_deemed_positive": dr_flag, "amount": abs(diff)})

            narration = f"{rtype} {vnum} dt {vdate} | {r.get('document_name', '')} | Client {client_id}"
            uid = _make_voucher_uid(client_id, "EXTRACTED", str(r["id"]), vtype, vnum, vdate, total)

            res = self.queue_and_validate_voucher(
                client=client,
                company_name=company_name,
                financial_year=fy,
                return_period=rp,
                source_type="EXTRACTED",
                source_ref_id=str(r["id"]),
                voucher_type=vtype,
                voucher_number=vnum,
                voucher_date=vdate,
                party_ledger=party,
                amount=total,
                narration=narration,
                lines=lines,
                party_gstin=r.get("party_gstin", ""),
                voucher_uid=uid,
                extra_missing_ledgers=missing_ledgers,
            )
            if res == "created":
                created_count += 1
            elif res == "exists":
                skipped_existing += 1

        self.audit.record(
            event_type="TALLY_PREVIEW_PREPARED",
            status="success",
            client_id=client_id,
            details=f"Period={rp} | Queued={created_count} | AlreadyExists={skipped_existing}",
        )
        return {"created": created_count, "skipped_existing": skipped_existing}

    # --- 11-Point Pre-Import Validation ---
    def validate_voucher(
        self,
        client: Dict[str, Any],
        company_name: str,
        financial_year: str,
        voucher_type: str,
        voucher_number: str,
        voucher_date: str,
        party_ledger: str,
        amount: float,
        lines: List[Dict[str, Any]],
        party_gstin: str = "",
        live_ledgers: Optional[set[str]] = None,
        voucher_uid: str = "",
        existing_voucher_id: Optional[int] = None,
    ) -> Tuple[bool, List[str]]:
        """Validate all 11 mandatory safeguards BEFORE allowing approval or Tally import."""
        errs: List[str] = []
        cid = (client.get("client_id") or "").strip()

        # 1. Client identity
        if not cid or not client.get("client_name"):
            errs.append("1. Missing client identity.")
        # 2. Correct Tally company mapping
        if not (company_name or "").strip():
            errs.append("2. No Tally company mapped for this client.")
        # 3. Voucher date
        if not voucher_date:
            errs.append("3. Missing voucher date.")
        else:
            try:
                datetime.strptime(voucher_date, "%d-%m-%Y")
            except ValueError:
                errs.append(f"3. Invalid voucher date format '{voucher_date}' (expected DD-MM-YYYY).")
        # 4. Invoice / voucher number
        if not (voucher_number or "").strip() and voucher_type in ("Sales", "Purchase", "Debit Note", "Credit Note"):
            errs.append("4. Missing invoice/voucher number.")
        # 5. Voucher type
        allowed_types = {"Sales", "Purchase", "Payment", "Receipt", "Contra", "Journal", "Debit Note", "Credit Note"}
        if voucher_type not in allowed_types:
            errs.append(f"5. Unsupported voucher type '{voucher_type}'.")
        # 6. Ledger availability (unmapped placeholders OR missing in live Tally company)
        for ln in lines:
            lname = (ln.get("ledger") or "").strip()
            if not lname or lname.startswith("[UNMAPPED:") or lname.startswith("[MISSING_"):
                errs.append(f"6. Ledger mapping missing: {lname or '(blank)'}.")
            elif live_ledgers is not None and lname.lower() not in live_ledgers:
                errs.append(f"6. Ledger '{lname}' does not exist in Tally company '{company_name}'.")
        # 7. GSTIN check (when present)
        if party_gstin:
            ok_g, msg_g = validate_gstin(party_gstin)
            if not ok_g:
                errs.append(f"7. Invalid GSTIN: {msg_g}")
        # 8. Debit & credit balance
        dr_tot = round2(sum(float(ln["amount"]) for ln in lines if ln.get("is_deemed_positive")))
        cr_tot = round2(sum(float(ln["amount"]) for ln in lines if not ln.get("is_deemed_positive")))
        if abs(dr_tot - cr_tot) > 0.01:
            errs.append(f"8. Debit ({dr_tot:,.2f}) does not equal Credit ({cr_tot:,.2f}).")
        # 9. Positive non-zero invoice total
        if round2(amount) <= 0:
            errs.append("9. Voucher total must be greater than zero.")
        elif abs(round2(amount) - max(dr_tot, cr_tot)) > 0.01:
            errs.append(f"9. Voucher total ({amount:,.2f}) mismatches ledger entry total ({max(dr_tot, cr_tot):,.2f}).")
        # 10. Duplicate voucher check (already imported!)
        if voucher_uid:
            with self.db.connect() as conn:
                dup = conn.execute(
                    "SELECT id, import_status FROM tally_vouchers WHERE voucher_uid = ? AND import_status = 'Imported'",
                    (voucher_uid,),
                ).fetchone()
                if dup and dup["id"] != existing_voucher_id:
                    errs.append("10. Duplicate voucher — already successfully imported to TallyPrime.")
        # 11. Financial year compatibility
        in_fy = _date_in_fy(voucher_date, financial_year)
        if in_fy is False:
            errs.append(f"11. Voucher date '{voucher_date}' falls outside Financial Year '{financial_year}'.")

        return len(errs) == 0, errs

    def queue_and_validate_voucher(
        self,
        client: Dict[str, Any],
        company_name: str,
        financial_year: str,
        return_period: str,
        source_type: str,
        source_ref_id: str,
        voucher_type: str,
        voucher_number: str,
        voucher_date: str,
        party_ledger: str,
        amount: float,
        narration: str,
        lines: List[Dict[str, Any]],
        party_gstin: str = "",
        voucher_uid: str = "",
        extra_missing_ledgers: Optional[List[str]] = None,
    ) -> str:
        uid = voucher_uid or _make_voucher_uid(client["client_id"], source_type, source_ref_id, voucher_type, voucher_number, voucher_date, amount)
        with self.db.connect() as conn:
            existing = conn.execute("SELECT id, import_status FROM tally_vouchers WHERE voucher_uid = ?", (uid,)).fetchone()
            if existing and existing["import_status"] == "Imported":
                return "exists"

        is_valid, errs = self.validate_voucher(
            client=client,
            company_name=company_name,
            financial_year=financial_year,
            voucher_type=voucher_type,
            voucher_number=voucher_number,
            voucher_date=voucher_date,
            party_ledger=party_ledger,
            amount=amount,
            lines=lines,
            party_gstin=party_gstin,
            voucher_uid=uid,
            existing_voucher_id=existing["id"] if existing else None,
        )
        if extra_missing_ledgers:
            for mk in extra_missing_ledgers:
                msg = f"6. Required ledger mapping '{mk}' is not configured for {client['client_id']}."
                if msg not in errs:
                    errs.append(msg)
            is_valid = False

        xml_preview = ""
        if is_valid and company_name:
            try:
                xml_preview = build_voucher_import_xml(
                    company_name,
                    {
                        "voucher_uid": uid,
                        "voucher_date": voucher_date,
                        "voucher_type": voucher_type,
                        "voucher_number": voucher_number,
                        "party_ledger": party_ledger,
                        "narration": narration,
                        "lines": lines,
                    },
                )
            except Exception as exc:
                errs.append(f"XML build error: {exc}")
                is_valid = False

        now = utc_now_iso()
        with self.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO tally_vouchers (
                    voucher_uid, client_id, financial_year, return_period, source_type,
                    source_ref_id, voucher_type, voucher_number, voucher_date, party_ledger,
                    amount, narration, lines_json, xml_payload, validation_status,
                    validation_errors, approval_status, import_status, tally_company,
                    created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Pending Approval', 'Not Imported', ?, ?, ?)
                ON CONFLICT(voucher_uid) DO UPDATE SET
                    voucher_number=excluded.voucher_number,
                    voucher_date=excluded.voucher_date,
                    party_ledger=excluded.party_ledger,
                    amount=excluded.amount,
                    narration=excluded.narration,
                    lines_json=excluded.lines_json,
                    xml_payload=excluded.xml_payload,
                    validation_status=excluded.validation_status,
                    validation_errors=excluded.validation_errors,
                    tally_company=excluded.tally_company,
                    updated_at=excluded.updated_at
                WHERE tally_vouchers.import_status != 'Imported'
                """,
                (
                    uid, client["client_id"], financial_year, return_period.upper(),
                    source_type, source_ref_id, voucher_type, voucher_number, voucher_date,
                    party_ledger, round2(amount), narration, json.dumps(lines), xml_preview,
                    "Valid" if is_valid else "Failed", " | ".join(errs), company_name, now, now,
                ),
            )
        return "exists" if existing else "created"

    # --- Queries & Approval Gate ---
    def get_vouchers(
        self,
        client_id: Optional[str] = None,
        return_period: Optional[str] = None,
        financial_year: Optional[str] = None,
        import_status: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        q = "SELECT * FROM tally_vouchers WHERE 1=1"
        params: List[Any] = []
        if client_id and client_id.upper() != "ALL":
            q += " AND client_id = ?"
            params.append(client_id)
        if return_period and return_period.upper() != "ALL":
            q += " AND UPPER(return_period) = ?"
            params.append(return_period.upper())
        if financial_year and financial_year.upper() != "ALL":
            q += " AND financial_year = ?"
            params.append(financial_year)
        if import_status and import_status.upper() != "ALL":
            q += " AND import_status = ?"
            params.append(import_status)
        q += " ORDER BY id DESC"
        with self.db.connect() as conn:
            return [dict(r) for r in conn.execute(q, params).fetchall()]

    def approve_voucher(self, voucher_id: int, approved_by: str) -> Tuple[bool, str]:
        with self.db.connect() as conn:
            row = conn.execute("SELECT * FROM tally_vouchers WHERE id = ?", (voucher_id,)).fetchone()
            if not row:
                return False, "Voucher not found."
            if row["validation_status"] != "Valid":
                return False, f"Cannot approve voucher failing validation: {row['validation_errors']}"
            if row["import_status"] == "Imported":
                return False, "Voucher is already imported into TallyPrime."
            now = utc_now_iso()
            conn.execute(
                """
                UPDATE tally_vouchers
                SET approval_status='Approved', approved_by=?, approved_at=?, updated_at=?
                WHERE id=?
                """,
                (approved_by.strip() or "CA User", now, now, voucher_id),
            )
        self.audit.record(
            event_type="TALLY_VOUCHER_APPROVED",
            status="success",
            client_id=row["client_id"],
            details=f"Voucher {row['voucher_type']} #{row['voucher_number']} (₹{row['amount']}) approved by {approved_by}.",
        )
        return True, "Voucher approved."

    def reject_voucher(self, voucher_id: int, reason: str = "", rejected_by: str = "CA User") -> Tuple[bool, str]:
        """Reject a voucher, record it in import history & audit log, and export to 06_TALLY_ERRORS."""
        with self.db.connect() as conn:
            row = conn.execute("SELECT * FROM tally_vouchers WHERE id = ?", (voucher_id,)).fetchone()
            if not row:
                return False, "Voucher not found."
            if row["import_status"] == "Imported":
                return False, "Cannot reject a voucher that is already imported into TallyPrime."
            v = dict(row)
            now = utc_now_iso()
            err_txt = reason.strip() or "Rejected by CA reviewer"
            conn.execute(
                "UPDATE tally_vouchers SET approval_status='Rejected', error_message=?, updated_at=? WHERE id=?",
                (err_txt, now, voucher_id),
            )
            attempt_no = int(v.get("attempt_count") or 0) + 1
            v["approved_by"] = rejected_by.strip() or "CA User"
        self._record_import_attempt(v, v.get("tally_company", ""), attempt_no, "Rejected", "", err_txt, now)
        self.audit.record(
            event_type="TALLY_VOUCHER_REJECTED",
            status="rejected",
            client_id=v["client_id"],
            details=f"Voucher {v['voucher_type']} #{v['voucher_number']} rejected by {rejected_by}: {err_txt}",
        )
        client = next((c for c in self.db.get_clients() if c["client_id"] == v["client_id"]), None)
        if client:
            self.export_import_reports(client, v.get("return_period") or "ALL")
        return True, "Voucher rejected and logged to 06_TALLY_ERRORS."

    def import_approved_vouchers(
        self,
        client_id: str,
        return_period: Optional[str] = None,
        retry_failed_only: bool = False,
        verify_live_ledgers: bool = True,
    ) -> Dict[str, Any]:
        """Import ONLY validated & human-approved vouchers into the strictly verified Tally company."""
        client = next((c for c in self.db.get_clients() if c["client_id"] == client_id), None)
        if not client:
            raise ValueError(f"Client '{client_id}' not found.")

        cfg = self.get_connection_settings(client_id)
        company_name, expected_guid = self.get_client_company_name(client_id)
        if not company_name:
            raise RuntimeError(f"No Tally company mapped for client '{client_id}'. Map it before importing.")

        # STRICT COMPANY VERIFICATION before sending ANY voucher!
        ok_list, open_cos, err_list = list_open_companies(cfg["host"], cfg["port"], cfg["timeout_seconds"])
        if not ok_list:
            self.audit.record("TALLY_IMPORT_BLOCKED", "failed", client_id=client_id, details=err_list)
            return {"imported": 0, "failed": 0, "blocked": 0, "error": err_list, "report_paths": []}

        ok_co, matched_co, msg_co = verify_company_open(company_name, open_cos, expected_guid)
        if not ok_co:
            self.audit.record("TALLY_COMPANY_MISMATCH", "failed", client_id=client_id, details=msg_co)
            return {"imported": 0, "failed": 0, "blocked": 0, "error": msg_co, "report_paths": []}

        verified_name = matched_co["name"] if matched_co else company_name

        # Live ledger availability verification inside TallyPrime (fail closed — never skip silently!)
        live_ledger_set: Optional[set[str]] = None
        if verify_live_ledgers:
            ok_led, ledgers, led_err = fetch_company_ledgers(cfg["host"], cfg["port"], verified_name, cfg["timeout_seconds"])
            if not ok_led:
                err_msg = f"Cannot verify live ledgers in Tally company '{verified_name}': {led_err}"
                self.audit.record("TALLY_LEDGER_CHECK_FAILED", "failed", client_id=client_id, details=err_msg)
                return {"imported": 0, "failed": 0, "blocked": 0, "error": err_msg, "report_paths": []}
            if ledgers:
                live_ledger_set = {ld["name"].strip().lower() for ld in ledgers}

        # Select eligible vouchers
        candidates = self.get_vouchers(client_id=client_id, return_period=return_period)
        eligible = [
            v for v in candidates
            if v["approval_status"] == "Approved"
            and v["import_status"] != "Imported"
            and (not retry_failed_only or v["import_status"] in ("Failed", "Retry Pending"))
        ]

        imported = 0
        failed = 0
        blocked = 0
        for v in eligible:
            lines = json.loads(v["lines_json"])
            attempt_no = int(v.get("attempt_count") or 0) + 1
            now = utc_now_iso()

            # Re-validate with live ledger list right before sending!
            is_ok, val_errs = self.validate_voucher(
                client=client,
                company_name=verified_name,
                financial_year=v["financial_year"],
                voucher_type=v["voucher_type"],
                voucher_number=v["voucher_number"],
                voucher_date=v["voucher_date"],
                party_ledger=v["party_ledger"],
                amount=v["amount"],
                lines=lines,
                live_ledgers=live_ledger_set,
                voucher_uid=v["voucher_uid"],
                existing_voucher_id=v["id"],
            )
            if not is_ok:
                blocked += 1
                err_txt = " | ".join(val_errs)
                self._record_import_attempt(v, verified_name, attempt_no, "Blocked", "", err_txt, now)
                with self.db.connect() as conn:
                    conn.execute(
                        "UPDATE tally_vouchers SET import_status='Failed', error_message=?, attempt_count=?, updated_at=? WHERE id=?",
                        (err_txt, attempt_no, now, v["id"]),
                    )
                continue

            resp = send_voucher_to_tally(
                cfg["host"],
                cfg["port"],
                verified_name,
                {
                    "voucher_uid": v["voucher_uid"],
                    "voucher_date": v["voucher_date"],
                    "voucher_type": v["voucher_type"],
                    "voucher_number": v["voucher_number"],
                    "party_ledger": v["party_ledger"],
                    "narration": v["narration"],
                    "lines": lines,
                },
                timeout=cfg["timeout_seconds"],
            )

            if resp.ok:
                imported += 1
                self._record_import_attempt(v, verified_name, attempt_no, "Success", resp.raw_xml[:2000], "", now)
                with self.db.connect() as conn:
                    conn.execute(
                        """
                        UPDATE tally_vouchers SET
                            import_status='Imported', tally_company=?, tally_last_vch_id=?,
                            error_message='', attempt_count=?, imported_at=?, updated_at=?
                        WHERE id=?
                        """,
                        (verified_name, resp.last_vch_id, attempt_no, now, now, v["id"]),
                    )
            else:
                failed += 1
                err_msg = "; ".join(resp.line_errors) or resp.transport_error or "Unknown TallyPrime import failure."
                self._record_import_attempt(v, verified_name, attempt_no, "Failed", resp.raw_xml[:2000], err_msg, now)
                with self.db.connect() as conn:
                    conn.execute(
                        """
                        UPDATE tally_vouchers SET
                            import_status='Failed', tally_company=?, error_message=?,
                            attempt_count=?, updated_at=?
                        WHERE id=?
                        """,
                        (verified_name, err_msg, attempt_no, now, v["id"]),
                    )

        report_paths = self.export_import_reports(client, return_period or "ALL")
        self.audit.record(
            event_type="TALLY_IMPORT_RUN",
            status="success" if failed == 0 and blocked == 0 else "partial",
            client_id=client_id,
            details=f"Company={verified_name} | Imported={imported} | Failed={failed} | Blocked={blocked}",
        )
        return {
            "company": verified_name,
            "imported": imported,
            "failed": failed,
            "blocked": blocked,
            "error": "",
            "report_paths": report_paths,
        }

    def _record_import_attempt(
        self, v: Dict[str, Any], company: str, attempt_no: int, status: str, raw_xml: str, err: str, ts: str
    ) -> None:
        with self.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO tally_import_history (
                    voucher_id, client_id, tally_company, voucher_number, voucher_date,
                    voucher_type, amount, attempt_no, import_status, tally_response,
                    error_details, approved_by, attempted_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    v["id"], v["client_id"], company, v["voucher_number"], v["voucher_date"],
                    v["voucher_type"], v["amount"], attempt_no, status, raw_xml, err,
                    v.get("approved_by", ""), ts,
                ),
            )

    def get_import_history(
        self,
        client_id: Optional[str] = None,
        financial_year: Optional[str] = None,
        import_status: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        q = """
            SELECT h.*, tv.return_period, tv.financial_year
            FROM tally_import_history h
            LEFT JOIN tally_vouchers tv ON tv.id = h.voucher_id
            WHERE 1=1
        """
        params: List[Any] = []
        if client_id and client_id.upper() != "ALL":
            q += " AND h.client_id = ?"
            params.append(client_id)
        if financial_year and financial_year.upper() != "ALL":
            q += " AND tv.financial_year = ?"
            params.append(financial_year)
        if import_status and import_status.upper() != "ALL":
            q += " AND h.import_status = ?"
            params.append(import_status)
        q += " ORDER BY h.id DESC LIMIT 300"
        with self.db.connect() as conn:
            return [dict(r) for r in conn.execute(q, params).fetchall()]

    def export_import_reports(self, client: Dict[str, Any], return_period: str = "ALL") -> List[str]:
        """Generate client-wise report in CLIENT->MMMYY->09_PROCESSED_RECORDS and central 06_TALLY_ERRORS."""
        paths_written: List[str] = []
        headers = [
            "Client ID", "Tally Company", "Voucher Type", "Voucher Number", "Voucher Date",
            "Amount", "Attempt #", "Import Status", "Approved By", "Attempted At", "Error Details",
        ]

        # 1. Client-specific report
        cid = client["client_id"]
        cname = client["client_name"]
        safe_id = sanitize_folder_name(cid, 20).upper()
        safe_name = sanitize_folder_name(cname, 45)
        rp = return_period.upper() if return_period else "ALL"
        client_dir = self.paths.client_documents_dir / f"{safe_id}_{safe_name}" / rp / "09_PROCESSED_RECORDS"
        client_dir.mkdir(parents=True, exist_ok=True)
        client_file = client_dir / f"{cid}_{rp}_TALLY_IMPORT_REPORT.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TALLY_IMPORTS"
        ws.append(headers)
        for h in self.get_import_history(client_id=cid):
            ws.append([
                h["client_id"], h["tally_company"], h["voucher_type"], h["voucher_number"],
                h["voucher_date"], h["amount"], h["attempt_no"], h["import_status"],
                h["approved_by"], h["attempted_at"], h["error_details"],
            ])
        _style_excel(ws, headers, [6, 7])
        wb.save(client_file)
        paths_written.append(str(client_file))

        # 2. Central consolidated error report in 06_TALLY_ERRORS
        self.paths.tally_errors_dir.mkdir(parents=True, exist_ok=True)
        central_file = self.paths.tally_errors_dir / "TALLY_CONSOLIDATED_ERRORS.xlsx"
        ewb = openpyxl.Workbook()
        ews = ewb.active
        ews.title = "TALLY_ERRORS"
        ews.append(headers)
        for h in self.get_import_history():
            if h["import_status"] != "Success":
                ews.append([
                    h["client_id"], h["tally_company"], h["voucher_type"], h["voucher_number"],
                    h["voucher_date"], h["amount"], h["attempt_no"], h["import_status"],
                    h["approved_by"], h["attempted_at"], h["error_details"],
                ])
        _style_excel(ews, headers, [6, 7])
        try:
            ewb.save(central_file)
            paths_written.append(str(central_file))
        except PermissionError:
            alt = self.paths.tally_errors_dir / "TALLY_CONSOLIDATED_ERRORS_LATEST.xlsx"
            ewb.save(alt)
            paths_written.append(str(alt))

        return paths_written
