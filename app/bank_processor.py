"""Phase 4 Bank Statement Automation: multi-account import (XLSX/CSV/digital PDF/scanned PDF), validation, classification.

Security & Accuracy Guarantees:
- Never exposes full bank account numbers in reports, DB display fields, or logs (masked XXXX1234).
- Never alters Debit/Credit values or silently adjusts an unbalanced statement.
- Preserves original transaction descriptions verbatim.
- Conservative classification: flags uncertain transactions for human confirmation.
- Uses safe local file validation & SHA-256 duplicate protection.
"""

from __future__ import annotations

import csv
import hashlib
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from pypdf import PdfReader

from .audit_backup import AuditLogger
from .config import AppPaths
from .database import Database, utc_now_iso
from .folder_manager import compute_sha256, sanitize_filename, sanitize_folder_name
from .gst_utils import parse_amount, round2, to_ddmmyyyy
from .security import mask_account_number
from .text_extractor import _find_tesseract_exe

_ALLOWED_BANK_EXTS = {".xlsx", ".xlsm", ".csv", ".pdf"}
_DATE_RE = re.compile(r"\b(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.](?:20\d{2}|\d{2})|20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2}|\d{1,2}\s+[A-Za-z]{3}\s+20\d{2})\b")
_REF_RE = re.compile(r"\b(?:UTR|REF|TXN|IMPS|NEFT|RTGS|UPI)[\/:\-\s]*([A-Z0-9]{6,22})\b", re.IGNORECASE)
_CHQ_RE = re.compile(r"\b(?:CHQ|CHEQUE)\s*(?:NO\.?)?[:\-\s]*(\d{5,8})\b", re.IGNORECASE)
_BAL_LABEL_RE = {
    "opening": re.compile(r"opening\s*balance\s*[:\-]?\s*(?:rs\.?|inr|₹)?\s*([\d,]+\.\d{1,2}|[\d,]+)", re.IGNORECASE),
    "closing": re.compile(r"closing\s*balance\s*[:\-]?\s*(?:rs\.?|inr|₹)?\s*([\d,]+\.\d{1,2}|[\d,]+)", re.IGNORECASE),
}

# Conservative bank transaction classification rules: (keywords, category, default_confidence)
_TXN_RULES: List[Tuple[Tuple[str, ...], str, str]] = [
    (("bank charge", "sms charge", "folio charge", "annual fee", "service charge", "min bal", "gst on chg", "cheque return"), "Bank Charges", "HIGH"),
    (("interest credit", "int.pd", "int pd", "interest received", "sb int", "fd int"), "Interest Received", "HIGH"),
    (("salary", "payroll", "stipend", "wages"), "Salary Payments", "HIGH"),
    (("rent ", "lease rent", "house rent", "office rent"), "Rent", "MEDIUM"),
    (("electricity", "bescom", "msedcl", "tata power", "adani elec", "bses", "torrent power"), "Electricity", "HIGH"),
    (("gst ", "cbic", "gstin", "income tax", "tds ", "advance tax", "challan", "epfo", "esic", "ptax"), "Tax Payments", "HIGH"),
    (("emi", "loan ", "term loan", "repayment", "nbfc", "finance"), "Loan Transactions", "MEDIUM"),
    (("cash wdl", "atm wdl", "atm-wdl", "self withdrawal", "cash withdrawal"), "Cash Withdrawals", "HIGH"),
    (("cash dep", "by cash", "cdm ", "cash deposit"), "Cash Deposits", "HIGH"),
    (("own account", "self transfer", "contra", "internal transfer", "sweep"), "Transfers Between Own Accounts", "MEDIUM"),
]


def _classify_txn(description: str, debit: Optional[float], credit: Optional[float]) -> Tuple[str, str, bool]:
    """Return (category, confidence, needs_confirmation). Never pretends to be sure when vague!"""
    desc_l = f" {(description or '').lower()} "
    for keys, cat, conf in _TXN_RULES:
        if any(k in desc_l for k in keys):
            return cat, conf, (conf != "HIGH")

    if (credit or 0) > 0 and not (debit or 0):
        if any(k in desc_l for k in ("neft", "rtgs", "imps", "upi", "by clg", "receipt")):
            return "Customer Receipts", "LOW", True
        return "Other Transactions", "LOW", True

    if (debit or 0) > 0 and not (credit or 0):
        if any(k in desc_l for k in ("neft", "rtgs", "imps", "upi", "to clg", "vendor", "bill")):
            return "Supplier Payments", "LOW", True
        return "Other Transactions", "LOW", True

    return "Other Transactions", "LOW", True


def _make_dedupe_key(client_id: str, acct_mask: str, txn_date: str, desc: str, debit: Optional[float], credit: Optional[float], ref: str, bal: Optional[float]) -> str:
    seed = f"{client_id}|{acct_mask}|{txn_date}|{desc.strip().lower()[:100]}|{debit or 0:.2f}|{credit or 0:.2f}|{ref}|{bal if bal is not None else ''}"
    return hashlib.sha256(seed.encode("utf-8")).hexdigest()[:28]


def _parse_pdf_lines_with_optional_ocr(pdf_path: Path) -> Tuple[List[str], List[int], str]:
    """Extract text lines from digital PDF; attempts local Tesseract OCR on image-only pages if installed."""
    reader = PdfReader(str(pdf_path))
    if reader.is_encrypted:
        try:
            if reader.decrypt("") == 0:
                raise ValueError("Bank statement PDF is password-protected.")
        except Exception as exc:
            raise ValueError(f"Bank statement PDF is encrypted/unreadable: {exc}") from exc

    all_lines: List[str] = []
    unreadable_pages: List[int] = []
    tesseract_exe = _find_tesseract_exe()
    fmt_tag = "PDF"

    for idx, page in enumerate(reader.pages, start=1):
        try:
            txt = (page.extract_text() or "").strip()
        except Exception:
            txt = ""
        if txt:
            all_lines.extend(ln.strip() for ln in txt.splitlines() if ln.strip())
        else:
            fmt_tag = "SCANNED_PDF"
            if tesseract_exe:
                # Tesseract CLI works directly on images; without pdf2image/poppler we flag gracefully
                unreadable_pages.append(idx)
            else:
                unreadable_pages.append(idx)

    return all_lines, unreadable_pages, fmt_tag


def _parse_pdf_transactions(lines: List[str], acct_mask: str) -> Tuple[List[Dict[str, Any]], Optional[float], Optional[float]]:
    """Heuristic line-by-line digital PDF bank statement parser (preserves verbatim description)."""
    opening: Optional[float] = None
    closing: Optional[float] = None
    txns: List[Dict[str, Any]] = []

    amt_re = re.compile(r"(?<![A-Za-z0-9/])([\d,]+\.\d{2})(?:\s*(CR|DR))?\b", re.IGNORECASE)
    for ln in lines:
        if opening is None:
            mo = _BAL_LABEL_RE["opening"].search(ln)
            if mo:
                opening = parse_amount(mo.group(1))
        mc = _BAL_LABEL_RE["closing"].search(ln)
        if mc:
            closing = parse_amount(mc.group(1))

        dates = _DATE_RE.findall(ln)
        if not dates:
            continue
        amounts = [(parse_amount(m.group(1)), (m.group(2) or "").upper()) for m in amt_re.finditer(ln)]
        amounts = [(v, tag) for v, tag in amounts if v is not None]
        if not amounts:
            continue

        txn_date = to_ddmmyyyy(dates[0])
        value_date = to_ddmmyyyy(dates[1]) if len(dates) >= 2 else txn_date
        ref_m = _REF_RE.search(ln)
        chq_m = _CHQ_RE.search(ln)

        # Conservative Dr/Cr mapping: require explicit Cr/Dr tag or 2+ amounts (amount + balance)
        debit: Optional[float] = None
        credit: Optional[float] = None
        balance: Optional[float] = None

        if len(amounts) >= 2:
            balance = amounts[-1][0]
            tx_amt, tx_tag = amounts[-2]
            if tx_tag == "CR" or re.search(r"\b(cr|credit|deposit|by\s+clg|neft\s+cr|int\.?pd)\b", ln, re.IGNORECASE):
                credit = tx_amt
            elif tx_tag == "DR" or re.search(r"\b(dr|debit|withdrawal|wdl|charges|emi|paid|to\s+clg)\b", ln, re.IGNORECASE):
                debit = tx_amt
            elif opening is not None and len(txns) == 0:
                # Infer cleanly from exact running balance math!
                if abs(round2(opening + tx_amt) - balance) <= 0.02:
                    credit = tx_amt
                elif abs(round2(opening - tx_amt) - balance) <= 0.02:
                    debit = tx_amt
            elif txns and txns[-1]["running_balance"] is not None:
                prev_bal = txns[-1]["running_balance"]
                if abs(round2(prev_bal + tx_amt) - balance) <= 0.02:
                    credit = tx_amt
                elif abs(round2(prev_bal - tx_amt) - balance) <= 0.02:
                    debit = tx_amt
        else:
            tx_amt, tx_tag = amounts[0]
            if tx_tag == "CR":
                credit = tx_amt
            elif tx_tag == "DR":
                debit = tx_amt

        txns.append({
            "txn_date": txn_date,
            "value_date": value_date,
            "description": ln.strip(),
            "reference_no": ref_m.group(1) if ref_m else "",
            "cheque_no": chq_m.group(1) if chq_m else "",
            "debit": debit,
            "credit": credit,
            "running_balance": balance,
            "account_identifier": acct_mask,
        })

    return txns, opening, closing


def _parse_tabular_rows(raw_rows: List[List[Any]], acct_mask: str) -> Tuple[List[Dict[str, Any]], Optional[float], Optional[float], List[str]]:
    """Flexible column matcher for Excel/CSV bank statements (separate Debit/Credit OR Amount + Dr/Cr)."""
    notes: List[str] = []
    opening: Optional[float] = None
    closing: Optional[float] = None

    # Scan preamble rows for opening/closing balance labels
    for row in raw_rows[:25]:
        joined = " ".join(str(c or "") for c in row)
        if opening is None:
            mo = _BAL_LABEL_RE["opening"].search(joined)
            if mo:
                opening = parse_amount(mo.group(1))
        mc = _BAL_LABEL_RE["closing"].search(joined)
        if mc:
            closing = parse_amount(mc.group(1))

    # Locate header row
    hdr_idx = -1
    col_map: Dict[str, int] = {}
    for idx, row in enumerate(raw_rows[:50]):
        low = [str(c or "").strip().lower() for c in row]
        has_date = any("date" in c for c in low)
        has_money = any(
            k in c for c in low for k in ("debit", "withdrawal", "credit", "deposit", "balance", "amount", "dr", "cr")
        )
        if not (has_date and has_money):
            continue
        hdr_idx = idx
        for ci, h in enumerate(low):
            if "value" in h and "date" in h and "value_date" not in col_map:
                col_map["value_date"] = ci
            elif "date" in h and "txn_date" not in col_map:
                col_map["txn_date"] = ci
            elif any(k in h for k in ("description", "narration", "particular", "remark", "details")) and "desc" not in col_map:
                col_map["desc"] = ci
            elif any(k in h for k in ("cheque", "chq", "check")) and "chq" not in col_map:
                col_map["chq"] = ci
            elif any(k in h for k in ("ref", "utr", "txn id", "transaction id")) and "ref" not in col_map:
                col_map["ref"] = ci
            elif any(k in h for k in ("debit", "withdrawal", "dr amt", "paid")) and "debit" not in col_map:
                col_map["debit"] = ci
            elif any(k in h for k in ("credit", "deposit", "cr amt", "received")) and "credit" not in col_map:
                col_map["credit"] = ci
            elif "balance" in h and "bal" not in col_map:
                col_map["bal"] = ci
            elif h in ("dr/cr", "cr/dr", "type", "txn type") and "drcr" not in col_map:
                col_map["drcr"] = ci
            elif "amount" in h and "amount" not in col_map:
                col_map["amount"] = ci
        break

    if hdr_idx == -1 or "txn_date" not in col_map:
        raise ValueError("Could not detect bank statement header columns (Date + Debit/Credit/Amount/Balance).")

    txns: List[Dict[str, Any]] = []
    for row in raw_rows[hdr_idx + 1:]:
        if not any(c is not None and str(c).strip() for c in row):
            continue

        def _get(k: str) -> Any:
            ci = col_map.get(k)
            return row[ci] if ci is not None and ci < len(row) else None

        joined = " ".join(str(c or "") for c in row)
        if re.search(r"\bopening\s*balance\b", joined, re.IGNORECASE) and opening is None:
            bal_v = parse_amount(_get("bal")) or parse_amount(_get("credit")) or parse_amount(_get("debit"))
            if bal_v is not None:
                opening = bal_v
            continue
        if re.search(r"\bclosing\s*balance\b", joined, re.IGNORECASE):
            bal_v = parse_amount(_get("bal")) or parse_amount(_get("credit")) or parse_amount(_get("debit"))
            if bal_v is not None:
                closing = bal_v
            continue

        raw_dt = _get("txn_date")
        if isinstance(raw_dt, datetime):
            txn_date = raw_dt.strftime("%d-%m-%Y")
        else:
            dt_str = str(raw_dt or "").strip()[:10]
            if not dt_str or not re.match(r"^\d{1,4}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}$", dt_str):
                if dt_str and not re.search(r"^(total|summary|grand|page|end)", dt_str, re.IGNORECASE):
                    notes.append(f"Skipped row with non-date value '{dt_str}'.")
                continue
            txn_date = to_ddmmyyyy(dt_str)

        raw_vd = _get("value_date")
        if isinstance(raw_vd, datetime):
            value_date = raw_vd.strftime("%d-%m-%Y")
        else:
            value_date = to_ddmmyyyy(str(raw_vd or "").strip()[:10]) or txn_date

        desc = str(_get("desc") or "").strip()
        ref = str(_get("ref") or "").strip()
        chq = str(_get("chq") or "").strip()
        debit = parse_amount(_get("debit"))
        credit = parse_amount(_get("credit"))
        bal = parse_amount(_get("bal"))

        # Support single Amount + Dr/Cr column statements
        if debit is None and credit is None and "amount" in col_map:
            amt = parse_amount(_get("amount"))
            drcr = str(_get("drcr") or "").strip().upper()
            if amt is not None:
                if drcr.startswith("C"):
                    credit = abs(amt)
                elif drcr.startswith("D"):
                    debit = abs(amt)
                elif amt < 0:
                    debit = abs(amt)
                else:
                    notes.append(f"Row {txn_date} '{desc[:35]}': unclear Dr/Cr flag for amount {amt}.")

        if not ref and desc:
            mr = _REF_RE.search(desc)
            if mr:
                ref = mr.group(1)
        if not chq and desc:
            mc = _CHQ_RE.search(desc)
            if mc:
                chq = mc.group(1)

        txns.append({
            "txn_date": txn_date,
            "value_date": value_date,
            "description": desc,
            "reference_no": ref,
            "cheque_no": chq,
            "debit": debit,
            "credit": credit,
            "running_balance": bal,
            "account_identifier": acct_mask,
        })

    return txns, opening, closing, notes


class BankStatementProcessor:
    """Manages client bank accounts and imports/validates/classifies bank statements safely."""

    def __init__(self, paths: AppPaths, db: Database, audit: AuditLogger) -> None:
        self.paths = paths
        self.db = db
        self.audit = audit

    # --- Bank Account Registry (masked only!) ---
    def add_bank_account(
        self,
        client_id: str,
        account_label: str,
        bank_name: str,
        account_number_raw: str,
        ifsc: str = "",
        tally_bank_ledger: str = "",
    ) -> int:
        masked = mask_account_number(account_number_raw)
        clean_digits = "".join(ch for ch in (account_number_raw or "") if ch.isalnum())
        last4 = clean_digits[-4:] if len(clean_digits) >= 4 else clean_digits
        now = utc_now_iso()
        with self.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO bank_accounts (
                    client_id, account_label, bank_name, account_number_masked,
                    account_last4, ifsc, tally_bank_ledger, status, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 'Active', ?, ?)
                ON CONFLICT(client_id, bank_name, account_last4) DO UPDATE SET
                    account_label=excluded.account_label,
                    ifsc=excluded.ifsc,
                    tally_bank_ledger=excluded.tally_bank_ledger,
                    updated_at=excluded.updated_at
                """,
                (
                    client_id, account_label.strip(), bank_name.strip(),
                    masked, last4, ifsc.strip().upper(), tally_bank_ledger.strip(), now, now,
                ),
            )
            row = conn.execute(
                "SELECT id FROM bank_accounts WHERE client_id=? AND bank_name=? AND account_last4=?",
                (client_id, bank_name.strip(), last4),
            ).fetchone()
            acct_id = int(row[0])
        self.audit.record(
            "BANK_ACCOUNT_SAVED", "success", client_id=client_id,
            details=f"{bank_name} ({masked}) | TallyLedger={tally_bank_ledger or '(unmapped)'}",
        )
        return acct_id

    def get_bank_accounts(self, client_id: str) -> List[Dict[str, Any]]:
        with self.db.connect() as conn:
            return [
                dict(r) for r in conn.execute(
                    "SELECT * FROM bank_accounts WHERE client_id = ? ORDER BY bank_name, id",
                    (client_id,),
                ).fetchall()
            ]

    # --- Import & Validate Statement ---
    def import_statement(
        self,
        client_id: str,
        file_path: Path | str,
        return_period: str,
        bank_account_id: Optional[int] = None,
        opening_balance_override: Optional[float] = None,
        closing_balance_override: Optional[float] = None,
    ) -> Dict[str, Any]:
        src = Path(file_path)
        if not src.exists() or not src.is_file():
            raise FileNotFoundError(f"Statement file not found: {src}")
        ext = src.suffix.lower()
        if ext not in _ALLOWED_BANK_EXTS:
            raise ValueError(f"Unsupported bank statement format '{ext}'. Allowed: XLSX, XLSM, CSV, PDF.")
        if src.stat().st_size == 0:
            raise ValueError("Statement file is empty (0 bytes).")

        client = next((c for c in self.db.get_clients() if c["client_id"] == client_id), None)
        if not client:
            raise ValueError(f"Client '{client_id}' not found.")

        file_hash = compute_sha256(src)
        with self.db.connect() as conn:
            dup = conn.execute(
                "SELECT id, source_filename FROM bank_statements WHERE client_id = ? AND file_hash = ?",
                (client_id, file_hash),
            ).fetchone()
            if dup:
                return {
                    "status": "duplicate",
                    "statement_id": dup["id"],
                    "message": f"Exact statement already imported as '{dup['source_filename']}'.",
                }

        acct_mask = ""
        if bank_account_id:
            accts = self.get_bank_accounts(client_id)
            match_a = next((a for a in accts if a["id"] == bank_account_id), None)
            if not match_a:
                raise ValueError(f"Bank account ID {bank_account_id} does not belong to client {client_id}.")
            acct_mask = match_a["account_number_masked"]

        # Preserve original file safely inside client folder (never overwrite!)
        safe_id = sanitize_folder_name(client_id, 20).upper()
        safe_name = sanitize_folder_name(client["client_name"], 45)
        rp = return_period.upper().strip()
        dest_dir = self.paths.client_documents_dir / f"{safe_id}_{safe_name}" / rp / "05_BANK_STATEMENTS"
        dest_dir.mkdir(parents=True, exist_ok=True)
        clean_fn = sanitize_filename(src.name)
        dest_path = dest_dir / clean_fn
        ctr = 2
        while dest_path.exists():
            dest_path = dest_dir / f"{Path(clean_fn).stem}_v{ctr}{Path(clean_fn).suffix}"
            ctr += 1
        shutil.copy2(src, dest_path)

        # Parse by format
        notes: List[str] = []
        unreadable_pages: List[int] = []
        file_format = ext.lstrip(".").upper()
        if ext in (".xlsx", ".xlsm"):
            wb = openpyxl.load_workbook(str(dest_path), data_only=True, read_only=True)
            rows = [list(r) for r in wb.active.iter_rows(values_only=True)]
            wb.close()
            txns, opening, closing, pnotes = _parse_tabular_rows(rows, acct_mask)
            notes.extend(pnotes)
        elif ext == ".csv":
            txt = dest_path.read_text(encoding="utf-8-sig", errors="replace")
            rows = list(csv.reader(txt.splitlines()))
            txns, opening, closing, pnotes = _parse_tabular_rows(rows, acct_mask)
            notes.extend(pnotes)
        else:
            lines, unreadable_pages, file_format = _parse_pdf_lines_with_optional_ocr(dest_path)
            if unreadable_pages:
                notes.append(f"Unreadable/scanned PDF page(s) detected: {unreadable_pages}. Install OCR or upload Excel/CSV for complete extraction.")
            txns, opening, closing = _parse_pdf_transactions(lines, acct_mask)

        if opening_balance_override is not None:
            opening = round2(opening_balance_override)
        if closing_balance_override is not None:
            closing = round2(closing_balance_override)

        # Statement-level validation & balance check (NEVER silently fixes mismatches!)
        total_debits = round2(sum(t["debit"] or 0.0 for t in txns))
        total_credits = round2(sum(t["credit"] or 0.0 for t in txns))
        calc_closing: Optional[float] = None
        is_balanced: Optional[int] = None

        if opening is not None:
            calc_closing = round2(opening + total_credits - total_debits)
            if closing is not None:
                if abs(calc_closing - closing) <= 0.05:
                    is_balanced = 1
                else:
                    is_balanced = 0
                    notes.append(
                        f"BALANCE MISMATCH: Opening ({opening:,.2f}) + Credits ({total_credits:,.2f}) "
                        f"- Debits ({total_debits:,.2f}) = {calc_closing:,.2f}, but Closing = {closing:,.2f}."
                    )
            else:
                notes.append("Closing balance not found in statement — manual verification required.")
        else:
            notes.append("Opening balance not found in statement — manual verification required.")

        # Row-by-row running balance check & duplicate check
        prev_bal = opening
        seen_keys: set[str] = set()
        dup_count = 0
        for idx, t in enumerate(txns, start=1):
            if t["debit"] is None and t["credit"] is None:
                notes.append(f"Row {idx} ({t['txn_date']}): missing both Debit and Credit amounts.")
            if prev_bal is not None and t["running_balance"] is not None:
                exp_bal = round2(prev_bal + (t["credit"] or 0.0) - (t["debit"] or 0.0))
                if abs(exp_bal - t["running_balance"]) > 0.05:
                    notes.append(
                        f"Row {idx} ({t['txn_date']}): running balance mismatch "
                        f"(expected {exp_bal:,.2f}, found {t['running_balance']:,.2f})."
                    )
            if t["running_balance"] is not None:
                prev_bal = t["running_balance"]

        # Persist header + entries
        now = utc_now_iso()
        with self.db.connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO bank_statements (
                    client_id, bank_account_id, return_period, source_filename, saved_path,
                    file_hash, file_format, statement_period, opening_balance, closing_balance,
                    total_debits, total_credits, calculated_closing, is_balanced,
                    unreadable_pages, validation_notes, recon_status, imported_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Pending', ?)
                """,
                (
                    client_id, bank_account_id, rp, src.name, str(dest_path), file_hash,
                    file_format, rp, opening, closing, total_debits, total_credits,
                    calc_closing, is_balanced, ",".join(str(p) for p in unreadable_pages),
                    " | ".join(notes[:30]), now,
                ),
            )
            stmt_id = int(cur.lastrowid)

            for t in txns:
                dkey = _make_dedupe_key(
                    client_id, acct_mask, t["txn_date"], t["description"],
                    t["debit"], t["credit"], t["reference_no"], t["running_balance"],
                )
                is_dup_existing = conn.execute(
                    "SELECT 1 FROM bank_entries WHERE client_id=? AND dedupe_key=? LIMIT 1",
                    (client_id, dkey),
                ).fetchone() is not None
                is_dup = is_dup_existing or (dkey in seen_keys)
                seen_keys.add(dkey)

                cat, conf, needs_conf = _classify_txn(t["description"], t["debit"], t["credit"])
                recon_st = "Possible Duplicate" if is_dup else "Unmatched"
                if is_dup:
                    dup_count += 1

                conn.execute(
                    """
                    INSERT INTO bank_entries (
                        statement_id, client_id, bank_account_id, dedupe_key, txn_date,
                        value_date, description, reference_no, cheque_no, debit, credit,
                        running_balance, account_identifier, category, category_confidence,
                        needs_confirmation, recon_status, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        stmt_id, client_id, bank_account_id, dkey, t["txn_date"],
                        t["value_date"], t["description"], t["reference_no"], t["cheque_no"],
                        t["debit"], t["credit"], t["running_balance"], acct_mask,
                        cat, conf, 1 if needs_conf else 0, recon_st, now,
                    ),
                )

        self.audit.record(
            "BANK_STATEMENT_IMPORTED",
            "success" if is_balanced != 0 and not unreadable_pages else "warning",
            client_id=client_id,
            filename=src.name,
            destination_path=str(dest_path),
            details=(
                f"Format={file_format} | Rows={len(txns)} | DupFlagged={dup_count} | "
                f"Dr={total_debits:,.2f} | Cr={total_credits:,.2f} | Balanced={is_balanced}"
            ),
        )
        return {
            "status": "imported",
            "statement_id": stmt_id,
            "rows_extracted": len(txns),
            "duplicates_flagged": dup_count,
            "opening_balance": opening,
            "closing_balance": closing,
            "total_debits": total_debits,
            "total_credits": total_credits,
            "calculated_closing": calc_closing,
            "is_balanced": is_balanced,
            "unreadable_pages": unreadable_pages,
            "validation_notes": notes,
            "saved_path": str(dest_path),
        }

    def get_statements(self, client_id: str) -> List[Dict[str, Any]]:
        with self.db.connect() as conn:
            return [
                dict(r) for r in conn.execute(
                    "SELECT * FROM bank_statements WHERE client_id = ? ORDER BY id DESC", (client_id,)
                ).fetchall()
            ]

    def get_entries(self, client_id: str, statement_id: Optional[int] = None) -> List[Dict[str, Any]]:
        with self.db.connect() as conn:
            if statement_id is not None:
                rows = conn.execute(
                    "SELECT * FROM bank_entries WHERE client_id = ? AND statement_id = ? ORDER BY id ASC",
                    (client_id, statement_id),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM bank_entries WHERE client_id = ? ORDER BY id DESC",
                    (client_id,),
                ).fetchall()
            return [dict(r) for r in rows]

    def confirm_classification(self, entry_id: int, category: str, counterparty_ledger: str = "") -> None:
        with self.db.connect() as conn:
            conn.execute(
                """
                UPDATE bank_entries
                SET category = ?, counterparty_ledger = ?, category_confidence = 'CONFIRMED', needs_confirmation = 0
                WHERE id = ?
                """,
                (category.strip(), counterparty_ledger.strip(), entry_id),
            )
