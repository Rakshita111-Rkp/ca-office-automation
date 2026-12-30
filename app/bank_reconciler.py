"""Phase 4 Bank Reconciliation, Accounting Voucher Generation (via Phase 3 TallyManager), and Bank Excel Reports."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .audit_backup import AuditLogger
from .bank_processor import BankStatementProcessor
from .config import AppPaths
from .database import Database
from .folder_manager import sanitize_folder_name
from .gst_utils import mmmyy_to_fy, round2
from .tally_manager import TallyManager, _make_voucher_uid

_CATEGORY_TO_LEDGER_KEY = {
    "Bank Charges": "BANK_CHARGES",
    "Interest Received": "INTEREST_INCOME",
    "Salary Payments": "SALARY_EXPENSE",
    "Rent": "RENT_EXPENSE",
    "Electricity": "ELECTRICITY_EXPENSE",
    "Tax Payments": "TAX_PAYMENT",
    "Cash Withdrawals": "CASH_LEDGER",
    "Cash Deposits": "CASH_LEDGER",
}


def _date_diff_days(d1: str, d2: str) -> Optional[int]:
    try:
        a = datetime.strptime(d1, "%d-%m-%Y")
        b = datetime.strptime(d2, "%d-%m-%Y")
        return abs((a - b).days)
    except Exception:
        return None


class BankReconciler:
    """Reconciles bank statement rows against extracted books & Tally vouchers; prepares Tally bank entries."""

    def __init__(
        self,
        paths: AppPaths,
        db: Database,
        audit: AuditLogger,
        bank_proc: BankStatementProcessor,
        tally_mgr: TallyManager,
    ) -> None:
        self.paths = paths
        self.db = db
        self.audit = audit
        self.bank_proc = bank_proc
        self.tally_mgr = tally_mgr

    def reconcile_statement(self, client_id: str, statement_id: int) -> Dict[str, Any]:
        """Compare bank_entries vs extracted_records & imported tally_vouchers strictly for one client."""
        entries = self.bank_proc.get_entries(client_id, statement_id=statement_id)
        if not entries:
            return {"error": "No bank entries found for this statement.", "stats": {}}

        books = self.db.get_extracted_records(client_id)
        tally_vchs = self.tally_mgr.get_vouchers(client_id=client_id, import_status="Imported")

        used_book_ids: set[int] = set()
        used_tally_ids: set[int] = set()
        stats = {
            "Matched": 0,
            "Unmatched": 0,
            "Amount Mismatch": 0,
            "Date Mismatch": 0,
            "Possible Duplicate": 0,
            "Unidentified": 0,
            "Accounting Entries Missing in Statement": 0,
        }

        with self.db.connect() as conn:
            for e in entries:
                if e["recon_status"] == "Possible Duplicate":
                    stats["Possible Duplicate"] += 1
                    continue
                if e["recon_status"] == "Reconciled (Manual)":
                    stats["Matched"] += 1
                    continue

                tx_amt = round2(e["credit"] if (e["credit"] or 0) > 0 else (e["debit"] or 0))
                is_credit = (e["credit"] or 0) > 0
                desc_l = (e["description"] or "").lower()

                matched_book = None
                match_status = ""
                match_note = ""

                # 1. Exact match against extracted books (Sales <-> Credit, Purchase/Expense/Asset <-> Debit)
                expected_types = ("SALES",) if is_credit else ("PURCHASE", "EXPENSE", "FIXED_ASSET")
                for b in books:
                    if b["id"] in used_book_ids or b["record_type"] not in expected_types:
                        continue
                    b_tot = round2(b.get("invoice_total") or 0)
                    inv_no = (b.get("invoice_number") or "").lower()
                    party = (b.get("party_name") or "").lower()
                    inv_hit = bool(inv_no and len(inv_no) >= 3 and inv_no in desc_l)
                    party_hit = bool(party and len(party) >= 5 and party.split()[0] in desc_l)
                    days = _date_diff_days(e["txn_date"], b.get("invoice_date") or "")

                    if abs(b_tot - tx_amt) <= 1.0 and (inv_hit or party_hit or (days is not None and days <= 7)):
                        matched_book = b
                        if days is not None and days > 15:
                            match_status = "Date Mismatch"
                            match_note = f"Amount matched {b['invoice_number']}, but dates differ by {days} days."
                        else:
                            match_status = "Matched"
                            match_note = f"Matched {b['record_type']} {b['invoice_number']} ({b['party_name']})."
                        break

                # 2. Check amount mismatch if invoice number explicitly cited in narration
                if not matched_book:
                    for b in books:
                        if b["id"] in used_book_ids or b["record_type"] not in expected_types:
                            continue
                        inv_no = (b.get("invoice_number") or "").lower()
                        if inv_no and len(inv_no) >= 4 and inv_no in desc_l:
                            b_tot = round2(b.get("invoice_total") or 0)
                            if abs(b_tot - tx_amt) > 1.0:
                                matched_book = b
                                match_status = "Amount Mismatch"
                                match_note = f"Ref {b['invoice_number']}: Bank ₹{tx_amt:,.2f} vs Books ₹{b_tot:,.2f}."
                                break

                if matched_book:
                    used_book_ids.add(matched_book["id"])
                    stats[match_status] += 1
                    conn.execute(
                        """
                        UPDATE bank_entries SET
                            recon_status=?, matched_source_type='EXTRACTED', matched_ref_id=?,
                            recon_notes=?, counterparty_ledger=CASE WHEN counterparty_ledger='' THEN ? ELSE counterparty_ledger END
                        WHERE id=?
                        """,
                        (match_status, str(matched_book["id"]), match_note, matched_book.get("party_name", ""), e["id"]),
                    )
                    continue

                # 3. Check previously imported Tally vouchers
                matched_tv = None
                for tv in tally_vchs:
                    if tv["id"] in used_tally_ids:
                        continue
                    if abs(round2(tv["amount"]) - tx_amt) <= 1.0:
                        days = _date_diff_days(e["txn_date"], tv["voucher_date"])
                        if days is not None and days <= 5:
                            matched_tv = tv
                            break

                if matched_tv:
                    used_tally_ids.add(matched_tv["id"])
                    stats["Matched"] += 1
                    conn.execute(
                        """
                        UPDATE bank_entries SET
                            recon_status='Matched', matched_source_type='TALLY', matched_ref_id=?,
                            recon_notes=?
                        WHERE id=?
                        """,
                        (str(matched_tv["id"]), f"Matched imported Tally {matched_tv['voucher_type']} #{matched_tv['voucher_number']}", e["id"]),
                    )
                else:
                    if e["category"] == "Other Transactions":
                        stats["Unidentified"] += 1
                        new_st = "Unidentified"
                    else:
                        stats["Unmatched"] += 1
                        new_st = "Unmatched"
                    conn.execute(
                        "UPDATE bank_entries SET recon_status=?, recon_notes='No matching invoice/voucher found — review or map ledger.' WHERE id=?",
                        (new_st, e["id"]),
                    )

            missing_books = [b for b in books if b["id"] not in used_book_ids]
            stats["Accounting Entries Missing in Statement"] = len(missing_books)

            overall = "Reconciled" if (stats["Unmatched"] + stats["Amount Mismatch"] + stats["Unidentified"] + stats["Possible Duplicate"]) == 0 else "Reconciled (Review Pending)"
            conn.execute("UPDATE bank_statements SET recon_status=? WHERE id=?", (overall, statement_id))

        client = next(c for c in self.db.get_clients() if c["client_id"] == client_id)
        report_paths = self.export_bank_report(client, statement_id, missing_books)
        self.audit.record(
            "BANK_RECONCILIATION", "success", client_id=client_id,
            details=f"Statement #{statement_id} | {overall} | {stats}",
        )
        return {"stats": stats, "overall_status": overall, "missing_books": missing_books, "report_paths": report_paths}

    def manual_match(self, entry_id: int, target_type: str, target_ref_id: str, note: str = "") -> None:
        with self.db.connect() as conn:
            conn.execute(
                """
                UPDATE bank_entries SET
                    recon_status='Reconciled (Manual)', matched_source_type=?, matched_ref_id=?, recon_notes=?
                WHERE id=?
                """,
                (target_type, target_ref_id, note or "Manually matched by CA", entry_id),
            )
        self.audit.record("BANK_MANUAL_MATCH", "success", details=f"Entry={entry_id} matched to {target_type}:{target_ref_id}")

    def prepare_tally_vouchers_from_bank(self, client_id: str, statement_id: int) -> Dict[str, Any]:
        """Convert verified bank entries into Phase 3 TallyPrime Payment/Receipt/Contra vouchers (NO auto-posting!)."""
        client = next((c for c in self.db.get_clients() if c["client_id"] == client_id), None)
        if not client:
            raise ValueError(f"Client '{client_id}' not found.")

        stmts = self.bank_proc.get_statements(client_id)
        stmt = next((s for s in stmts if s["id"] == statement_id), None)
        if not stmt:
            raise ValueError(f"Statement #{statement_id} not found for client {client_id}.")

        company_name, _guid = self.tally_mgr.get_client_company_name(client_id)
        mappings = self.tally_mgr.get_ledger_mappings(client_id)
        accts = {a["id"]: a for a in self.bank_proc.get_bank_accounts(client_id)}
        bank_acct = accts.get(stmt.get("bank_account_id"))
        bank_ledger = (bank_acct.get("tally_bank_ledger") or "").strip() if bank_acct else ""

        rp = stmt["return_period"]
        fy = mmmyy_to_fy(rp)
        if fy == "UNKNOWN_FY":
            fy = f"FY{datetime.now().year}-{(datetime.now().year + 1) % 100:02d}"

        created = 0
        skipped_unconfirmed = 0
        for e in self.bank_proc.get_entries(client_id, statement_id=statement_id):
            if e["recon_status"] == "Possible Duplicate":
                continue
            # Never auto-generate vouchers for unconfirmed uncertain transactions unless counterparty ledger is set!
            if e["needs_confirmation"] and not (e.get("counterparty_ledger") or "").strip():
                skipped_unconfirmed += 1
                continue

            is_credit = (e["credit"] or 0) > 0
            amt = round2(e["credit"] if is_credit else (e["debit"] or 0))
            if amt <= 0:
                continue

            cat = e["category"]
            if cat in ("Cash Withdrawals", "Cash Deposits", "Transfers Between Own Accounts"):
                vtype = "Contra"
            elif is_credit:
                vtype = "Receipt"
            else:
                vtype = "Payment"

            # Determine counterparty ledger STRICTLY from explicit confirmation or approved mapping
            cp_ledger = (e.get("counterparty_ledger") or "").strip()
            missing: List[str] = []
            if not cp_ledger:
                map_key = _CATEGORY_TO_LEDGER_KEY.get(cat, "")
                if map_key and map_key in mappings and mappings[map_key]["ledger_name"]:
                    cp_ledger = mappings[map_key]["ledger_name"]
                else:
                    missing.append(map_key or f"COUNTERPARTY_FOR:{cat}")

            if not bank_ledger:
                missing.append("BANK_LEDGER")

            if is_credit:
                # Bank Dr, Counterparty Cr
                lines = [
                    {"ledger": bank_ledger or "[UNMAPPED:BANK_LEDGER]", "is_deemed_positive": True, "amount": amt},
                    {"ledger": cp_ledger or f"[MISSING_LEDGER:{cat}]", "is_deemed_positive": False, "amount": amt},
                ]
            else:
                # Counterparty Dr, Bank Cr
                lines = [
                    {"ledger": cp_ledger or f"[MISSING_LEDGER:{cat}]", "is_deemed_positive": True, "amount": amt},
                    {"ledger": bank_ledger or "[UNMAPPED:BANK_LEDGER]", "is_deemed_positive": False, "amount": amt},
                ]

            vnum = e.get("reference_no") or e.get("cheque_no") or f"BNK-{e['id']}"
            narr = f"{e['description']} | Ref:{e.get('reference_no','')} | Chq:{e.get('cheque_no','')}"
            uid = _make_voucher_uid(client_id, "BANK", str(e["id"]), vtype, vnum, e["txn_date"], amt)

            res = self.tally_mgr.queue_and_validate_voucher(
                client=client,
                company_name=company_name,
                financial_year=fy,
                return_period=rp,
                source_type="BANK",
                source_ref_id=str(e["id"]),
                voucher_type=vtype,
                voucher_number=vnum,
                voucher_date=e["txn_date"],
                party_ledger=cp_ledger,
                amount=amt,
                narration=narr,
                lines=lines,
                voucher_uid=uid,
                extra_missing_ledgers=missing,
            )
            if res == "created":
                created += 1

        self.audit.record(
            "BANK_TALLY_VOUCHERS_QUEUED", "success", client_id=client_id,
            details=f"Statement={statement_id} | Queued={created} | SkippedUnconfirmed={skipped_unconfirmed}",
        )
        return {"created": created, "skipped_unconfirmed": skipped_unconfirmed}

    def export_bank_report(
        self, client: Dict[str, Any], statement_id: int, missing_books: Optional[List[Dict[str, Any]]] = None
    ) -> List[str]:
        cid = client["client_id"]
        cname = client["client_name"]
        stmts = self.bank_proc.get_statements(cid)
        stmt = next(s for s in stmts if s["id"] == statement_id)
        accts = {a["id"]: a for a in self.bank_proc.get_bank_accounts(cid)}
        acct = accts.get(stmt.get("bank_account_id"), {})
        entries = self.bank_proc.get_entries(cid, statement_id=statement_id)

        wb = openpyxl.Workbook()
        sws = wb.active
        sws.title = "SUMMARY"
        sws["A1"] = f"BANK STATEMENT & RECONCILIATION REPORT — {cname}"
        sws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
        summary_rows = [
            ("Client Name", cname),
            ("Bank Name", acct.get("bank_name", "(unspecified)")),
            ("Account Identifier (Masked)", acct.get("account_number_masked", "(unspecified)")),
            ("Statement Period", stmt["statement_period"]),
            ("Opening Balance", stmt["opening_balance"]),
            ("Closing Balance", stmt["closing_balance"]),
            ("Calculated Closing", stmt["calculated_closing"]),
            ("Balance Check", "BALANCED" if stmt["is_balanced"] == 1 else ("MISMATCH" if stmt["is_balanced"] == 0 else "INCOMPLETE")),
            ("Total Credits", stmt["total_credits"]),
            ("Total Debits", stmt["total_debits"]),
            ("Matched Transactions", sum(1 for e in entries if "Matched" in e["recon_status"] or "Manual" in e["recon_status"])),
            ("Unmatched Transactions", sum(1 for e in entries if e["recon_status"] in ("Unmatched", "Amount Mismatch", "Date Mismatch"))),
            ("Transactions Requiring Review", sum(1 for e in entries if e["needs_confirmation"] or e["recon_status"] in ("Unidentified", "Possible Duplicate"))),
            ("Reconciliation Status", stmt["recon_status"]),
            ("Validation Notes", stmt["validation_notes"]),
        ]
        sws.append([])
        for k, v in summary_rows:
            sws.append([k, v])
        sws.column_dimensions["A"].width = 34
        sws.column_dimensions["B"].width = 50

        tws = wb.create_sheet("TRANSACTIONS")
        headers = [
            "Txn Date", "Value Date", "Description (Original)", "Ref No", "Cheque No",
            "Debit", "Credit", "Balance", "Category", "Needs Confirm?",
            "Counterparty Ledger", "Recon Status", "Notes",
        ]
        tws.append(headers)
        for ci in range(1, len(headers) + 1):
            c = tws.cell(row=1, column=ci)
            c.fill = PatternFill("solid", fgColor="1B4F72")
            c.font = Font(bold=True, color="FFFFFF")
        for e in entries:
            tws.append([
                e["txn_date"], e["value_date"], e["description"], e["reference_no"], e["cheque_no"],
                e["debit"], e["credit"], e["running_balance"], e["category"],
                "YES" if e["needs_confirmation"] else "No", e["counterparty_ledger"],
                e["recon_status"], e["recon_notes"],
            ])
        for ci in range(1, len(headers) + 1):
            tws.column_dimensions[get_column_letter(ci)].width = 34 if ci == 3 else 16

        if missing_books:
            mws = wb.create_sheet("MISSING_IN_STATEMENT")
            mws.append(["Record Type", "Party", "Invoice No", "Invoice Date", "Total Amount"])
            for b in missing_books:
                mws.append([b["record_type"], b["party_name"], b["invoice_number"], b["invoice_date"], b["invoice_total"]])

        safe_id = sanitize_folder_name(cid, 20).upper()
        safe_name = sanitize_folder_name(cname, 45)
        rp = stmt["return_period"]
        c_dir = self.paths.client_documents_dir / f"{safe_id}_{safe_name}" / rp / "09_PROCESSED_RECORDS"
        c_dir.mkdir(parents=True, exist_ok=True)
        client_report = c_dir / f"{cid}_{rp}_BANK_RECON_REPORT.xlsx"
        wb.save(client_report)

        self.paths.bank_statements_dir.mkdir(parents=True, exist_ok=True)
        central_report = self.paths.bank_statements_dir / f"{cid}_{rp}_BANK_RECON_REPORT.xlsx"
        wb.save(central_report)
        return [str(client_report), str(central_report)]
