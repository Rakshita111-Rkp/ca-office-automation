"""Comprehensive Phase 3 (TallyPrime XML Integration) & Phase 4 (Bank Statement Automation) test suite.

Spins up a real local mock HTTP TallyPrime XML server on an ephemeral port to verify
actual HTTP transport, XML parsing, company mismatch blocking, missing ledger blocking,
error capture, retry flow, and duplicate prevention end-to-end.
"""

from __future__ import annotations

import csv
import shutil
import tempfile
import threading
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

import openpyxl

from app.bank_processor import BankStatementProcessor
from app.bank_reconciler import BankReconciler
from app.config import AppPaths, AppSettings
from app.db_migrations import (
    apply_migrations,
    get_current_schema_version,
    restore_database_from_backup,
    rollback_last_migration,
)
from app.gmail_collector import CollectedItem
from app.gst_utils import compute_gstin_checksum
from app.phase2_engine import Phase2Engine
from app.security import ensure_safe_path_within, mask_account_number, redact_sensitive_text
from app.sync_engine import SyncEngine
from app.tally_manager import TallyManager
from test_suite import _make_text_pdf, _make_xlsx


class _MockTallyState:
    def __init__(self, company_name: str, ledgers: list[str]) -> None:
        self.company_name = company_name
        self.ledgers = ledgers
        self.fail_next_vnum: str = ""
        self.received_vouchers: list[str] = []
        self.vch_counter = 100


def _start_mock_tally_server(state: _MockTallyState):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format, *args):
            return  # Keep test output clean

        def do_POST(self):
            length = int(self.headers.get("Content-Length", "0"))
            body = self.rfile.read(length).decode("utf-8", errors="replace")
            if "List of Companies" in body:
                xml = (
                    "<ENVELOPE><BODY><DATA><COLLECTION>"
                    f'<COMPANY NAME="{state.company_name}"><NAME>{state.company_name}</NAME>'
                    "<GUID>GUID-SHARMA-001</GUID><BOOKSFROM>20260401</BOOKSFROM></COMPANY>"
                    "</COLLECTION></DATA></BODY></ENVELOPE>"
                )
            elif "CA_LEDGER_LIST" in body:
                items = "".join(
                    f'<LEDGER NAME="{ld}"><NAME>{ld}</NAME><PARENT>General</PARENT></LEDGER>'
                    for ld in state.ledgers
                )
                xml = f"<ENVELOPE><BODY><DATA><COLLECTION>{items}</COLLECTION></DATA></BODY></ENVELOPE>"
            elif "Import Data" in body:
                root = ET.fromstring(body)
                vnum = root.findtext(".//VOUCHERNUMBER") or ""
                if state.fail_next_vnum and vnum == state.fail_next_vnum:
                    state.fail_next_vnum = ""
                    xml = (
                        "<RESPONSE><CREATED>0</CREATED><ALTERED>0</ALTERED><DELETED>0</DELETED>"
                        "<ERRORS>1</ERRORS><EXCEPTIONS>0</EXCEPTIONS>"
                        f"<LINEERROR>Voucher {vnum}: Simulated Tally period locked error.</LINEERROR></RESPONSE>"
                    )
                else:
                    state.vch_counter += 1
                    state.received_vouchers.append(vnum)
                    xml = (
                        "<RESPONSE><CREATED>1</CREATED><ALTERED>0</ALTERED><DELETED>0</DELETED>"
                        f"<ERRORS>0</ERRORS><EXCEPTIONS>0</EXCEPTIONS><LASTVCHID>{state.vch_counter}</LASTVCHID></RESPONSE>"
                    )
            else:
                xml = "<RESPONSE><ERRORS>1</ERRORS><LINEERROR>Unknown request</LINEERROR></RESPONSE>"

            data = xml.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/xml; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

    srv = HTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    return srv, port


def _valid_gstin(p14: str) -> str:
    return p14 + compute_gstin_checksum(p14)


def run_tests() -> None:
    tmp_base = Path(tempfile.mkdtemp(prefix="ca_p34_test_"))
    srv = None
    try:
        root = tmp_base / "CA_OFFICE_AUTOMATION"
        inbox = tmp_base / "inbox"
        inbox.mkdir(parents=True)

        # Test 1: Security helpers
        assert mask_account_number("50200012345678") == "XXXXXXXXXX5678"
        assert "secret123" not in redact_sensitive_text("client_secret=secret123 ya29.abcdefg12345678")
        try:
            ensure_safe_path_within(root, Path(r"C:\Windows\System32\notepad.exe"))
            raise AssertionError("Path traversal guard failed!")
        except ValueError:
            pass
        print("[PASS] 1. Security helpers (masking, redaction, path traversal guard) verified.")

        # Test 2: Initialize app + reversible DB migration + backup restore verification
        paths = AppPaths(root)
        engine = SyncEngine(paths, AppSettings(auto_backup_on_sync=False))
        engine.initialize_environment()
        assert get_current_schema_version(paths.db_file) == 2
        bk_files = list(paths.backups_dir.glob("pre_migration_v1_*.db"))
        assert len(bk_files) >= 1, "Pre-migration DB backup missing!"
        rb = rollback_last_migration(paths.db_file)
        assert rb and rb["version"] == 2
        assert get_current_schema_version(paths.db_file) == 1
        reapplied = apply_migrations(paths.db_file, paths.backups_dir)
        assert len(reapplied) == 1 and get_current_schema_version(paths.db_file) == 2
        # Test restore on isolated copy
        restore_copy = tmp_base / "restored_test.db"
        restore_database_from_backup(bk_files[0], restore_copy)
        assert restore_copy.exists() and restore_copy.stat().st_size > 0
        print("[PASS] 2. Versioned DB migrations, pre-migration backup, rollback & restore verified.")

        # Prepare CL001 client + valid invoices
        cl1_gstin = _valid_gstin("27AABCS1234F1Z")
        cust_gstin = _valid_gstin("27AAACR9999B1Z")
        sup_gstin = _valid_gstin("27BBBBB1111C1Z")
        engine.client_mgr.add_or_update_client({
            "client_id": "CL001", "client_name": "Sharma Traders Pvt Ltd",
            "gstin": cl1_gstin, "email_address": "accounts@sharmatraders.example.com",
            "tally_company_name": "Sharma Traders Pvt Ltd (2026-27)", "status": "Active",
        })
        sales_pdf = _make_text_pdf(inbox / "ST_Sale_001.pdf", [
            "TAX INVOICE", "Seller: Sharma Traders Pvt Ltd", f"GSTIN: {cl1_gstin}",
            "Invoice No: ST-101", "Invoice Date: 15-12-2026", "Place of Supply: 27-Maharashtra",
            "Bill To: Omega Retail Pvt Ltd", f"GSTIN: {cust_gstin}",
            "Taxable Value: Rs. 100000.00", "CGST: Rs. 9000.00", "SGST: Rs. 9000.00", "Grand Total: Rs. 118000.00",
        ])
        pur_pdf = _make_text_pdf(inbox / "ST_Pur_201.pdf", [
            "TAX INVOICE", "Supplier: Bharat Raw Materials", f"GSTIN: {sup_gstin}",
            "Invoice No: BRM-201", "Invoice Date: 12-12-2026", "Place of Supply: 27-Maharashtra",
            "Bill To: Sharma Traders Pvt Ltd", f"GSTIN: {cl1_gstin}",
            "Taxable Value: Rs. 40000.00", "CGST: Rs. 3600.00", "SGST: Rs. 3600.00", "Grand Total: Rs. 47200.00",
        ])
        engine.run_sync(trigger_type="test", include_gmail=False, include_drive=False, extra_items=[
            CollectedItem("Gmail", "gm:s1", "m1", "a1", "accounts@sharmatraders.example.com", "2026-12-30", sales_pdf.name, sales_pdf, sender_email="accounts@sharmatraders.example.com"),
            CollectedItem("Gmail", "gm:p1", "m2", "a2", "accounts@sharmatraders.example.com", "2026-12-30", pur_pdf.name, pur_pdf, sender_email="accounts@sharmatraders.example.com"),
        ])
        p2 = Phase2Engine(paths, engine.db, engine.folder_mgr, engine.audit)
        p2.extractor.extract_for_client_period(p2._get_client("CL001"), "DEC26")

        tally_mgr = TallyManager(paths, engine.db, engine.audit)

        # Test 3: Missing ledger mappings MUST block validation (never invent ledger names!)
        prep1 = tally_mgr.prepare_vouchers_from_extracted("CL001", "DEC26")
        assert prep1["created"] == 2
        vchs_unmapped = tally_mgr.get_vouchers(client_id="CL001")
        assert all(v["validation_status"] == "Failed" for v in vchs_unmapped)
        ok_ap, _ = tally_mgr.approve_voucher(vchs_unmapped[0]["id"], "CA")
        assert ok_ap is False, "Must NOT allow approving voucher that failed validation!"
        print("[PASS] 3. Unmapped ledgers strictly blocked validation & approval (zero invented ledgers).")

        # Map exact real ledger names & re-prepare
        for k, lname in [
            ("SALES_DEFAULT", "GST Sales 18%"),
            ("PURCHASE_DEFAULT", "GST Purchases 18%"),
            ("CGST_OUTPUT", "Output CGST"),
            ("SGST_OUTPUT", "Output SGST"),
            ("CGST_INPUT", "Input CGST"),
            ("SGST_INPUT", "Input SGST"),
            ("BANK_CHARGES", "Bank Charges"),
            ("INTEREST_INCOME", "Bank Interest Income"),
        ]:
            tally_mgr.set_ledger_mapping("CL001", k, lname)

        tally_mgr.prepare_vouchers_from_extracted("CL001", "DEC26")
        vchs_ok = tally_mgr.get_vouchers(client_id="CL001")
        assert all(v["validation_status"] == "Valid" for v in vchs_ok)
        assert all(v["xml_payload"].startswith("<ENVELOPE>") for v in vchs_ok)

        # Test 4: Wrong open Tally company MUST block import!
        mock_state = _MockTallyState(
            company_name="WRONG CLIENT COMPANY LTD",
            ledgers=["Omega Retail Pvt Ltd", "Bharat Raw Materials", "GST Sales 18%", "GST Purchases 18%", "Output CGST", "Output SGST", "Input CGST", "Input SGST", "HDFC Bank Current", "Bank Charges", "Bank Interest Income"],
        )
        srv, port = _start_mock_tally_server(mock_state)
        tally_mgr.save_connection_settings("CL001", "127.0.0.1", port, tally_company_name="Sharma Traders Pvt Ltd (2026-27)", financial_year="FY2026-27")
        for v in vchs_ok:
            ok_a, _ = tally_mgr.approve_voucher(v["id"], "CA Partner")
            assert ok_a is True

        blocked_res = tally_mgr.import_approved_vouchers("CL001", "DEC26")
        assert "NOT open" in blocked_res["error"] and blocked_res["imported"] == 0
        print("[PASS] 4. Cross-client Tally company mismatch strictly blocked import.")

        # Test 5: Correct company open -> test real HTTP XML import, simulated error capture, error Excel report, Retry, and Duplicate Prevention!
        mock_state.company_name = "Sharma Traders Pvt Ltd (2026-27)"
        mock_state.fail_next_vnum = "BRM-201"
        imp_res = tally_mgr.import_approved_vouchers("CL001", "DEC26")
        assert imp_res["imported"] == 1 and imp_res["failed"] == 1, f"Got: {imp_res}"
        assert (paths.tally_errors_dir / "TALLY_CONSOLIDATED_ERRORS.xlsx").exists()
        assert any("09_PROCESSED_RECORDS" in p for p in imp_res["report_paths"])

        # Retry ONLY failed -> BRM-201 succeeds on Attempt #2! ST-101 NOT re-imported!
        retry_res = tally_mgr.import_approved_vouchers("CL001", "DEC26", retry_failed_only=True)
        assert retry_res["imported"] == 1 and retry_res["failed"] == 0
        assert mock_state.received_vouchers.count("ST-101") == 1, "Duplicate import occurred!"
        assert mock_state.received_vouchers.count("BRM-201") == 1
        hist = tally_mgr.get_import_history("CL001")
        assert len(hist) == 3  # 1 success + 1 fail + 1 retry success
        print(f"[PASS] 5. Mock TallyPrime HTTP XML import, error report, retry & duplicate guard verified ({len(hist)} history records).")

        # Test 6: Phase 4 Bank Statement Automation (masked acct, Excel balanced, CSV Dr/Cr, unbalanced flag, digital PDF)
        bank_proc = BankStatementProcessor(paths, engine.db, engine.audit)
        acct_id = bank_proc.add_bank_account("CL001", "HDFC Current", "HDFC Bank", "50200099887766", "HDFC0001234", "HDFC Bank Current")
        accts = bank_proc.get_bank_accounts("CL001")
        assert accts[0]["account_number_masked"].endswith("7766") and "50200099887766" not in accts[0]["account_number_masked"]

        bank_xlsx = _make_xlsx(inbox / "HDFC_H2_2026.xlsx", [
            ["HDFC Bank Statement"],
            ["Opening Balance: 500000.00"],
            ["Txn Date", "Value Date", "Description", "Ref No", "Cheque No", "Debit", "Credit", "Balance"],
            ["15-12-2026", "15-12-2026", "NEFT CR Omega Retail ST-101", "UTR100001", "", "", "118000", "618000"],
            ["12-12-2026", "12-12-2026", "RTGS DR Bharat Raw Materials BRM-201", "UTR100002", "", "47200", "", "570800"],
            ["20-12-2026", "20-12-2026", "SMS Bank Charge", "", "", "118", "", "570682"],
            ["25-12-2026", "25-12-2026", "FD Interest Credit", "", "", "", "500", "571182"],
            ["Closing Balance: 571182.00"],
        ])
        b_res = bank_proc.import_statement("CL001", bank_xlsx, "DEC26", bank_account_id=acct_id)
        assert b_res["is_balanced"] == 1 and b_res["rows_extracted"] == 4

        # Duplicate statement blocked
        b_dup = bank_proc.import_statement("CL001", bank_xlsx, "DEC26", bank_account_id=acct_id)
        assert b_dup["status"] == "duplicate"

        # Unbalanced CSV with single Amount + Dr/Cr layout
        bad_csv = inbox / "Unbalanced.csv"
        with open(bad_csv, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["Opening Balance: 10000.00"])
            w.writerow(["Date", "Narration", "Amount", "Dr/Cr", "Balance"])
            w.writerow(["01-12-2026", "Misc payment", "2000", "DR", "8000"])
            w.writerow(["Closing Balance: 9999.00"])  # Intentionally wrong!
        bu_res = bank_proc.import_statement("CL001", bad_csv, "DEC26", bank_account_id=acct_id)
        assert bu_res["is_balanced"] == 0, "Failed to detect unbalanced bank statement!"

        # Digital PDF bank statement
        bank_pdf = _make_text_pdf(inbox / "Bank_Digital.pdf", [
            "ICICI Bank Statement",
            "Opening Balance: 10000.00",
            "05-12-2026 NEFT CR Customer 5000.00 15000.00",
            "08-12-2026 SMS Bank Charge 100.00 14900.00",
            "Closing Balance: 14900.00",
        ])
        bp_res = bank_proc.import_statement("CL001", bank_pdf, "DEC26", bank_account_id=acct_id)
        assert bp_res["rows_extracted"] == 2 and bp_res["is_balanced"] == 1
        print("[PASS] 6. Phase 4 multi-format bank imports (XLSX/CSV/PDF), masking, balance checks & dup guard verified.")

        # Test 7: Bank Reconciliation + Bank -> Tally voucher integration!
        recon = BankReconciler(paths, engine.db, engine.audit, bank_proc, tally_mgr)
        r_res = recon.reconcile_statement("CL001", b_res["statement_id"])
        assert r_res["stats"]["Matched"] == 2, f"Got: {r_res['stats']}"
        assert all(Path(p).exists() for p in r_res["report_paths"])

        q_res = recon.prepare_tally_vouchers_from_bank("CL001", b_res["statement_id"])
        assert q_res["created"] >= 2  # Bank Charges + Interest Income confirmed!
        # Approve & import queued bank vouchers straight into mock TallyPrime!
        for v in tally_mgr.get_vouchers(client_id="CL001"):
            if v["source_type"] == "BANK" and v["validation_status"] == "Valid":
                tally_mgr.approve_voucher(v["id"], "CA Partner")
        bi_res = tally_mgr.import_approved_vouchers("CL001", "DEC26")
        assert bi_res["imported"] >= 2 and bi_res["failed"] == 0
        print(f"[PASS] 7. Bank reconciliation & Bank->Tally XML import verified ({bi_res['imported']} bank vouchers posted to mock Tally).")

        # Test 8: 10-tab GUI smoke test
        from app.gui import CAOfficeApp
        app = CAOfficeApp(engine)
        app.update_idletasks()
        tabs = [app.notebook.tab(i, "text").strip() for i in range(app.notebook.index("end"))]
        assert "TallyPrime" in tabs and "Bank Automation" in tabs and len(tabs) == 10
        app.destroy()
        print(f"[PASS] 8. 10-tab Desktop GUI verified: {tabs}")

        print("\nALL 8 PHASE 3 + PHASE 4 TESTS PASSED SUCCESSFULLY!")
    finally:
        if srv:
            srv.shutdown()
            srv.server_close()
        shutil.rmtree(tmp_base, ignore_errors=True)


if __name__ == "__main__":
    run_tests()
