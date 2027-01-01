"""Complete Phase 2 End-to-End GST Workflow Test (isolated dummy data ONLY).

Simulates Steps 1-11:
  1. Client documents entering the system
  2. Document classification
  3. Accounting information extraction
  4. GST validation
  5. Duplicate detection
  6. GSTR-2B reconciliation
  7. GSTR-1 preparation (Excel + JSON w/ hsn_b2b/hsn_b2c val & doc_issue)
  8. GSTR-3B preparation (conservative ITC exclusion)
  9. GSTR-9 annual preparation
 10. Excel drafts & GST_REVIEW_REPORT.xlsx generation
 11. Missing-document, mismatch, and human approval safeguards
"""

from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

import openpyxl

from app.config import AppPaths, AppSettings
from app.gmail_collector import CollectedItem
from app.gst_portal_assistant import validate_gstr1_json_structure
from app.gst_utils import compute_gstin_checksum
from app.phase2_engine import Phase2Engine
from app.sync_engine import SyncEngine
from test_suite import _make_docx, _make_text_pdf, _make_xlsx


def _vg(p14: str) -> str:
    return p14 + compute_gstin_checksum(p14)


def run_e2e_phase2() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ca_p2_e2e_"))
    try:
        root = tmp / "CA_OFFICE_AUTOMATION"
        inbox = tmp / "incoming"
        inbox.mkdir(parents=True)

        paths = AppPaths(root)
        engine = SyncEngine(paths, AppSettings(auto_backup_on_sync=False))
        engine.initialize_environment()
        p2 = Phase2Engine(paths, engine.db, engine.folder_mgr, engine.audit)

        cl_gstin = _vg("27AABCE5555F1Z")
        b2b_mh = _vg("27AAACR9999B1Z")
        b2b_ka = _vg("29AADCB1111C1Z")
        sup_mh = _vg("27BBBBB1111C1Z")
        sup_dl = _vg("07CCCCC2222D1Z")
        bad_gstin = "27ABCDE1234F1Z" + ("9" if compute_gstin_checksum("27ABCDE1234F1Z") != "9" else "8")

        engine.client_mgr.add_or_update_client({
            "client_id": "CL_E2E",
            "client_name": "E2E Pilot Dummy LLP",
            "gstin": cl_gstin,
            "email_address": "pilot@dummy-e2e.example.com",
            "status": "Active",
        })
        client = p2._get_client("CL_E2E")

        # --- Realistic dummy incoming documents ---
        # 1. B2B INTRA Sale (with HSN 998314)
        s_b2b_intra = _make_text_pdf(inbox / "E2E_Sale_B2B_Intra.pdf", [
            "TAX INVOICE", "Seller: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Invoice No: E2E-1", "Invoice Date: 05-12-2026", "Place of Supply: 27-Maharashtra",
            "HSN: 998314", "Bill To: Omega Retail Pvt Ltd", f"GSTIN: {b2b_mh}",
            "Taxable Value: Rs. 50000.00", "CGST: Rs. 4500.00", "SGST: Rs. 4500.00", "Grand Total: Rs. 59000.00",
        ])
        # 2. B2B INTER Sale (with HSN 998314)
        s_b2b_inter = _make_text_pdf(inbox / "E2E_Sale_B2B_Inter.pdf", [
            "TAX INVOICE", "Seller: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Invoice No: E2E-2", "Invoice Date: 08-12-2026", "Place of Supply: 29-Karnataka",
            "HSN: 998314", "Bill To: Mysore Tech Pvt Ltd", f"GSTIN: {b2b_ka}",
            "Taxable Value: Rs. 30000.00", "IGST: Rs. 5400.00", "Grand Total: Rs. 35400.00",
        ])
        # 3. B2C Small INTRA Sale (missing HSN -> must be flagged!)
        s_b2c_missing_hsn = _make_text_pdf(inbox / "E2E_Sale_B2C_NoHSN.pdf", [
            "TAX INVOICE", "Seller: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Invoice No: E2E-3", "Invoice Date: 10-12-2026", "Place of Supply: 27-Maharashtra",
            "Bill To: Walkin Retail Customer",
            "Taxable Value: Rs. 10000.00", "CGST: Rs. 900.00", "SGST: Rs. 900.00", "Grand Total: Rs. 11800.00",
        ])
        # 4. Duplicate file (exact SHA-256 copy of s_b2b_intra)
        s_dup_exact = inbox / "E2E_Sale_B2B_Intra_Resent.pdf"
        shutil.copy2(s_b2b_intra, s_dup_exact)
        # 5. Bad-math Sale (missing date? no, wrong tax total + bad GSTIN!)
        s_bad = _make_text_pdf(inbox / "E2E_Sale_BadMath.pdf", [
            "TAX INVOICE", "Seller: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Invoice No: E2E-4", "Invoice Date: 12-12-2026", "Place of Supply: 27-Maharashtra",
            "HSN: 8471", "Bill To: Faulty Buyer", f"GSTIN: {bad_gstin}",
            "Taxable Value: Rs. 20000.00", "CGST: Rs. 1800.00", "SGST: Rs. 1800.00", "Grand Total: Rs. 25000.00",
        ])
        # 6. Credit Note (B2B)
        s_cn = _make_text_pdf(inbox / "E2E_CreditNote_1.pdf", [
            "CREDIT NOTE", "Seller: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Invoice No: CN-1", "Invoice Date: 14-12-2026", "Place of Supply: 27-Maharashtra",
            "HSN: 998314", "Bill To: Omega Retail Pvt Ltd", f"GSTIN: {b2b_mh}",
            "Taxable Value: Rs. 5000.00", "CGST: Rs. 450.00", "SGST: Rs. 450.00", "Grand Total: Rs. 5900.00",
        ])
        # 7. Matched Purchase Invoice (in GSTR-2B)
        p_matched = _make_text_pdf(inbox / "E2E_Pur_Matched.pdf", [
            "TAX INVOICE", "Supplier: Bharat Raw Materials", f"GSTIN: {sup_mh}",
            "Invoice No: BRM-501", "Invoice Date: 06-12-2026", "Place of Supply: 27-Maharashtra",
            "Bill To: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Taxable Value: Rs. 40000.00", "CGST: Rs. 3600.00", "SGST: Rs. 3600.00", "Grand Total: Rs. 47200.00",
        ])
        # 8. Unmatched Purchase Invoice (missing supplier GSTIN -> flagged!)
        p_unmatched = _make_text_pdf(inbox / "E2E_Pur_NoGSTIN.pdf", [
            "TAX INVOICE", "Supplier: Local Unreg Trader",
            "Invoice No: LUT-99", "Invoice Date: 16-12-2026",
            "Bill To: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Taxable Value: Rs. 5000.00", "Grand Total: Rs. 5000.00",
        ])
        # 9. Blocked ITC Expense (restaurant / catering)
        p_blocked = _make_text_pdf(inbox / "E2E_Pur_Restaurant.pdf", [
            "TAX INVOICE", "Supplier: Royal Restaurant Catering", f"GSTIN: {sup_dl}",
            "Invoice No: RRC-12", "Invoice Date: 18-12-2026",
            "Bill To: E2E Pilot Dummy LLP", f"GSTIN: {cl_gstin}",
            "Taxable Value: Rs. 6000.00", "IGST: Rs. 1080.00", "Grand Total: Rs. 7080.00",
        ])
        # 10. Official-format GSTR-2B JSON (BRM-501 matched + MISS-888 missing in books!)
        g2b_path = inbox / "GSTR2B_E2E_DEC26.json"
        g2b_path.write_text(json.dumps({
            "data": {
                "gstin": cl_gstin,
                "rtnprd": "122026",
                "docdata": {
                    "b2b": [
                        {
                            "ctin": sup_mh, "trdnm": "Bharat Raw Materials",
                            "inv": [{"inum": "BRM-501", "dt": "06-12-2026", "val": 47200.0, "txval": 40000.0, "cgst": 3600.0, "sgst": 3600.0, "igst": 0.0, "cess": 0.0, "itcavl": "Y"}],
                        },
                        {
                            "ctin": sup_dl, "trdnm": "Missing Docs Supplier",
                            "inv": [{"inum": "MISS-888", "dt": "22-12-2026", "val": 11800.0, "txval": 10000.0, "cgst": 0.0, "sgst": 0.0, "igst": 1800.0, "cess": 0.0, "itcavl": "Y"}],
                        },
                    ]
                },
            }
        }), encoding="utf-8")

        # --- Step 1 & 2 & 5: Collect, Classify & Deduplicate ---
        items = [
            CollectedItem("Gmail", "gm:1", "m1", "a1", "pilot@dummy-e2e.example.com", "2026-12-30", s_b2b_intra.name, s_b2b_intra, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Gmail", "gm:2", "m2", "a2", "pilot@dummy-e2e.example.com", "2026-12-30", s_b2b_inter.name, s_b2b_inter, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Gmail", "gm:3", "m3", "a3", "pilot@dummy-e2e.example.com", "2026-12-30", s_b2c_missing_hsn.name, s_b2c_missing_hsn, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Google Drive", "gd:dup", "f1", "", "Drive/E2E", "2026-12-30", s_dup_exact.name, s_dup_exact, drive_folder_id="DUMMY", drive_folder_path="CL_E2E"),
            CollectedItem("Gmail", "gm:4", "m4", "a4", "pilot@dummy-e2e.example.com", "2026-12-30", s_bad.name, s_bad, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Gmail", "gm:5", "m5", "a5", "pilot@dummy-e2e.example.com", "2026-12-30", s_cn.name, s_cn, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Gmail", "gm:6", "m6", "a6", "pilot@dummy-e2e.example.com", "2026-12-30", p_matched.name, p_matched, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Gmail", "gm:7", "m7", "a7", "pilot@dummy-e2e.example.com", "2026-12-30", p_unmatched.name, p_unmatched, sender_email="pilot@dummy-e2e.example.com"),
            CollectedItem("Gmail", "gm:8", "m8", "a8", "pilot@dummy-e2e.example.com", "2026-12-30", p_blocked.name, p_blocked, sender_email="pilot@dummy-e2e.example.com"),
        ]
        sync_res = engine.run_sync(trigger_type="test", include_gmail=False, include_drive=False, extra_items=items)
        assert sync_res.downloaded == 8, f"Expected 8 saved (1 dup skipped), got {sync_res.downloaded}"
        assert sync_res.duplicates == 1

        # --- Steps 3, 4, 6, 7, 8, 10, 11: Full Phase 2 Monthly Workflow ---
        wf = p2.run_monthly_workflow("CL_E2E", "DEC26", gstr2b_file=g2b_path)
        assert wf["extraction"]["counts"]["SALES"] == 5
        assert wf["extraction"]["counts"]["PURCHASE"] == 3

        # Validation caught bad GSTIN, bad math, missing supplier GSTIN, blocked Sec 17(5) ITC
        v_issues = {i["detected_issue"] for i in engine.db.get_gst_validation_issues("CL_E2E", "DEC26")}
        assert "Invalid Counterparty GSTIN" in v_issues
        assert "Arithmetic / Tax Total Mismatch" in v_issues
        assert "Missing Supplier GSTIN" in v_issues
        assert "Potential ITC Eligibility Issue" in v_issues

        # GSTR-2B reconciliation
        rs = wf["reconciliation"]["stats"]
        assert rs["Matched"] == 1
        assert rs["Books Only (Not in GSTR-2B)"] == 2  # LUT-99 + RRC-12
        assert rs["GSTR-2B Only (Not in Books)"] == 1  # MISS-888

        # GSTR-1 JSON checks (incl. new hsn.val field!)
        g1_payload = wf["gstr1"]["payload"]
        assert "hsn_b2b" in g1_payload["hsn"]
        assert all("val" in h for h in g1_payload["hsn"]["hsn_b2b"])
        assert wf["gstr1"]["missing_hsn_count"] == 1  # E2E-3 caught & NOT invented!
        assert wf["gstr1"]["hsn_reconciliation"]["b2c"]["balanced"] is False
        g1_issues = {i["detected_issue"] for i in wf["gstr1"]["validation_issues"]}
        assert "Missing HSN/SAC Code" in g1_issues

        # GSTR-3B conservative draft: only BRM-501 matched ITC (3600 CGST + 3600 SGST), NOT restaurant IGST 1080!
        assert wf["gstr3b"]["eligible_itc"]["cgst"] == 3600.0
        assert wf["gstr3b"]["eligible_itc"]["sgst"] == 3600.0
        assert wf["gstr3b"]["eligible_itc"]["igst"] == 0.0

        # Step 9: GSTR-9 Annual Draft
        g9 = p2.returns.prepare_gstr9(client, "FY2026-27")
        assert Path(g9["excel_path"]).exists()

        # Verify ALL outputs exist & filing remains strictly blocked/pending human approval!
        assert Path(wf["gstr1"]["excel_path"]).exists()
        assert Path(wf["gstr1"]["json_path"]).exists()
        assert Path(wf["gstr3b"]["excel_path"]).exists()
        assert Path(wf["reconciliation"]["report_path"]).exists()
        assert Path(wf["validation"]["master_report"]).exists()
        assert Path(wf["checklist_path"]).exists()
        statuses = engine.db.get_gst_return_statuses("CL_E2E", "FY2026-27", "DEC26")
        assert all(s["filing_status"] == "Not Filed" for s in statuses)
        assert all(s["portal_upload_status"] == "Not Uploaded" for s in statuses)

        print("END-TO-END PHASE 2 WORKFLOW TEST PASSED!")
        print(f"  Sync: saved={sync_res.downloaded}, dup={sync_res.duplicates}")
        print(f"  Extracted: {wf['extraction']['counts']}")
        print(f"  Validation issues: {sorted(v_issues)}")
        print(f"  GSTR-1 issues: {sorted(g1_issues)}")
        print(f"  GSTR-2B stats: {rs}")
        print(f"  GSTR-3B eligible ITC: {wf['gstr3b']['eligible_itc']}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def test_e2e_phase2():
    """Pytest entry point."""
    run_e2e_phase2()


if __name__ == "__main__":
    run_e2e_phase2()
