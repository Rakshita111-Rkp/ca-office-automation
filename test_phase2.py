"""Comprehensive Phase 2 end-to-end test suite."""

from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

import openpyxl

from app.config import AppPaths, AppSettings
from app.gmail_collector import CollectedItem
from app.gst_portal_assistant import validate_gstr1_json_structure
from app.gst_utils import compute_gstin_checksum, mmmyy_to_fy, mmmyy_to_mmyyyy, validate_gstin
from app.gst_validator import GST_REVIEW_COLUMNS
from app.phase2_engine import Phase2Engine
from app.sync_engine import SyncEngine
from test_suite import _make_text_pdf, _make_xlsx


def _valid_gstin(prefix14: str) -> str:
    return prefix14 + compute_gstin_checksum(prefix14)


def run_phase2_tests() -> None:
    tmp_base = Path(tempfile.mkdtemp(prefix="ca_phase2_test_"))
    try:
        root = tmp_base / "CA_OFFICE_AUTOMATION"
        inbox = tmp_base / "dummy_inputs"
        inbox.mkdir(parents=True)

        paths = AppPaths(root)
        settings = AppSettings(auto_backup_on_sync=False)
        engine = SyncEngine(paths, settings)
        engine.initialize_environment()
        p2 = Phase2Engine(paths, engine.db, engine.folder_mgr, engine.audit)

        # Compute mathematically valid test GSTINs (mod-36 checksum!)
        cl1_gstin = _valid_gstin("27AABCS1234F1Z")
        cl2_gstin = _valid_gstin("24AADFP5678K1Z")
        cust_mh_gstin = _valid_gstin("27AAACR9999B1Z")
        sup_mh_gstin = _valid_gstin("27BBBBB1111C1Z")
        sup_dl_gstin = _valid_gstin("07CCCCC2222D1Z")
        bad_gstin = "27ABCDE1234F1Z" + ("9" if compute_gstin_checksum("27ABCDE1234F1Z") != "9" else "8")  # Guaranteed wrong check digit

        # Test 1: GSTIN checksum & period utilities
        assert validate_gstin(cl1_gstin)[0] is True
        assert validate_gstin(bad_gstin)[0] is False
        assert mmmyy_to_mmyyyy("DEC26") == "122026"
        assert mmmyy_to_fy("DEC26") == "FY2026-27"
        assert mmmyy_to_fy("JAN27") == "FY2026-27"
        assert mmmyy_to_fy("APR27") == "FY2027-28"
        print("[PASS] 1. GSTIN mod-36 checksum & FY/MMYYYY utilities verified.")

        # Set real checksum-valid GSTINs on dummy clients CL001 & CL002
        engine.client_mgr.add_or_update_client({
            "client_id": "CL001", "client_name": "Sharma Traders Pvt Ltd",
            "gstin": cl1_gstin, "email_address": "accounts@sharmatraders.example.com", "status": "Active",
        })
        engine.client_mgr.add_or_update_client({
            "client_id": "CL002", "client_name": "Patel Electronics LLP",
            "gstin": cl2_gstin, "email_address": "billing@patelelectronics.example.com", "status": "Active",
        })

        # Create realistic dummy Phase 2 documents for CL001 (DEC26) + CL002 (DEC26) to prove ZERO mixing!
        s1 = _make_text_pdf(inbox / "CL1_Sales_B2B.pdf", [
            "TAX INVOICE",
            "Seller: Sharma Traders Pvt Ltd",
            f"GSTIN: {cl1_gstin}",
            "Invoice No: ST-001",
            "Invoice Date: 15-12-2026",
            "Place of Supply: 27-Maharashtra",
            "HSN: 8471",
            "Bill To: Omega Retail Pvt Ltd",
            f"GSTIN: {cust_mh_gstin}",
            "Taxable Value: Rs. 100000.00",
            "CGST: Rs. 9000.00",
            "SGST: Rs. 9000.00",
            "Grand Total: Rs. 118000.00",
        ])
        s2_bad_math = _make_text_pdf(inbox / "CL1_Sales_BadMath.pdf", [
            "TAX INVOICE",
            "Seller: Sharma Traders Pvt Ltd",
            f"GSTIN: {cl1_gstin}",
            "Invoice No: ST-002",
            "Invoice Date: 18-12-2026",
            "Place of Supply: 27-Maharashtra",
            "Bill To: Local Walkin Customer",
            "Taxable Value: Rs. 50000.00",
            "IGST: Rs. 9000.00",  # Wrong head for intra-state!
            "Grand Total: Rs. 65000.00",  # Arithmetic mismatch (should be 59000)!
        ])
        p1 = _make_text_pdf(inbox / "CL1_Purchase_1.pdf", [
            "TAX INVOICE",
            "Supplier: Bharat Raw Materials",
            f"GSTIN: {sup_mh_gstin}",
            "Invoice No: BRM-101",
            "Invoice Date: 12-12-2026",
            "Bill To: Sharma Traders Pvt Ltd",
            f"GSTIN: {cl1_gstin}",
            "Taxable Value: Rs. 40000.00",
            "CGST: Rs. 3600.00",
            "SGST: Rs. 3600.00",
            "Grand Total: Rs. 47200.00",
        ])
        p2_blocked_itc = _make_text_pdf(inbox / "CL1_Purchase_Restaurant.pdf", [
            "TAX INVOICE",
            "Supplier: Grand Restaurant Catering",
            f"GSTIN: {sup_dl_gstin}",
            "Invoice No: REST-55",
            "Invoice Date: 20-12-2026",
            "Bill To: Sharma Traders Pvt Ltd",
            f"GSTIN: {cl1_gstin}",
            "Taxable Value: Rs. 10000.00",
            "IGST: Rs. 1800.00",
            "Grand Total: Rs. 11800.00",
        ])
        bank1 = _make_xlsx(inbox / "CL1_HDFC_DEC26.xlsx", [
            ["HDFC Bank Statement of Account"],
            ["Account Holder", "Sharma Traders Pvt Ltd"],
            ["IFSC", "HDFC0001234"],
            ["Statement Period", "December 2026"],
            ["Date", "Description", "Debit", "Credit", "Balance"],
            ["05-12-2026", "NEFT Omega Retail", "", "118000", "618000"],
            ["12-12-2026", "RTGS Bharat Raw Materials", "47200", "", "570800"],
            ["Opening Balance", "500000", "Closing Balance", "570800"],
        ])
        # Separate CL002 doc — MUST NEVER appear in CL001's reports!
        cl2_sale = _make_text_pdf(inbox / "CL2_Sales_Only.pdf", [
            "TAX INVOICE",
            "Seller: Patel Electronics LLP",
            f"GSTIN: {cl2_gstin}",
            "Invoice No: PE-900",
            "Invoice Date: 14-12-2026",
            "Place of Supply: 24-Gujarat",
            "Bill To: Gujarat Buyer",
            "Taxable Value: Rs. 200000.00",
            "CGST: Rs. 18000.00",
            "SGST: Rs. 18000.00",
            "Grand Total: Rs. 236000.00",
        ])

        # Official-format sample GSTR-2B JSON for CL001 DEC26
        gstr2b_json = inbox / "GSTR2B_CL001_DEC26.json"
        gstr2b_json.write_text(json.dumps({
            "data": {
                "gstin": cl1_gstin,
                "rtnprd": "122026",
                "docdata": {
                    "b2b": [
                        {
                            "ctin": sup_mh_gstin,
                            "trdnm": "Bharat Raw Materials",
                            "inv": [
                                {
                                    "inum": "BRM-101",
                                    "dt": "12-12-2026",
                                    "val": 47200.0,
                                    "txval": 40000.0,
                                    "cgst": 3600.0,
                                    "sgst": 3600.0,
                                    "igst": 0.0,
                                    "cess": 0.0,
                                    "itcavl": "Y",
                                }
                            ],
                        },
                        {
                            "ctin": sup_dl_gstin,
                            "trdnm": "Missing Supplier Pvt Ltd",
                            "inv": [
                                {
                                    "inum": "MISS-777",
                                    "dt": "22-12-2026",
                                    "val": 11800.0,
                                    "txval": 10000.0,
                                    "cgst": 0.0,
                                    "sgst": 0.0,
                                    "igst": 1800.0,
                                    "cess": 0.0,
                                    "itcavl": "Y",
                                }
                            ],
                        },
                    ]
                },
            }
        }), encoding="utf-8")

        items = [
            CollectedItem("Gmail", "gm:1", "m1", "a1", "accounts@sharmatraders.example.com", "2026-12-30", s1.name, s1, sender_email="accounts@sharmatraders.example.com"),
            CollectedItem("Gmail", "gm:2", "m2", "a2", "accounts@sharmatraders.example.com", "2026-12-30", s2_bad_math.name, s2_bad_math, sender_email="accounts@sharmatraders.example.com"),
            CollectedItem("Gmail", "gm:3", "m3", "a3", "accounts@sharmatraders.example.com", "2026-12-30", p1.name, p1, sender_email="accounts@sharmatraders.example.com"),
            CollectedItem("Gmail", "gm:4", "m4", "a4", "accounts@sharmatraders.example.com", "2026-12-30", p2_blocked_itc.name, p2_blocked_itc, sender_email="accounts@sharmatraders.example.com"),
            CollectedItem("Google Drive", "gd:1", "f1", "", "Drive/Sharma", "2026-12-30", bank1.name, bank1, drive_folder_id="DUMMY", drive_folder_path="CL001"),
            CollectedItem("Gmail", "gm:5", "m5", "a5", "billing@patelelectronics.example.com", "2026-12-30", cl2_sale.name, cl2_sale, sender_email="billing@patelelectronics.example.com"),
        ]
        sres = engine.run_sync(trigger_type="test", include_gmail=False, include_drive=False, extra_items=items)
        assert sres.downloaded == 6

        # Test 2: Run full Phase 2 monthly workflow for CL001 (DEC26)
        wf = p2.run_monthly_workflow("CL001", "DEC26", gstr2b_file=gstr2b_json)
        counts = wf["extraction"]["counts"]
        assert counts["SALES"] == 2
        assert counts["PURCHASE"] == 2
        assert counts["BANK_TXNS"] == 2
        print(f"[PASS] 2. Structured data extraction verified: {counts}")

        # Test 3: Client isolation (CL001 MUST NOT include CL002's PE-900 invoice!)
        cl1_sales = engine.db.get_extracted_records("CL001", "DEC26", record_type="SALES")
        assert all(r["invoice_number"] != "PE-900" for r in cl1_sales)
        assert len(cl1_sales) == 2
        print("[PASS] 3. Strict client isolation verified (CL001 never sees CL002 data).")

        # Test 4: Validation caught arithmetic mismatch, wrong GST head, AND Sec 17(5) blocked ITC!
        issues = {i["detected_issue"] for i in engine.db.get_gst_validation_issues("CL001", "DEC26")}
        assert "Arithmetic / Tax Total Mismatch" in issues, f"Got: {issues}"
        assert "Possible Wrong GST Classification" in issues, f"Got: {issues}"
        assert "Potential ITC Eligibility Issue" in issues, f"Got: {issues}"
        wb_rev = openpyxl.load_workbook(wf["validation"]["master_report"], data_only=True)
        assert [c.value for c in wb_rev["GST_REVIEW_REPORT"][1]] == GST_REVIEW_COLUMNS
        wb_rev.close()
        print(f"[PASS] 4. GST Validation & GST_REVIEW_REPORT.xlsx verified: {sorted(issues)}")

        # Test 5: GSTR-2B Reconciliation
        recon_stats = wf["reconciliation"]["stats"]
        assert recon_stats["Matched"] == 1  # BRM-101 matched!
        assert recon_stats["Books Only (Not in GSTR-2B)"] == 1  # REST-55 not in 2B!
        assert recon_stats["GSTR-2B Only (Not in Books)"] == 1  # MISS-777 only in 2B!
        assert Path(wf["reconciliation"]["report_path"]).exists()
        print(f"[PASS] 5. GSTR-2B Reconciliation verified: {recon_stats}")

        # Test 6: GSTR-1 JSON schema check + Excel draft
        g1_json = wf["gstr1"]["json_path"]
        ok_j, j_errs = validate_gstr1_json_structure(g1_json)
        assert ok_j, f"GSTR-1 JSON validation errors: {j_errs}"
        payload = json.loads(Path(g1_json).read_text(encoding="utf-8"))
        assert payload["gstin"] == cl1_gstin
        assert payload["fp"] == "122026"
        assert "b2b" in payload and "b2cs" in payload and "hsn" in payload and "doc_issue" in payload
        assert Path(wf["gstr1"]["excel_path"]).exists()
        print("[PASS] 6. GSTR-1 Draft Excel & GSTN-schema-aligned JSON verified.")

        # Test 7: GSTR-3B conservative draft (blocked restaurant ITC NOT auto-claimed!)
        g3_itc = wf["gstr3b"]["eligible_itc"]
        assert g3_itc["cgst"] == 3600.0 and g3_itc["sgst"] == 3600.0 and g3_itc["igst"] == 0.0
        assert Path(wf["gstr3b"]["excel_path"]).exists()
        print(f"[PASS] 7. GSTR-3B Conservative Draft verified (only matched eligible ITC claimed: {g3_itc}).")

        # Test 8: GSTR-9 Annual Draft
        g9 = p2.returns.prepare_gstr9(p2._get_client("CL001"), "FY2026-27")
        assert g9["annual_sales_taxable"] == 150000.0
        assert Path(g9["excel_path"]).exists()
        print(f"[PASS] 8. GSTR-9 FY2026-27 Annual Draft verified ({g9['annual_sales_taxable']}).")

        # Test 9: Portal Checklist & Human Approval Gates (NEVER auto-filed!)
        assert Path(wf["checklist_path"]).exists()
        st_before = [s for s in engine.db.get_gst_return_statuses("CL001", "FY2026-27", "DEC26") if s["return_type"] == "GSTR1"][0]
        assert st_before["approval_status"] == "Pending Approval"
        assert st_before["filing_status"] == "Not Filed"
        p2.portal.record_approval("CL001", "FY2026-27", "DEC26", "GSTR1", "CA Partner")
        p2.portal.confirm_portal_upload("CL001", "FY2026-27", "DEC26", "GSTR1", "REF-TEST-123")
        p2.portal.confirm_return_filed("CL001", "FY2026-27", "DEC26", "GSTR1", "AA271226000123X")
        st_after = [s for s in engine.db.get_gst_return_statuses("CL001", "FY2026-27", "DEC26") if s["return_type"] == "GSTR1"][0]
        assert st_after["approval_status"] == "Approved by CA"
        assert st_after["portal_upload_status"] == "Uploaded - Confirmed"
        assert st_after["filing_status"] == "Filed - Confirmed"
        print("[PASS] 9. Portal checklist & human approval/upload/filing confirmation gates verified.")

        # Test 10: Upgraded 8-tab GUI smoke test
        from app.gui import CAOfficeApp
        app = CAOfficeApp(engine)
        app.update_idletasks()
        tabs = [app.notebook.tab(i, "text").strip() for i in range(app.notebook.index("end"))]
        assert "Accounting Data" in tabs and "GST Returns & 2B" in tabs and len(tabs) >= 8
        app.destroy()
        print(f"[PASS] 10. Upgraded 8-tab Desktop GUI verified: {tabs}")

        print("\nALL 10 PHASE 2 TESTS PASSED SUCCESSFULLY!")
    finally:
        shutil.rmtree(tmp_base, ignore_errors=True)


if __name__ == "__main__":
    run_phase2_tests()
