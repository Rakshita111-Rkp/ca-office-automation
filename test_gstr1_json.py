"""Targeted 16-case test suite for GSTR-1 JSON compatibility fix."""

from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

import openpyxl

from app.config import AppPaths, AppSettings
from app.gst_portal_assistant import validate_gstr1_json_structure
from app.gst_returns import B2CL_THRESHOLD, GSTReturnPreparer
from app.gst_utils import compute_gstin_checksum
from app.sync_engine import SyncEngine


def _vg(p14: str) -> str:
    return p14 + compute_gstin_checksum(p14)


def run_gstr1_tests() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ca_gstr1_fix_"))
    try:
        paths = AppPaths(tmp / "CA")
        engine = SyncEngine(paths, AppSettings(auto_backup_on_sync=False))
        engine.initialize_environment()
        prep = GSTReturnPreparer(paths, engine.db)

        assert B2CL_THRESHOLD == 100000.0, "B2CL threshold must be ₹1,00,000 per Notif 12/2024!"

        cl_gstin = _vg("27AABCS1234F1Z")
        b2b_gstin = _vg("27AAACR9999B1Z")
        b2b_inter_gstin = _vg("29AADCB1111C1Z")
        bad_gstin = "27ABCDE1234F1Z" + ("9" if compute_gstin_checksum("27ABCDE1234F1Z") != "9" else "8")

        engine.client_mgr.add_or_update_client({
            "client_id": "CL_T1",
            "client_name": "Dummy GSTR1 Test Co",
            "gstin": cl_gstin,
            "email_address": "dummy@example.com",
            "status": "Active",
        })
        client = next(c for c in engine.db.get_clients() if c["client_id"] == "CL_T1")

        def add_sale(doc_id: int, **kw):
            base = {
                "client_id": "CL_T1", "document_id": doc_id, "return_period": "DEC26",
                "financial_year": "FY2026-27", "record_type": "SALES", "doc_subtype": "INVOICE",
                "document_name": f"doc_{doc_id}.pdf", "party_name": "Party", "party_gstin": "",
                "invoice_number": f"ST-{doc_id}", "invoice_date": "15-12-2026",
                "place_of_supply": "27-Maharashtra", "nature_of_supply": "INTRA",
                "hsn_sac": "8471", "tax_rate": 18.0, "taxable_value": 10000.0,
                "cgst": 900.0, "sgst": 900.0, "igst": 0.0, "cess": 0.0, "invoice_total": 11800.0,
                "notes": "",
            }
            base.update(kw)
            engine.db.upsert_extracted_record(base)

        # 1. B2B invoices (series ST-, natural order ST-2 before ST-10!)
        add_sale(2, invoice_number="ST-2", party_gstin=b2b_gstin, hsn_sac="8471")
        add_sale(10, invoice_number="ST-10", party_gstin=b2b_inter_gstin, place_of_supply="29-Karnataka", nature_of_supply="INTER", hsn_sac="8517", cgst=0.0, sgst=0.0, igst=1800.0)
        # 2. B2C small (INTRA)
        add_sale(20, invoice_number="RET-1", hsn_sac="6109", taxable_value=5000.0, tax_rate=5.0, cgst=125.0, sgst=125.0, invoice_total=5250.0)
        # 3. B2CL (INTER unregistered > ₹1,00,000!)
        add_sale(30, invoice_number="RET-2", place_of_supply="24-Gujarat", nature_of_supply="INTER", hsn_sac="8471", taxable_value=120000.0, cgst=0.0, sgst=0.0, igst=21600.0, invoice_total=141600.0)
        # 4. Export invoice (WPAY)
        add_sale(40, invoice_number="EXP-1", doc_subtype="EXPORT", place_of_supply="96-Foreign", nature_of_supply="EXPORT", hsn_sac="998314", taxable_value=50000.0, cgst=0.0, sgst=0.0, igst=9000.0, invoice_total=59000.0)
        # 5. Credit note (registered B2B)
        add_sale(50, invoice_number="CN-1", doc_subtype="CREDIT_NOTE", party_gstin=b2b_gstin, hsn_sac="8471", taxable_value=2000.0, cgst=180.0, sgst=180.0, invoice_total=2360.0)
        # 6. Debit note (registered B2B)
        add_sale(60, invoice_number="DN-1", doc_subtype="DEBIT_NOTE", party_gstin=b2b_gstin, hsn_sac="8471", taxable_value=1000.0, cgst=90.0, sgst=90.0, invoice_total=1180.0)
        # 7. Cancelled invoice (Table 13 count ONLY, NOT in B2B/HSN!)
        add_sale(70, invoice_number="ST-3", party_gstin=b2b_gstin, notes="CANCELLED by client", taxable_value=99999.0, cgst=0.0, sgst=0.0, invoice_total=99999.0)
        # 8. Missing HSN/SAC invoice (must be FLAGGED, NOT silently skipped!)
        add_sale(80, invoice_number="RET-3", hsn_sac="", taxable_value=3000.0, cgst=270.0, sgst=270.0, invoice_total=3540.0)
        # 9. Duplicate invoice number + wrong tax head + bad math + bad GSTIN
        add_sale(90, invoice_number="ST-2", party_gstin=bad_gstin, nature_of_supply="INTRA", cgst=0.0, sgst=0.0, igst=1800.0, invoice_total=15000.0)
        # 10. Unregistered Credit Note (CDNUR -> flagged!)
        add_sale(100, invoice_number="CN-2", doc_subtype="CREDIT_NOTE", party_gstin="", hsn_sac="6109", taxable_value=500.0, cgst=45.0, sgst=45.0, invoice_total=590.0)

        res = prep.prepare_gstr1(client, "DEC26", write_review_report=True)
        payload = res["payload"]
        issues = {i["detected_issue"] for i in res["validation_issues"]}

        # Assertions across all 16 cases
        assert "version" not in payload  # Does NOT hardcode a stale version string!
        assert "b2b" in payload and len(payload["b2b"]) == 3  # 2 valid + 1 bad-gstin flagged!
        assert "b2cl" in payload and payload["b2cl"][0]["pos"] == "24"
        assert "b2cs" in payload and all("iamt" not in r for r in payload["b2cs"] if r["sply_ty"] == "INTRA")
        assert "exp" in payload and payload["exp"][0]["exp_typ"] == "WPAY"
        assert "cdnr" in payload and {nt["ntty"] for g in payload["cdnr"] for nt in g["nt"]} == {"C", "D"}

        # Table 12: separate hsn_b2b & hsn_b2c (NO legacy hsn.data!)
        assert "data" not in payload["hsn"]
        assert "hsn_b2b" in payload["hsn"] and "hsn_b2c" in payload["hsn"]
        assert len({h["hsn_sc"] for h in payload["hsn"]["hsn_b2b"]}) == 2  # 8471, 8517
        assert len({h["hsn_sc"] for h in payload["hsn"]["hsn_b2c"]}) == 3  # 6109, 8471, 998314
        # Services SAC 998314 gets 'NA' UQC automatically; goods HSNs do NOT invent UQC!
        sac_row = next(h for h in payload["hsn"]["hsn_b2c"] if h["hsn_sc"] == "998314")
        assert sac_row["uqc"] == "NA"
        assert res["missing_hsn_count"] == 1
        assert res["hsn_reconciliation"]["b2c"]["balanced"] is False  # Caught missing HSN ₹3,000!
        assert res["hsn_reconciliation"]["b2b"]["balanced"] is True   # B2B + CN(-2000) + DN(+1000) matches HSN!

        # Table 13 doc_issue: natural sort ST-2..ST-10, real cancel=1, separate doc_num 1/4/5!
        doc_dets = {blk["doc_num"]: blk["docs"] for blk in payload["doc_issue"]["doc_det"]}
        st_series = next(d for d in doc_dets[1] if d["from"] == "ST-2")
        assert st_series["to"] == "ST-10"  # NOT ST-3!
        assert st_series["totnum"] == 3 and st_series["cancel"] == 1 and st_series["net_issue"] == 2
        assert 4 in doc_dets and 5 in doc_dets  # Debit & Credit Notes separated!

        # Validation issue assertions
        expected_flags = {
            "Missing HSN/SAC Code",
            "Missing UQC",
            "Duplicate Invoice Number",
            "Invalid B2B Customer GSTIN",
            "Wrong Tax Head (INTRA has IGST)",
            "Tax Calculation / Total Mismatch",
            "Unregistered Credit/Debit Note (CDNUR)",
            "Export Shipping Bill Details Missing",
            "Missing Document Numbers in Series",
            "HSN B2C Reconciliation Mismatch",
        }
        missing_flags = expected_flags - issues
        assert not missing_flags, f"Missing expected flags: {missing_flags} (got {issues})"

        # Review Excel report written cleanly
        assert Path(res["review_report_path"]).exists()

        # Draft Excel workbook keeps all existing tabs + new tabs
        wb = openpyxl.load_workbook(res["excel_path"], data_only=True)
        for tab in ("SUMMARY", "B2B", "B2CL", "B2CS", "CDNR", "EXP", "HSN_SAC", "DOC_ISSUE"):
            assert tab in wb.sheetnames, f"Missing Excel tab {tab}"
        wb.close()

        # Enhanced validator catches legacy hsn.data & bad INTRA iamt & bad doc_issue
        ok_j, j_errs = validate_gstr1_json_structure(res["json_path"])
        assert not ok_j and any("bad" in e.lower() or "invalid" in e.lower() for e in j_errs)

        # Clean dataset reconciles 100% and passes validate_gstr1_json_structure!
        clean_dir = tmp / "CLEAN"
        cp = AppPaths(clean_dir)
        ce = SyncEngine(cp, AppSettings(auto_backup_on_sync=False))
        ce.initialize_environment()
        cprep = GSTReturnPreparer(cp, ce.db)
        ce.client_mgr.add_or_update_client({"client_id": "CL_OK", "client_name": "Clean Co", "gstin": cl_gstin, "status": "Active"})
        ccl = next(c for c in ce.db.get_clients() if c["client_id"] == "CL_OK")
        ce.db.upsert_extracted_record({
            "client_id": "CL_OK", "document_id": 1, "return_period": "DEC26", "financial_year": "FY2026-27",
            "record_type": "SALES", "doc_subtype": "INVOICE", "document_name": "b2b.pdf",
            "party_name": "Omega", "party_gstin": b2b_gstin, "invoice_number": "INV-1",
            "invoice_date": "10-12-2026", "place_of_supply": "27-Maharashtra", "nature_of_supply": "INTRA",
            "hsn_sac": "998314", "tax_rate": 18.0, "taxable_value": 10000.0,
            "cgst": 900.0, "sgst": 900.0, "igst": 0.0, "cess": 0.0, "invoice_total": 11800.0,
        })
        cres = cprep.prepare_gstr1(ccl, "DEC26")
        assert cres["hsn_reconciliation"]["b2b"]["balanced"] is True
        ok_clean, clean_errs = validate_gstr1_json_structure(cres["json_path"])
        assert ok_clean, f"Unexpected clean errors: {clean_errs}"

        print("ALL 16 TARGETED GSTR-1 JSON COMPATIBILITY TESTS PASSED!")
        print("Flagged issues verified:", sorted(issues))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    run_gstr1_tests()
