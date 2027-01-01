"""Phase 2 Pilot Readiness Tests: v2 migration, GSTR-2B CDNR/ISD + GSTR-3B netting,
CA Excel correction workflow w/ audit trail, client isolation, and bad-file resilience."""

from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

import openpyxl

from app.ca_corrections import CACorrectionWorkflow
from app.config import AppPaths, AppSettings
from app.db_migrations import get_current_schema_version, rollback_last_migration, apply_migrations
from app.gst_utils import compute_gstin_checksum
from app.phase2_engine import Phase2Engine
from app.sync_engine import SyncEngine


def _vg(p14: str) -> str:
    return p14 + compute_gstin_checksum(p14)


def run_pilot_tests() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ca_pilot_test_"))
    try:
        paths = AppPaths(tmp / "CA")
        engine = SyncEngine(paths, AppSettings(auto_backup_on_sync=False))
        engine.initialize_environment()
        p2 = Phase2Engine(paths, engine.db, engine.folder_mgr, engine.audit)
        corr = CACorrectionWorkflow(paths, engine.db, engine.audit)

        # 1. Verify v2 & v3 migrations applied cleanly + reversible rollback/re-apply
        assert get_current_schema_version(paths.db_file) == 3
        assert len(list(paths.backups_dir.glob("pre_migration_v2_*.db"))) >= 1
        rb = rollback_last_migration(paths.db_file)
        assert rb and rb["version"] == 3
        apply_migrations(paths.db_file, paths.backups_dir)
        assert get_current_schema_version(paths.db_file) == 3

        cl_a_gstin = _vg("27AABCA1111F1Z")
        cl_b_gstin = _vg("24AABCB2222F1Z")
        sup_gstin = _vg("27BBBBB1111C1Z")
        cust_gstin = _vg("27AAACR9999B1Z")
        bad_gstin = "27ABCDE1234F1Z" + ("9" if compute_gstin_checksum("27ABCDE1234F1Z") != "9" else "8")

        engine.client_mgr.add_or_update_client({"client_id": "CL_A", "client_name": "Pilot Alpha LLP", "gstin": cl_a_gstin, "status": "Active"})
        engine.client_mgr.add_or_update_client({"client_id": "CL_B", "client_name": "Pilot Beta Pvt Ltd", "gstin": cl_b_gstin, "status": "Active"})
        cl_a = p2._get_client("CL_A")
        cl_b = p2._get_client("CL_B")

        # Dummy source document file — verify byte-for-byte unchanged after CA corrections!
        src_doc = paths.client_documents_dir / "CL_A_Pilot Alpha LLP" / "DEC26" / "01_SALES" / "orig_cn.pdf"
        src_doc.parent.mkdir(parents=True, exist_ok=True)
        orig_bytes = b"%PDF-1.4 DUMMY ORIGINAL CONTENT UNTOUCHED"
        src_doc.write_bytes(orig_bytes)

        # CL_A records: purchase inv + purchase CN (matched) + purchase DN (matched) + purchase CN (unmatched)
        # Sales: CN missing orig_inv_no/date, EXP missing shipping bill, Goods sale missing UQC/qty
        recs_a = [
            dict(document_id=1, record_type="PURCHASE", doc_subtype="INVOICE", invoice_number="PINV-1", party_gstin=sup_gstin, taxable_value=50000.0, cgst=4500.0, sgst=4500.0, invoice_total=59000.0),
            dict(document_id=2, record_type="PURCHASE", doc_subtype="CREDIT_NOTE", invoice_number="PCN-1", party_gstin=sup_gstin, taxable_value=10000.0, cgst=900.0, sgst=900.0, invoice_total=11800.0),
            dict(document_id=3, record_type="PURCHASE", doc_subtype="DEBIT_NOTE", invoice_number="PDN-1", party_gstin=sup_gstin, taxable_value=5000.0, cgst=450.0, sgst=450.0, invoice_total=5900.0),
            dict(document_id=4, record_type="PURCHASE", doc_subtype="CREDIT_NOTE", invoice_number="PCN-UNMATCHED", party_gstin=sup_gstin, taxable_value=2000.0, cgst=180.0, sgst=180.0, invoice_total=2360.0),
            dict(document_id=5, record_type="SALES", doc_subtype="CREDIT_NOTE", invoice_number="SCN-1", party_gstin=cust_gstin, hsn_sac="8471", taxable_value=4000.0, cgst=360.0, sgst=360.0, invoice_total=4720.0),
            dict(document_id=6, record_type="SALES", doc_subtype="EXPORT", invoice_number="EXP-1", party_gstin="", place_of_supply="96-Foreign", nature_of_supply="EXPORT", hsn_sac="998314", taxable_value=20000.0, cgst=0.0, sgst=0.0, igst=3600.0, invoice_total=23600.0),
        ]
        for r in recs_a:
            engine.db.upsert_extracted_record({
                "client_id": "CL_A", "return_period": "DEC26", "financial_year": "FY2026-27",
                "document_name": "orig_cn.pdf", "party_name": "Party", "invoice_date": "12-12-2026",
                "place_of_supply": r.pop("place_of_supply", "27-Maharashtra"),
                "nature_of_supply": r.pop("nature_of_supply", "INTRA"),
                "tax_rate": 18.0, "igst": r.pop("igst", 0.0), "cess": 0.0,
                "itc_status": "Pending GSTR-2B Check", **r,
            })

        # CL_B record (must NEVER leak into CL_A!)
        engine.db.upsert_extracted_record({
            "client_id": "CL_B", "document_id": 100, "return_period": "DEC26", "financial_year": "FY2026-27",
            "record_type": "SALES", "doc_subtype": "INVOICE", "document_name": "beta_secret.pdf",
            "party_name": "Beta Only", "party_gstin": cust_gstin, "invoice_number": "BETA-999",
            "invoice_date": "15-12-2026", "place_of_supply": "24-Gujarat", "nature_of_supply": "INTER",
            "hsn_sac": "8517", "tax_rate": 18.0, "taxable_value": 80000.0,
            "cgst": 0.0, "sgst": 0.0, "igst": 14400.0, "cess": 0.0, "invoice_total": 94400.0,
        })

        # 2. GSTR-2B with B2B + CDNR (matched CN & DN + unmatched CN) + ISD (unsupported)
        g2b = tmp / "gstr2b_pilot.json"
        g2b.write_text(json.dumps({
            "data": {
                "docdata": {
                    "b2b": [{"ctin": sup_gstin, "trdnm": "Sup", "inv": [{"inum": "PINV-1", "dt": "12-12-2026", "val": 59000.0, "txval": 50000.0, "cgst": 4500.0, "sgst": 4500.0, "igst": 0.0, "itcavl": "Y"}]}],
                    "cdnr": [{"ctin": sup_gstin, "trdnm": "Sup", "nt": [
                        {"typ": "C", "ntnum": "PCN-1", "dt": "12-12-2026", "val": 11800.0, "txval": 10000.0, "cgst": 900.0, "sgst": 900.0, "igst": 0.0, "itcavl": "Y"},
                        {"typ": "D", "ntnum": "PDN-1", "dt": "12-12-2026", "val": 5900.0, "txval": 5000.0, "cgst": 450.0, "sgst": 450.0, "igst": 0.0, "itcavl": "Y"},
                        {"typ": "C", "ntnum": "PCN-ONLY-2B", "dt": "14-12-2026", "val": 1180.0, "txval": 1000.0, "cgst": 90.0, "sgst": 90.0, "igst": 0.0, "itcavl": "Y"},
                    ]}],
                    "isd": [{"ctin": sup_gstin, "trdnm": "Sup ISD", "doclist": [{"docnum": "ISD-1", "docdt": "15-12-2026", "igst": 500.0}]}],
                }
            }
        }), encoding="utf-8")

        p2.reconciler.import_gstr2b_file(cl_a, "DEC26", g2b)
        rec = p2.reconciler.reconcile(cl_a, "DEC26")
        assert rec["stats"]["Matched"] == 3  # PINV-1 + PCN-1 + PDN-1
        assert rec["stats"]["Manual Review (Note / ISD)"] == 3  # PCN-UNMATCHED + PCN-ONLY-2B + ISD-1

        # GSTR-3B Eligible ITC = PINV-1 (4500) + PDN-1 (450) - PCN-1 (900) = 4050 CGST & 4050 SGST! (ISD 500 NOT claimed!)
        g3 = p2.returns.prepare_gstr3b(cl_a, "DEC26")
        assert g3["eligible_itc"]["cgst"] == 4050.0 and g3["eligible_itc"]["sgst"] == 4050.0
        assert g3["eligible_itc"]["igst"] == 0.0

        # 3. Export CA Correction Excel -> edit -> validate bad row & cross-client row -> import!
        xlsx_corr = corr.export_corrections_sheet(cl_a, "DEC26", include_all=False)
        assert xlsx_corr.exists()
        wb = openpyxl.load_workbook(xlsx_corr)
        ws = wb["CORRECTIONS"]
        headers = [c.value for c in ws[1]]
        col = {h: i + 1 for i, h in enumerate(headers)}
        for ri in range(2, ws.max_row + 1):
            inum = ws.cell(ri, col["Invoice / Note No"]).value
            if inum == "SCN-1":
                ws.cell(ri, col["Orig Inv No (CDNR)"]).value = "SINV-100"
                ws.cell(ri, col["Orig Inv Date (CDNR)"]).value = "01-12-2026"
                ws.cell(ri, col["UQC"]).value = "NOS"
                ws.cell(ri, col["Quantity"]).value = 4
            elif inum == "EXP-1":
                ws.cell(ri, col["Port Code (EXP)"]).value = "INBOM4"
                ws.cell(ri, col["Shipping Bill No (EXP)"]).value = "SB-999"
                ws.cell(ri, col["Shipping Bill Date (EXP)"]).value = "16-12-2026"
            elif inum == "PINV-1":
                ws.cell(ri, col["Party GSTIN"]).value = bad_gstin  # Bad row -> must be rejected!
        # Append fake cross-client row -> must be rejected!
        bad_row = [""] * len(headers)
        bad_row[col["Record ID (DO NOT EDIT)"] - 1] = 1
        bad_row[col["Client ID (DO NOT EDIT)"] - 1] = "CL_B"
        ws.append(bad_row)
        wb.save(xlsx_corr)
        wb.close()

        imp_res = corr.import_corrections_sheet(cl_a, xlsx_corr, corrected_by="CA Partner")
        assert imp_res["updated_records"] == 2  # SCN-1 + EXP-1 succeeded despite bad rows!
        assert len(imp_res["errors"]) >= 2  # Bad GSTIN + CL_B cross-client row rejected!
        assert len(corr.get_correction_history("CL_A")) == 7
        assert src_doc.read_bytes() == orig_bytes  # Source PDF untouched byte-for-byte!

        # 4. Re-generate GSTR-1 -> verify new v2 fields flow straight into JSON!
        g1 = p2.returns.prepare_gstr1(cl_a, "DEC26")
        nt = g1["payload"]["cdnr"][0]["nt"][0]
        assert nt["inum"] == "SINV-100" and nt["idt"] == "01-12-2026"
        exp_inv = g1["payload"]["exp"][0]["inv"][0]
        assert exp_inv["sbpcode"] == "INBOM4" and exp_inv["sbnum"] == "SB-999" and exp_inv["sbdt"] == "16-12-2026"
        hsn_b2b = g1["payload"]["hsn"]["hsn_b2b"][0]
        assert hsn_b2b["uqc"] == "NOS" and hsn_b2b["qty"] == -4.0

        # 5. Client separation & bad-file resilience
        assert all(r["invoice_number"] != "BETA-999" for r in engine.db.get_extracted_records("CL_A"))
        assert "BETA-999" not in json.dumps(g1["payload"])
        corrupt_xlsx = tmp / "corrupt.xlsx"
        corrupt_xlsx.write_bytes(b"NOT AN EXCEL FILE")
        bad_imp = corr.import_corrections_sheet(cl_a, corrupt_xlsx, "CA")
        assert bad_imp["updated_records"] == 0 and len(bad_imp["errors"]) == 1

        print("ALL PILOT READINESS TESTS PASSED!")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def test_pilot_readiness():
    run_pilot_tests()


if __name__ == "__main__":
    run_pilot_tests()
