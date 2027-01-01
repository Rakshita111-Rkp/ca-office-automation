"""Isolated smoke test for Blocks 1-7 (uses temp directory and dummy data ONLY — never live data)."""

from __future__ import annotations

import shutil
import sqlite3
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import ttk

import openpyxl
from pypdf import PdfReader

from app.ca_corrections import CACorrectionWorkflow
from app.config import AppPaths, AppSettings
from app.dashboard_overview import DashboardOverviewService
from app.db_migrations import apply_migrations, get_current_schema_version, rollback_last_migration
from app.folder_manager import compute_sha256
from app.gmail_collector import CollectedItem
from app.gui import CAOfficeApp
from app.pdf_reports import DRAFT_STAMP, export_gst_review_pdf
from app.sync_engine import SyncEngine, SyncSummary
from app.tally_manager import TallyManager


def _collect_buttons(widget: tk.Widget) -> dict[str, ttk.Button]:
    found: dict[str, ttk.Button] = {}
    for child in widget.winfo_children():
        if isinstance(child, ttk.Button):
            txt = str(child.cget("text"))
            found[txt] = child
        found.update(_collect_buttons(child))
    return found


def run_smoke_tests() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="ca_b1_7_smoke_"))
    try:
        root = tmp / "CA_SMOKE"
        paths = AppPaths(root)
        engine = SyncEngine(paths, AppSettings(auto_backup_on_sync=False))
        engine.initialize_environment()

        # Verify strictly isolated from Documents\CA_OFFICE_AUTOMATION
        assert "Documents" not in str(paths.root), f"Refusing to run against non-temp path: {paths.root}"

        clients = engine.db.get_clients(active_only=True)
        assert len(clients) >= 2
        c1, c2 = clients[0], clients[1]
        cid1, cid2 = c1["client_id"], c2["client_id"]
        rp = "DEC26"

        # 1. Dashboard data & expected checklist
        ov = DashboardOverviewService(engine.db)
        ov.save_expected_checklist(cid1, {"01_SALES", "02_PURCHASE"})
        chk = {r["category_code"]: r["expected_monthly"] for r in ov.get_expected_checklist(cid1)}
        assert chk["01_SALES"] == 1 and chk["05_BANK_STATEMENTS"] == 0, chk
        rows = ov.build_monthly_overview(rp)
        assert len(rows) == len(clients)
        scores = [r["attention_score"] for r in rows]
        assert scores == sorted(scores, reverse=True), f"Not sorted attention-first: {scores}"
        print("[PASS] 1. Dashboard monthly overview & expected checklist")

        # 2. CA Corrections export / import
        with engine.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO extracted_records (
                    client_id, document_id, financial_year, return_period, record_type,
                    doc_subtype, document_name, party_name, party_gstin, invoice_number,
                    invoice_date, place_of_supply, taxable_value, cgst, sgst, igst, cess,
                    invoice_total, itc_status, extraction_confidence, extracted_at
                ) VALUES (?, NULL, 'FY2026-27', ?, 'SALES', 'INVOICE', 'inv_dummy.pdf',
                          'Dummy Buyer', '', '', '10-12-2026', '27-Maharashtra', 1000, 90, 90, 0, 0,
                          1180, 'Pending Review', 'LOW', '2026-12-10T10:00:00')
                """,
                (cid1, rp),
            )
        corr = CACorrectionWorkflow(paths, engine.db, engine.audit)
        xlsx_out = corr.export_corrections_sheet(c1, rp, include_all=False)
        assert xlsx_out.exists()
        wb = openpyxl.load_workbook(xlsx_out)
        ws = wb["CORRECTIONS"]
        hdrs = [c.value for c in ws[1]]
        inv_col = hdrs.index("Invoice / Note No") + 1
        hsn_col = hdrs.index("HSN/SAC") + 1
        ws.cell(row=2, column=inv_col, value="INV-CORR-01")
        ws.cell(row=2, column=hsn_col, value="998311")
        wb.save(xlsx_out)
        wb.close()
        res_imp = corr.import_corrections_sheet(c1, xlsx_out, "CA Smoke")
        assert res_imp["updated_records"] == 1 and res_imp["fields_changed"] >= 2 and not res_imp["errors"], res_imp
        hist = corr.get_correction_history(cid1)
        assert any(h["new_value"] == "INV-CORR-01" for h in hist), hist
        # Cross-client rejection check
        res_wrong = corr.import_corrections_sheet(c2, xlsx_out, "CA Smoke")
        assert res_wrong["updated_records"] == 0 and res_wrong["errors"], res_wrong
        print("[PASS] 2. CA corrections export/import + cross-client guard + audit trail")

        # 3. Client reassignment by copy (original untouched)
        orig_file = tmp / "orig_unid.txt"
        orig_file.write_text("Dummy invoice text for reassign test", encoding="utf-8")
        unid_dir = engine.folder_mgr.get_target_directory(None, None, rp, "08_REVIEW_REQUIRED")
        saved_orig, _ = engine.folder_mgr.save_file_safely(orig_file, unid_dir, orig_file.name)
        hash_before = compute_sha256(saved_orig)
        target_dir = engine.folder_mgr.get_target_directory(cid2, c2["client_name"], rp, "01_SALES")
        saved_copy, saved_copy_name = engine.folder_mgr.save_file_safely(saved_orig, target_dir, saved_orig.name)
        hash_copy = compute_sha256(saved_copy)
        engine.db.insert_document({
            "client_id": cid2, "client_name": c2["client_name"],
            "original_filename": saved_orig.name, "saved_filename": saved_copy_name,
            "saved_path": str(saved_copy), "source": "Manual (Reassigned)",
            "source_unique_id": "smoke:reassign:1", "file_hash": hash_copy,
            "file_size": saved_copy.stat().st_size, "detected_category": "01_SALES",
            "detected_month": rp, "needs_review": False,
        })
        assert saved_orig.exists() and compute_sha256(saved_orig) == hash_before
        assert saved_copy.exists() and hash_copy == hash_before and saved_copy != saved_orig
        print("[PASS] 3. Client reassignment copies safely and leaves original untouched")

        # 4. PDF export with "Draft - not filed" stamp
        review_xlsx = tmp / "dummy_review.xlsx"
        rwb = openpyxl.Workbook()
        rws = rwb.active
        rws.title = "REVIEW"
        rws.append(["Client", "Issue", "Status"])
        rws.append([c1["client_name"], "Missing HSN", "Pending CA Review"])
        rwb.save(review_xlsx)
        rwb.close()
        pdf_out = export_gst_review_pdf(review_xlsx, c1["client_name"], rp)
        assert pdf_out.exists() and pdf_out.stat().st_size > 500
        pdf_text = "\n".join((p.extract_text() or "") for p in PdfReader(str(pdf_out)).pages)
        assert DRAFT_STAMP in pdf_text, f"Missing '{DRAFT_STAMP}' in PDF text: {pdf_text[:300]}"
        print("[PASS] 4. PDF export contains 'Draft - not filed' stamp")

        # 5. Rejected voucher reaches 06_TALLY_ERRORS
        tm = TallyManager(paths, engine.db, engine.audit)
        tm.queue_and_validate_voucher(
            client=c1, company_name="Dummy Co", financial_year="FY2026-27", return_period=rp,
            source_type="EXTRACTED", source_ref_id="999", voucher_type="Sales",
            voucher_number="SMK-REJ-01", voucher_date="15-12-2026", party_ledger="Dummy Buyer",
            amount=100.0, narration="Smoke reject test",
            lines=[
                {"ledger": "Dummy Buyer", "is_deemed_positive": True, "amount": 100.0},
                {"ledger": "Sales Account", "is_deemed_positive": False, "amount": 100.0},
            ],
        )
        v_list = [v for v in tm.get_vouchers(cid1, rp) if v["voucher_number"] == "SMK-REJ-01"]
        assert len(v_list) == 1
        ok_rej, msg_rej = tm.reject_voucher(v_list[0]["id"], reason="Wrong party ledger", rejected_by="CA Smoke")
        assert ok_rej, msg_rej
        hist_rej = tm.get_import_history(client_id=cid1, import_status="Rejected")
        assert any(h["voucher_number"] == "SMK-REJ-01" and "Wrong party ledger" in h["error_details"] for h in hist_rej)
        err_xlsx = paths.tally_errors_dir / "TALLY_CONSOLIDATED_ERRORS.xlsx"
        assert err_xlsx.exists()
        ewb = openpyxl.load_workbook(err_xlsx, data_only=True)
        erows = list(ewb.active.iter_rows(values_only=True))
        ewb.close()
        assert any("SMK-REJ-01" in str(r) and "Rejected" in str(r) and "Wrong party ledger" in str(r) for r in erows), erows
        print("[PASS] 5. Rejected Tally voucher recorded in history and 06_TALLY_ERRORS Excel")

        # 6. Duplicate WhatsApp manual import
        wa_file = tmp / "wa_bill.txt"
        wa_file.write_text("Tax Invoice WA-1001 Date 12-12-2026 Total 5000", encoding="utf-8")
        wa_hash = compute_sha256(wa_file)
        wa_item = CollectedItem(
            source="WhatsApp manual",
            source_unique_id=f"whatsapp_manual:{cid1}:{wa_hash}",
            source_message_id=wa_hash[:24],
            source_attachment_id="",
            source_location=f"WhatsApp manual import for {cid1}",
            source_date="2026-12-12T10:00:00",
            original_filename=wa_file.name,
            temp_file_path=wa_file,
            sender_email=(c1.get("email_address") or "").split(",")[0].strip(),
            email_subject=f"{cid1} {c1['client_name']}",
            file_size=wa_file.stat().st_size,
        )
        s1, s2 = SyncSummary(), SyncSummary()
        engine.process_collected_item(wa_item, [c1], s1)
        engine.process_collected_item(wa_item, [c1], s2)
        assert s1.downloaded == 1 and s2.duplicates == 1, (s1, s2)
        wa_docs = [d for d in engine.db.get_documents(50) if d["source"] == "WhatsApp manual"]
        assert len(wa_docs) == 1, wa_docs
        print("[PASS] 6. Duplicate WhatsApp manual import prevented (source recorded cleanly)")

        # 7. Migration v3 on a copy of a v2 database
        v2_db = tmp / "v2_copy.db"
        v2_bkp = tmp / "v2_backups"
        shutil.copy2(paths.db_file, v2_db)
        assert get_current_schema_version(v2_db) == 3
        rolled = rollback_last_migration(v2_db)
        assert rolled and rolled["version"] == 3 and get_current_schema_version(v2_db) == 2
        # Confirm expected_documents gone at v2
        con = sqlite3.connect(str(v2_db))
        tbls_v2 = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        before_clients = con.execute("SELECT COUNT(*) FROM clients").fetchone()[0]
        con.close()
        assert "expected_documents" not in tbls_v2
        # Upgrade v2 -> v3
        applied = apply_migrations(v2_db, v2_bkp)
        assert any(a["version"] == 3 for a in applied) and get_current_schema_version(v2_db) == 3
        con = sqlite3.connect(str(v2_db))
        tbls_v3 = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        after_clients = con.execute("SELECT COUNT(*) FROM clients").fetchone()[0]
        con.close()
        assert "expected_documents" in tbls_v3 and after_clients == before_clients
        assert any(v2_bkp.glob("pre_migration_v3_*.db"))
        print("[PASS] 7. Migration v3 cleanly upgrades v2 database copy with backup & data preserved")

        # 8. GUI startup + every new button wired to a working callable
        app = CAOfficeApp(engine)
        app.withdraw()
        app.update_idletasks()
        buttons = _collect_buttons(app)
        required_buttons = [
            "Edit Expected Checklist",
            "Export CA Corrections",
            "Import CA Corrections...",
            "Reassign Client...",
            "Export Draft PDFs",
            "Export Recon PDF",
            "Reject Selected",
            "Import WhatsApp Files...",
        ]
        missing = [b for b in required_buttons if b not in buttons]
        assert not missing, f"Missing GUI buttons: {missing}"
        unwired = [b for b in required_buttons if not str(buttons[b].cget("command")).strip()]
        assert not unwired, f"Unwired GUI buttons: {unwired}"
        assert hasattr(app, "tree_overview") and len(app.tree_overview.get_children()) == len(clients)
        app.destroy()
        print(f"[PASS] 8. GUI started cleanly; all {len(required_buttons)} new buttons present & wired")

        print("\nALL 8 BLOCK 1-7 SMOKE TESTS PASSED!")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    run_smoke_tests()
