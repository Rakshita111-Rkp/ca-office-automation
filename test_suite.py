"""Comprehensive automated test suite using realistic dummy PDF, Excel, Word, and Image files."""

from __future__ import annotations

import shutil
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from docx import Document as DocxDocument
from PIL import Image, ImageDraw

from app.config import (
    AppPaths,
    AppSettings,
    CLIENT_MASTER_COLUMNS,
    MONTH_CATEGORY_FOLDERS,
    REVIEW_REPORT_COLUMNS,
    TOP_LEVEL_FOLDERS,
)
from app.gmail_collector import CollectedItem
from app.security import SecureCredentialStore
from app.sync_engine import SyncEngine


def _make_text_pdf(path: Path, lines: list[str]) -> Path:
    """Create a valid minimal single-page PDF with selectable Helvetica text (no external deps)."""
    def esc(s: str) -> str:
        return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    content_lines = ["BT", "/F1 11 Tf", "50 760 Td", "15 TL"]
    for i, ln in enumerate(lines):
        if i == 0:
            content_lines.append(f"({esc(ln)}) Tj")
        else:
            content_lines.append(f"T* ({esc(ln)}) Tj")
    content_lines.append("ET")
    stream_bytes = "\n".join(content_lines).encode("latin-1", errors="replace")

    objects = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n",
        b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
        (
            f"5 0 obj\n<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii")
            + stream_bytes
            + b"\nendstream\nendobj\n"
        ),
    ]

    pdf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(pdf))
        pdf.extend(obj)
    xref_pos = len(pdf)
    pdf.extend(f"xref\n0 {len(offsets)}\n".encode("ascii"))
    pdf.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        pdf.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    pdf.extend(
        f"trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    path.write_bytes(bytes(pdf))
    return path


def _make_docx(path: Path, lines: list[str]) -> Path:
    doc = DocxDocument()
    for ln in lines:
        doc.add_paragraph(ln)
    doc.save(str(path))
    return path


def _make_xlsx(path: Path, rows: list[list[str]]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(str(path))
    return path


def _make_png(path: Path, label: str = "Scanned Receipt") -> Path:
    img = Image.new("RGB", (600, 300), color="white")
    draw = ImageDraw.Draw(img)
    draw.text((30, 120), label, fill="black")
    img.save(str(path))
    return path


def run_all_tests() -> None:
    tmp_base = Path(tempfile.mkdtemp(prefix="ca_office_test_"))
    try:
        test_root = tmp_base / "CA_OFFICE_AUTOMATION"
        inbox = tmp_base / "dummy_sources"
        inbox.mkdir(parents=True)

        print(f"Running tests in isolated folder: {test_root}")
        paths = AppPaths(test_root)
        settings = AppSettings(auto_backup_on_sync=True)
        engine = SyncEngine(paths, settings)
        engine.initialize_environment()

        # Test 1: Base folder structure
        for folder in TOP_LEVEL_FOLDERS:
            assert (test_root / folder).is_dir(), f"Missing top-level folder: {folder}"
        print("[PASS] 1. All 11 top-level folders created.")

        # Test 2: CLIENT_MASTER.xlsx columns & 3 dummy clients
        wb = openpyxl.load_workbook(paths.client_master_file, data_only=True)
        ws = wb["CLIENT_MASTER"]
        headers = [c.value for c in ws[1]]
        assert headers == CLIENT_MASTER_COLUMNS, f"Header mismatch: {headers}"
        wb.close()
        clients = engine.db.get_clients()
        assert len(clients) == 3, f"Expected 3 dummy clients, got {len(clients)}"
        print("[PASS] 2. CLIENT_MASTER.xlsx created with exact 8 columns and 3 dummy clients.")

        # Test 3: Verify client folder + MMMYY + 9 category subfolders
        cl1_dir = Path(clients[0]["folder_path"])
        assert cl1_dir.is_dir()
        month_dirs = [p for p in cl1_dir.iterdir() if p.is_dir()]
        assert len(month_dirs) >= 1
        for sub in MONTH_CATEGORY_FOLDERS:
            assert (month_dirs[0] / sub).is_dir(), f"Missing category folder: {sub}"
        print("[PASS] 3. Client folder, MMMYY folder, and 9 category subfolders verified.")

        # Test 4: Secure Credential Store round-trip (no plain text)
        store = SecureCredentialStore(paths.credentials_fallback_dir, service_name="CA_OFFICE_TEST_SVC")
        sample_secret = '{"token": "fake_test_token_12345"}'
        backend = store.set_secret("unit_test_secret", sample_secret)
        assert store.get_secret("unit_test_secret") == sample_secret
        for f in paths.credentials_fallback_dir.glob("*"):
            assert "fake_test_token_12345" not in f.read_text(errors="ignore"), "Plain text secret leaked!"
        store.delete_secret("unit_test_secret")
        print(f"[PASS] 4. Secure credential encryption verified via {backend} (zero plain text).")

        # Create realistic dummy files representing BOTH Gmail and Google Drive sources
        # 5a. Sales Invoice PDF (Seller = Sharma Traders CL001, Invoice Date = 15-12-2026, Email date = 05-01-2027)
        sales_pdf = _make_text_pdf(
            inbox / "Sales_Inv_ST001.pdf",
            [
                "TAX INVOICE",
                "Seller: Sharma Traders Pvt Ltd",
                "GSTIN: 27AABCS1234F1Z5",
                "Invoice No: ST/2026-27/001",
                "Invoice Date: 15-12-2026",
                "Bill To: Omega Retail Pvt Ltd",
                "GSTIN: 27AAACR9999B1Z1",
                "Taxable Value: Rs. 1,00,000 | CGST: 9,000 | SGST: 9,000",
                "Grand Total: Rs. 1,18,000",
            ],
        )

        # 5b. Purchase Invoice PDF (Buyer = Sharma Traders CL001, Invoice Date = 10-01-2027, Email date = 29-12-2026)
        purchase_pdf = _make_text_pdf(
            inbox / "Vendor_Bill_992.pdf",
            [
                "TAX INVOICE",
                "Supplier: Bharat Raw Materials Co.",
                "GSTIN: 27BBBBB1111C1Z9",
                "Invoice No: BRM-992",
                "Invoice Date: 10/01/2027",
                "Bill To: Sharma Traders Pvt Ltd",
                "GSTIN: 27AABCS1234F1Z5",
                "Total Amount: Rs. 55,400",
            ],
        )

        # 5c. Electricity Bill DOCX (Patel Electronics CL002, Bill Date = 05-11-2026)
        elec_docx = _make_docx(
            inbox / "BESCOM_Nov.docx",
            [
                "BESCOM Electricity Bill",
                "Consumer Number: 4455667788",
                "Customer: Patel Electronics LLP",
                "Bill No: ELEC-2026-11",
                "Bill Date: 05-11-2026",
                "Units Consumed: 850 kWh",
                "Amount Payable: Rs. 8,920",
            ],
        )

        # 5d. Fixed Asset Invoice XLSX (Laptop purchase by Patel Electronics CL002, Feb 2027)
        asset_xlsx = _make_xlsx(
            inbox / "Dell_Laptop_Invoice.xlsx",
            [
                ["TAX INVOICE"],
                ["Seller", "TechZone Computers Pvt Ltd"],
                ["Bill To", "Patel Electronics LLP"],
                ["Buyer GSTIN", "24AADFP5678K1Z2"],
                ["Invoice No", "TZ-LAP-405"],
                ["Invoice Date", "20-02-2027"],
                ["Item Description", "Dell Latitude Laptop Workstation", "Qty", "2", "Amount", "145000"],
                ["Grand Total", "171100"],
            ],
        )

        # 5e. Bank Statement XLSX (Mehta Consulting CL003, Dec 2026)
        bank_xlsx = _make_xlsx(
            inbox / "HDFC_Statement_Dec26.xlsx",
            [
                ["HDFC Bank Statement of Account"],
                ["Account Holder", "Mehta Consulting Services"],
                ["IFSC", "HDFC0001234"],
                ["Statement Period", "December 2026"],
                ["Opening Balance", "450000"],
                ["Closing Balance", "612500"],
            ],
        )

        # 5f. GSTR-2B Excel (Mehta Consulting CL003, Return Period 112026 -> NOV26)
        gst_xlsx = _make_xlsx(
            inbox / "GSTR2B_NOV26.xlsx",
            [
                ["FORM GSTR-2B Auto-drafted ITC Statement"],
                ["GSTIN", "07AAECM9012M1Z8"],
                ["Legal Name", "Mehta Consulting Services"],
                ["Return Period", "112026"],
                ["CGST", "18000", "SGST", "18000"],
            ],
        )

        # 5g. Unclear document (no category, no date) for CL001
        unclear_docx = _make_docx(
            inbox / "Notes_Misc.docx",
            ["Internal meeting notes", "Please check the enclosed figures later."],
        )

        # 5h. Unidentified client PDF
        unid_pdf = _make_text_pdf(
            inbox / "Unknown_Vendor_Bill.pdf",
            [
                "TAX INVOICE",
                "Supplier: Mystery Supplies",
                "Bill To: Completely Unknown Corp",
                "Invoice No: MS-777",
                "Invoice Date: 18-12-2026",
                "Total: Rs. 12,000",
            ],
        )

        # 5i. Exact duplicate of sales_pdf (coming from Google Drive instead of Gmail!)
        dup_exact = inbox / "Sales_Inv_ST001_copy.pdf"
        shutil.copy2(sales_pdf, dup_exact)

        # 5j. Possible duplicate invoice (same client CL001 + same Invoice No ST/2026-27/001 + DIFFERENT bytes!)
        dup_inv_pdf = _make_text_pdf(
            inbox / "Sales_Inv_ST001_revised.pdf",
            [
                "TAX INVOICE (REVISED)",
                "Seller: Sharma Traders Pvt Ltd",
                "GSTIN: 27AABCS1234F1Z5",
                "Invoice No: ST/2026-27/001",
                "Invoice Date: 15-12-2026",
                "Bill To: Omega Retail Pvt Ltd",
                "Grand Total: Rs. 1,20,000",
            ],
        )

        # 5k. Invoice missing invoice number
        no_invno_pdf = _make_text_pdf(
            inbox / "Purchase_NoInvNo.pdf",
            [
                "TAX INVOICE",
                "Supplier: Local Paper Mart",
                "Bill To: Sharma Traders Pvt Ltd",
                "GSTIN: 27AABCS1234F1Z5",
                "Invoice Date: 22-12-2026",
                "Total: Rs. 3,400",
            ],
        )

        # 5l. Corrupted PDF
        corrupt_pdf = inbox / "Corrupted_File.pdf"
        corrupt_pdf.write_bytes(b"NOT A REAL PDF FILE %%% CORRUPTED")

        # 5m. Image attachment (no Tesseract OCR installed)
        receipt_png = _make_png(inbox / "Receipt_Photo.png", "Cash Expense Receipt")

        # Feed all items through unified SyncEngine (mixing Gmail and Google Drive!)
        items = [
            CollectedItem("Gmail", "gmail:m1:0:sales_inv_st001.pdf", "m1", "a1", "From: accounts@sharmatraders.example.com", "2027-01-05", sales_pdf.name, sales_pdf, sender_email="accounts@sharmatraders.example.com", email_subject="Dec sales invoice"),
            CollectedItem("Gmail", "gmail:m2:0:vendor_bill_992.pdf", "m2", "a2", "From: accounts@sharmatraders.example.com", "2026-12-29", purchase_pdf.name, purchase_pdf, sender_email="accounts@sharmatraders.example.com", email_subject="Vendor bill"),
            CollectedItem("Google Drive", "drive:f1:rev1", "f1", "", "Drive/Patel Electronics", "2026-12-29", elec_docx.name, elec_docx, drive_folder_id="DUMMY_FOLDER_ID_PATEL_002", drive_folder_path="Drive/Patel Electronics LLP"),
            CollectedItem("Google Drive", "drive:f2:rev1", "f2", "", "Drive/Patel Electronics", "2026-12-29", asset_xlsx.name, asset_xlsx, drive_folder_id="DUMMY_FOLDER_ID_PATEL_002", drive_folder_path="Drive/Patel Electronics LLP"),
            CollectedItem("Gmail", "gmail:m3:0:hdfc_statement_dec26.xlsx", "m3", "a3", "From: finance@mehtaconsulting.example.com", "2027-01-02", bank_xlsx.name, bank_xlsx, sender_email="finance@mehtaconsulting.example.com", email_subject="Bank statement"),
            CollectedItem("Google Drive", "drive:f3:rev1", "f3", "", "Drive/Mehta Consulting", "2026-12-29", gst_xlsx.name, gst_xlsx, drive_folder_id="DUMMY_FOLDER_ID_MEHTA_003", drive_folder_path="Drive/Mehta Consulting Services"),
            CollectedItem("Gmail", "gmail:m4:0:notes_misc.docx", "m4", "a4", "From: accounts@sharmatraders.example.com", "2026-12-29", unclear_docx.name, unclear_docx, sender_email="accounts@sharmatraders.example.com", email_subject="Misc"),
            CollectedItem("Gmail", "gmail:m5:0:unknown_vendor_bill.pdf", "m5", "a5", "From: stranger@random.example.com", "2026-12-29", unid_pdf.name, unid_pdf, sender_email="stranger@random.example.com", email_subject="Invoice"),
            CollectedItem("Google Drive", "drive:f4:rev1", "f4", "", "Drive/Sharma Traders", "2026-12-29", dup_exact.name, dup_exact, drive_folder_id="DUMMY_FOLDER_ID_SHARMA_001", drive_folder_path="Drive/Sharma Traders"),
            CollectedItem("Gmail", "gmail:m6:0:sales_inv_st001_revised.pdf", "m6", "a6", "From: accounts@sharmatraders.example.com", "2026-12-29", dup_inv_pdf.name, dup_inv_pdf, sender_email="accounts@sharmatraders.example.com", email_subject="Revised sales invoice"),
            CollectedItem("Gmail", "gmail:m7:0:purchase_noinvno.pdf", "m7", "a7", "From: accounts@sharmatraders.example.com", "2026-12-29", no_invno_pdf.name, no_invno_pdf, sender_email="accounts@sharmatraders.example.com", email_subject="Bill"),
            CollectedItem("Gmail", "gmail:m8:0:corrupted_file.pdf", "m8", "a8", "From: accounts@sharmatraders.example.com", "2026-12-29", corrupt_pdf.name, corrupt_pdf, sender_email="accounts@sharmatraders.example.com", email_subject="Broken"),
            CollectedItem("Gmail", "gmail:m9:0:receipt_photo.png", "m9", "a9", "From: accounts@sharmatraders.example.com", "2026-12-29", receipt_png.name, receipt_png, sender_email="accounts@sharmatraders.example.com", email_subject="Receipt photo"),
        ]

        summary = engine.run_sync(
            trigger_type="test",
            include_gmail=False,
            include_drive=False,
            extra_items=items,
        )
        print(f"Sync Summary: {summary.summary_text}")

        assert summary.downloaded == 12, f"Expected 12 saved (1 exact dup skipped), got {summary.downloaded}"
        assert summary.duplicates == 1, f"Expected 1 exact duplicate skipped, got {summary.duplicates}"
        assert summary.unidentified == 1, f"Expected 1 unidentified client doc, got {summary.unidentified}"
        assert summary.failed == 0, f"Expected 0 crashes/failures, got {summary.failed}: {summary.errors}"

        # Assert exact folder placements!
        docs = {d["original_filename"]: d for d in engine.db.get_documents(100)}
        assert docs["Sales_Inv_ST001.pdf"]["detected_month"] == "DEC26"
        assert docs["Sales_Inv_ST001.pdf"]["detected_category"] == "01_SALES"
        assert docs["Vendor_Bill_992.pdf"]["detected_month"] == "JAN27"  # NOT DEC26 email date!
        assert docs["Vendor_Bill_992.pdf"]["detected_category"] == "02_PURCHASE"
        assert docs["BESCOM_Nov.docx"]["detected_month"] == "NOV26"
        assert docs["BESCOM_Nov.docx"]["detected_category"] == "03_EXPENSES"
        assert docs["Dell_Laptop_Invoice.xlsx"]["detected_month"] == "FEB27"
        assert docs["Dell_Laptop_Invoice.xlsx"]["detected_category"] == "04_FIXED_ASSETS"
        assert docs["HDFC_Statement_Dec26.xlsx"]["detected_month"] == "DEC26"
        assert docs["HDFC_Statement_Dec26.xlsx"]["detected_category"] == "05_BANK_STATEMENTS"
        assert docs["GSTR2B_NOV26.xlsx"]["detected_month"] == "NOV26"
        assert docs["GSTR2B_NOV26.xlsx"]["detected_category"] == "06_GST_DOCUMENTS"
        assert docs["Notes_Misc.docx"]["detected_category"] == "08_REVIEW_REQUIRED"
        assert docs["Notes_Misc.docx"]["detected_month"] == "UNKNOWN_MONTH"
        assert "11_UNIDENTIFIED_DOCUMENTS" in docs["Unknown_Vendor_Bill.pdf"]["saved_path"]
        assert docs["Sales_Inv_ST001_revised.pdf"]["detected_category"] == "08_REVIEW_REQUIRED"
        assert docs["Corrupted_File.pdf"]["detected_category"] == "08_REVIEW_REQUIRED"
        assert docs["Receipt_Photo.png"]["detected_category"] == "08_REVIEW_REQUIRED"
        print("[PASS] 5. All classification, month-from-doc, Sales vs Purchase, GST, Bank, Expenses, Assets, Unidentified checks PASSED!")

        # Check all expected review issue types were recorded
        issue_types = {r["issue"] for r in engine.db.get_review_issues()}
        expected_issues = {
            "Missing Client",
            "Uncertain Category",
            "Uncertain Month",
            "Possible Duplicate Invoice",
            "Missing Invoice Number",
            "Unreadable Document",
        }
        missing = expected_issues - issue_types
        assert not missing, f"Missing expected review issue types: {missing} (got {issue_types})"
        print(f"[PASS] 6. All review issue detectors triggered: {sorted(issue_types)}")

        # Test 7: Non-overwrite protection (same filename, different bytes)
        collide_pdf = _make_text_pdf(
            inbox / "Sales_Inv_ST001.pdf",
            [
                "TAX INVOICE",
                "Seller: Sharma Traders Pvt Ltd",
                "GSTIN: 27AABCS1234F1Z5",
                "Invoice No: ST/2026-27/099",
                "Invoice Date: 16-12-2026",
                "Bill To: Alpha Ltd",
                "Grand Total: Rs. 25,000",
            ],
        )
        item_collide = CollectedItem(
            "Gmail", "gmail:m99:0:sales_inv_st001.pdf", "m99", "a99",
            "From: accounts@sharmatraders.example.com", "2026-12-29",
            "Sales_Inv_ST001.pdf", collide_pdf,
            sender_email="accounts@sharmatraders.example.com",
        )
        sum2 = engine.run_sync(trigger_type="test", include_gmail=False, include_drive=False, extra_items=[item_collide])
        assert sum2.downloaded == 1
        st099 = [d for d in engine.db.get_documents(100) if d["invoice_number"] == "ST/2026-27/099"][0]
        assert "_v2.pdf" in st099["saved_filename"], f"Expected non-overwrite _v2 name, got {st099['saved_filename']}"
        print(f"[PASS] 7. Non-overwrite protection verified ({st099['saved_filename']}).")

        # Test 8: REVIEW_REPORT.xlsx structure
        rwb = openpyxl.load_workbook(paths.review_report_file, data_only=True)
        rws = rwb["REVIEW_REPORT"]
        rheaders = [c.value for c in rws[1]]
        assert rheaders == REVIEW_REPORT_COLUMNS, f"Review report header mismatch: {rheaders}"
        assert rws.max_row >= 6
        rwb.close()
        print(f"[PASS] 8. REVIEW_REPORT.xlsx verified ({rws.max_row - 1} review entries).")

        # Test 9: Audit CSV + Backup ZIP
        assert paths.audit_csv_file.exists() and paths.audit_csv_file.stat().st_size > 200
        backups = list(paths.backups_dir.glob("ca_automation_backup_*.zip"))
        assert len(backups) >= 1
        with zipfile.ZipFile(backups[0], "r") as zf:
            names = set(zf.namelist())
            assert "data/ca_automation.db" in names
            assert "01_CLIENT_MASTER/CLIENT_MASTER.xlsx" in names
            assert "config/settings.json" in names
            assert "08_REPORTS/REVIEW_REPORT.xlsx" in names
            # Ensure NO secrets/tokens ever enter backup zip
            assert not any("dpapi" in n.lower() or "token" in n.lower() or "secret" in n.lower() for n in names)
        print(f"[PASS] 9. Audit CSV and Backup ZIP verified ({backups[0].name}).")

        # Test 10: Desktop GUI instantiation smoke test (creates window, populates all 6 tabs, closes)
        from app.gui import CAOfficeApp
        app = CAOfficeApp(engine)
        app.update_idletasks()
        assert app.kpi_downloaded.cget("text") == "13"
        assert app.kpi_failed.cget("text") == "0"
        assert int(app.kpi_review.cget("text")) >= 6
        app.destroy()
        print("[PASS] 10. Desktop GUI smoke test PASSED (all 6 tabs & KPI cards rendered cleanly).")

        print("\nALL 10 AUTOMATED TESTS PASSED SUCCESSFULLY!")
    finally:
        shutil.rmtree(tmp_base, ignore_errors=True)


if __name__ == "__main__":
    run_all_tests()
