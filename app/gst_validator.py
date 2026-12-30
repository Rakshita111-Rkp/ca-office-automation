"""Phase 2 GST data validator and GST_REVIEW_REPORT.xlsx generator.

Never auto-corrects uncertain figures — flags issues clearly for CA review.
"""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import AppPaths
from .database import Database
from .folder_manager import sanitize_folder_name
from .gst_utils import (
    STANDARD_GST_RATES,
    mmmyy_to_fy,
    normalize_invoice_number,
    round2,
    validate_gstin,
)

GST_REVIEW_COLUMNS = [
    "Client name",
    "Financial year",
    "Return period",
    "Document name",
    "Invoice number",
    "Detected issue",
    "Reason",
    "Suggested action",
    "Approval status",
]


def _write_review_workbook(out_path: Path, issues: List[Dict[str, Any]], title: str) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GST_REVIEW_REPORT"
    ws.append(GST_REVIEW_COLUMNS)

    hdr_fill = PatternFill("solid", fgColor="1B4F72")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci in range(1, len(GST_REVIEW_COLUMNS) + 1):
        c = ws.cell(row=1, column=ci)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[1].height = 28

    err_fill = PatternFill("solid", fgColor="F8D7DA")
    warn_fill = PatternFill("solid", fgColor="FFF3CD")
    ok_fill = PatternFill("solid", fgColor="D1E7DD")

    for ri, iss in enumerate(issues, start=2):
        vals = [
            iss.get("client_name", ""),
            iss.get("financial_year", ""),
            iss.get("return_period", ""),
            iss.get("document_name", ""),
            iss.get("invoice_number", ""),
            iss.get("detected_issue", ""),
            iss.get("reason", ""),
            iss.get("suggested_action", ""),
            iss.get("approval_status", "Pending CA Review"),
        ]
        ws.append(vals)
        status_l = str(vals[8]).lower()
        sev_l = str(iss.get("severity", "WARNING")).lower()
        for ci in range(1, len(GST_REVIEW_COLUMNS) + 1):
            c = ws.cell(row=ri, column=ci)
            c.font = body_font
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if ci == 9:
                if "approved" in status_l or "resolved" in status_l:
                    c.fill = ok_fill
                elif sev_l == "error":
                    c.fill = err_fill
                else:
                    c.fill = warn_fill

    widths = [24, 13, 13, 28, 18, 28, 46, 36, 18]
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(GST_REVIEW_COLUMNS))}{max(1, ws.max_row)}"

    try:
        wb.save(out_path)
    except PermissionError:
        alt = out_path.with_name(f"{out_path.stem}_LATEST.xlsx")
        wb.save(alt)
        return alt
    return out_path


class GSTValidator:
    """Validates extracted accounting records strictly per client & return period."""

    def __init__(self, paths: AppPaths, db: Database) -> None:
        self.paths = paths
        self.db = db

    def validate_client_period(self, client: Dict[str, Any], return_period: str) -> Dict[str, Any]:
        cid = client["client_id"]
        cname = client["client_name"]
        rp = return_period.upper()
        fy = mmmyy_to_fy(rp)
        client_gstin = (client.get("gstin") or "").strip().upper()

        issues: List[Dict[str, Any]] = []

        def add_issue(
            doc_name: str,
            inv_no: str,
            issue: str,
            reason: str,
            action: str,
            severity: str = "WARNING",
            doc_id=None,
            rec_id=None,
        ) -> None:
            issues.append(
                {
                    "client_name": cname,
                    "financial_year": fy,
                    "return_period": rp,
                    "document_id": doc_id,
                    "extracted_record_id": rec_id,
                    "document_name": doc_name,
                    "invoice_number": inv_no,
                    "detected_issue": issue,
                    "reason": reason,
                    "suggested_action": action,
                    "approval_status": "Pending CA Review",
                    "severity": severity,
                }
            )

        # 0. Client's own GSTIN validation
        if client_gstin:
            ok, msg = validate_gstin(client_gstin)
            if not ok:
                add_issue("CLIENT_MASTER.xlsx", "", "Invalid Client GSTIN", msg, "Correct client GSTIN in CLIENT_MASTER.xlsx.", "ERROR")
        else:
            add_issue(
                "CLIENT_MASTER.xlsx", "", "Missing Client GSTIN",
                "Client GSTIN is blank in CLIENT_MASTER.xlsx.",
                "Add GSTIN (if registered) to enable intra/inter-state validation and GSTR-1 JSON generation.",
                "WARNING",
            )

        # 1. Check unreadable / review-required documents for this client+period
        docs = self.db.get_documents_for_client(cid, rp)
        for d in docs:
            if d.get("detected_category") == "08_REVIEW_REQUIRED" or d.get("needs_review"):
                add_issue(
                    d.get("original_filename", ""),
                    d.get("invoice_number", ""),
                    "Document Needs Review / Unreadable",
                    d.get("review_reason") or "Flagged during collection/classification.",
                    "Open original file in 08_REVIEW_REQUIRED and verify details manually.",
                    "WARNING",
                    doc_id=d["id"],
                )

        # 2. Validate extracted accounting records
        records = self.db.get_extracted_records(cid, rp)
        inv_counter = Counter(
            (r["record_type"], normalize_invoice_number(r.get("invoice_number", "")))
            for r in records
            if normalize_invoice_number(r.get("invoice_number", ""))
        )

        for r in records:
            dname = r.get("document_name", "")
            inv_no = r.get("invoice_number", "")
            inv_date = r.get("invoice_date", "")
            rtype = r.get("record_type", "")
            doc_id = r.get("document_id")
            rec_id = r.get("id")
            party_gstin = (r.get("party_gstin") or "").strip().upper()

            # Missing invoice number
            if not inv_no:
                add_issue(dname, "", "Missing Invoice Number", f"{rtype} record has no extracted invoice number.", "Open original PDF/Excel and enter invoice number manually.", "ERROR", doc_id, rec_id)

            # Missing invoice date
            if not inv_date:
                add_issue(dname, inv_no, "Missing Invoice Date", f"{rtype} record has no extracted invoice date.", "Confirm invoice date and return period from original document.", "ERROR", doc_id, rec_id)

            # Duplicate invoice number within same client + type + period
            norm_inv = normalize_invoice_number(inv_no)
            if norm_inv and inv_counter[(rtype, norm_inv)] > 1:
                add_issue(
                    dname, inv_no, "Duplicate Invoice Number",
                    f"Invoice '{inv_no}' appears {inv_counter[(rtype, norm_inv)]} times in {rtype} for {rp}.",
                    "Verify whether duplicate upload or revised invoice; remove duplicate before GST prep.",
                    "ERROR", doc_id, rec_id,
                )

            # GSTIN format & checksum validation
            if party_gstin:
                ok, msg = validate_gstin(party_gstin)
                if not ok:
                    add_issue(dname, inv_no, "Invalid Counterparty GSTIN", msg, "Verify supplier/customer GSTIN on gst.gov.in.", "ERROR", doc_id, rec_id)
            elif rtype == "PURCHASE":
                add_issue(
                    dname, inv_no, "Missing Supplier GSTIN",
                    "Purchase invoice has no supplier GSTIN extracted.",
                    "Confirm if unregistered vendor or enter supplier GSTIN for ITC claim.",
                    "WARNING", doc_id, rec_id,
                )

            # Missing Place of Supply (especially important for Sales / GSTR-1)
            if rtype == "SALES" and not r.get("place_of_supply"):
                add_issue(
                    dname, inv_no, "Missing Place of Supply",
                    "Place of Supply could not be determined for this outward supply.",
                    "Select correct 2-digit State Code before preparing GSTR-1.",
                    "ERROR", doc_id, rec_id,
                )

            # Arithmetic & tax breakup validation
            taxable = r.get("taxable_value")
            cgst = r.get("cgst") or 0.0
            sgst = r.get("sgst") or 0.0
            igst = r.get("igst") or 0.0
            cess = r.get("cess") or 0.0
            total = r.get("invoice_total")

            if taxable is None and total is None:
                add_issue(
                    dname, inv_no, "Missing Invoice Amounts",
                    "Neither taxable value nor invoice total could be read from the document.",
                    "Open original document and enter amounts manually (system never invents figures).",
                    "ERROR", doc_id, rec_id,
                )
            elif taxable is not None and total is not None:
                calc_total = round2(taxable + cgst + sgst + igst + cess)
                diff = round2(total - calc_total)
                if abs(diff) > 1.0:
                    add_issue(
                        dname, inv_no, "Arithmetic / Tax Total Mismatch",
                        f"Taxable ({taxable:,.2f}) + Taxes ({cgst+sgst+igst+cess:,.2f}) = {calc_total:,.2f}, but Invoice Total = {total:,.2f} (Diff: {diff:,.2f}).",
                        "Check for round-off, discount, freight, or OCR/extraction error before filing.",
                        "ERROR", doc_id, rec_id,
                    )

            # Wrong GST classification check (INTRA vs INTER)
            nature = r.get("nature_of_supply", "")
            if nature == "INTRA" and igst > 0 and cgst == 0 and sgst == 0:
                add_issue(
                    dname, inv_no, "Possible Wrong GST Classification",
                    "Intra-state supply shows IGST instead of CGST + SGST.",
                    "Verify Place of Supply and tax head charged on the invoice.",
                    "ERROR", doc_id, rec_id,
                )
            if nature == "INTER" and (cgst > 0 or sgst > 0) and igst == 0:
                add_issue(
                    dname, inv_no, "Possible Wrong GST Classification",
                    "Inter-state supply shows CGST/SGST instead of IGST.",
                    "Verify Place of Supply and tax head charged on the invoice.",
                    "ERROR", doc_id, rec_id,
                )

            # Non-standard GST rate slab warning
            rate = r.get("tax_rate")
            if rate is not None and taxable and (cgst + sgst + igst) > 0:
                if min(abs(rate - s) for s in STANDARD_GST_RATES) > 0.5:
                    add_issue(
                        dname, inv_no, "Tax Breakup / Rate Anomaly",
                        f"Effective GST rate appears to be {rate:.2f}%, which is not a standard GST slab (0/5/12/18/28%).",
                        "Verify multi-rate line items or extraction accuracy.",
                        "WARNING", doc_id, rec_id,
                    )

            # Potential ITC eligibility issues (Section 17(5) / uncertain)
            itc_st = r.get("itc_status", "")
            if "Ineligible" in itc_st or "Uncertain" in itc_st:
                add_issue(
                    dname, inv_no, "Potential ITC Eligibility Issue",
                    r.get("notes") or f"ITC status flagged as '{itc_st}'.",
                    "CA to confirm Sec 16/17(5) eligibility — NOT auto-claimed in GSTR-3B draft.",
                    "WARNING", doc_id, rec_id,
                )

        # Persist strictly scoped to client + return_period
        self.db.replace_gst_validation_issues(cid, rp, issues)

        # Export client-specific review report
        safe_id = sanitize_folder_name(cid, 20).upper()
        safe_name = sanitize_folder_name(cname, 40)
        client_out = self.paths.processed_data_dir / f"{safe_id}_{safe_name}" / rp / f"{cid}_{rp}_REVIEW_REPORT.xlsx"
        client_report = _write_review_workbook(client_out, issues, f"{cname} — {rp}")

        # Export master consolidated GST_REVIEW_REPORT.xlsx
        all_issues = self.db.get_gst_validation_issues()
        master_report = _write_review_workbook(
            self.paths.reports_dir / "GST_REVIEW_REPORT.xlsx", all_issues, "All Clients"
        )

        errors_count = sum(1 for i in issues if i["severity"] == "ERROR")
        return {
            "total_issues": len(issues),
            "errors": errors_count,
            "warnings": len(issues) - errors_count,
            "client_report": str(client_report),
            "master_report": str(master_report),
        }
