"""Phase 2 GSTR-2B Reconciliation Engine (JSON & Excel official formats).

Compares strictly per-client Purchase/Asset/Expense books against GSTR-2B portal data:
- Matched (Exact / Within ₹1 rounding)
- In Books Only (Not in GSTR-2B)
- In GSTR-2B Only (Not in Books)
- GSTIN Mismatch
- Invoice Number Mismatch
- Taxable Value Difference
- Tax Amount Difference
- Potential ITC Eligibility Issue
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import AppPaths
from .database import Database
from .folder_manager import sanitize_folder_name
from .gst_utils import (
    mmmyy_to_fy,
    normalize_invoice_number,
    parse_amount,
    round2,
    to_ddmmyyyy,
)

TOLERANCE = 1.0  # ₹1 rounding tolerance


def parse_gstr2b_json(json_path: Path) -> List[Dict[str, Any]]:
    """Parse official GSTN GSTR-2B JSON download (docdata.b2b + docdata.cdnr; flags docdata.isd as unsupported)."""
    raw = json.loads(json_path.read_text(encoding="utf-8-sig"))
    root = raw.get("data", raw) if isinstance(raw, dict) else {}
    docdata = root.get("docdata", root) if isinstance(root, dict) else {}
    b2b_list = docdata.get("b2b") or []
    cdnr_list = docdata.get("cdnr") or []
    isd_list = docdata.get("isd") or []

    rows: List[Dict[str, Any]] = []
    # 1. B2B invoices
    for supplier in b2b_list:
        sgstin = (supplier.get("ctin") or "").strip().upper()
        sname = (supplier.get("trdnm") or "").strip()
        for inv in supplier.get("inv") or []:
            txval = float(inv.get("txval") or 0)
            igst = float(inv.get("igst") or 0)
            cgst = float(inv.get("cgst") or 0)
            sgst = float(inv.get("sgst") or 0)
            cess = float(inv.get("cess") or 0)
            if txval == 0 and inv.get("items"):
                for it in inv["items"]:
                    txval += float(it.get("txval") or 0)
                    igst += float(it.get("igst") or 0)
                    cgst += float(it.get("cgst") or 0)
                    sgst += float(it.get("sgst") or 0)
                    cess += float(it.get("cess") or 0)
            total = float(inv.get("val") or (txval + igst + cgst + sgst + cess))
            itcavl = str(inv.get("itcavl") or "Y").strip().upper()
            rows.append(
                {
                    "supplier_gstin": sgstin,
                    "supplier_name": sname,
                    "invoice_number": str(inv.get("inum") or "").strip().upper(),
                    "invoice_date": to_ddmmyyyy(str(inv.get("dt") or inv.get("idt") or "")),
                    "invoice_type": str(inv.get("typ") or "R"),
                    "taxable_value": round2(txval),
                    "igst": round2(igst),
                    "cgst": round2(cgst),
                    "sgst": round2(sgst),
                    "cess": round2(cess),
                    "invoice_total": round2(total),
                    "itc_availability": "Yes" if itcavl.startswith("Y") else "No",
                }
            )

    # 2. CDNR Credit/Debit Notes (docdata.cdnr)
    for supplier in cdnr_list:
        sgstin = (supplier.get("ctin") or "").strip().upper()
        sname = (supplier.get("trdnm") or "").strip()
        for nt in supplier.get("nt") or []:
            nt_typ = str(nt.get("typ") or nt.get("ntty") or "").strip().upper()
            inv_type = "CDN_C" if nt_typ.startswith("C") else ("CDN_D" if nt_typ.startswith("D") else "CDN_UNCLEAR")
            txval = float(nt.get("txval") or 0)
            igst = float(nt.get("igst") or 0)
            cgst = float(nt.get("cgst") or 0)
            sgst = float(nt.get("sgst") or 0)
            cess = float(nt.get("cess") or 0)
            if txval == 0 and nt.get("items"):
                for it in nt["items"]:
                    txval += float(it.get("txval") or 0)
                    igst += float(it.get("igst") or 0)
                    cgst += float(it.get("cgst") or 0)
                    sgst += float(it.get("sgst") or 0)
                    cess += float(it.get("cess") or 0)
            total = float(nt.get("val") or (txval + igst + cgst + sgst + cess))
            itcavl = str(nt.get("itcavl") or "Y").strip().upper()
            rows.append(
                {
                    "supplier_gstin": sgstin,
                    "supplier_name": sname,
                    "invoice_number": str(nt.get("ntnum") or nt.get("nt_num") or "").strip().upper(),
                    "invoice_date": to_ddmmyyyy(str(nt.get("dt") or nt.get("nt_dt") or "")),
                    "invoice_type": inv_type,
                    "taxable_value": round2(txval),
                    "igst": round2(igst),
                    "cgst": round2(cgst),
                    "sgst": round2(sgst),
                    "cess": round2(cess),
                    "invoice_total": round2(total),
                    "itc_availability": "Yes" if itcavl.startswith("Y") else "No",
                }
            )

    # 3. ISD records flagged explicitly as unsupported (never silently dropped or auto-claimed!)
    for isd_party in isd_list:
        sgstin = (isd_party.get("ctin") or "").strip().upper()
        sname = (isd_party.get("trdnm") or "").strip()
        for doc in isd_party.get("doclist") or [{}]:
            rows.append(
                {
                    "supplier_gstin": sgstin,
                    "supplier_name": sname,
                    "invoice_number": str(doc.get("docnum") or "ISD_DOC").strip().upper(),
                    "invoice_date": to_ddmmyyyy(str(doc.get("docdt") or "")),
                    "invoice_type": "ISD_UNSUPPORTED",
                    "taxable_value": 0.0,
                    "igst": round2(float(doc.get("igst") or 0)),
                    "cgst": round2(float(doc.get("cgst") or 0)),
                    "sgst": round2(float(doc.get("sgst") or 0)),
                    "cess": round2(float(doc.get("cess") or 0)),
                    "invoice_total": 0.0,
                    "itc_availability": "No",
                }
            )
    return rows


def parse_gstr2b_excel(xlsx_path: Path) -> List[Dict[str, Any]]:
    """Parse GSTR-2B Excel sheet (auto-detects header row with GSTIN & Invoice Number)."""
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True, read_only=True)
    # Prefer sheet named B2B if present
    sheet_name = next((s for s in wb.sheetnames if "b2b" in s.lower() and "cdn" not in s.lower()), wb.sheetnames[0])
    ws = wb[sheet_name]
    raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()

    hdr_idx = -1
    col_map: Dict[str, int] = {}
    for idx, row in enumerate(raw_rows[:25]):
        low = [str(c or "").strip().lower() for c in row]
        if any("gstin" in c for c in low) and any("invoice" in c and "no" in c or "invoice number" in c or "inum" in c for c in low):
            hdr_idx = idx
            for ci, h in enumerate(low):
                if "gstin" in h and "gstin" not in col_map:
                    col_map["gstin"] = ci
                elif any(k in h for k in ("trade", "legal", "supplier name", "vendor")) and "name" not in col_map:
                    col_map["name"] = ci
                elif any(k in h for k in ("invoice number", "invoice no", "inv no", "inum")) and "inv_no" not in col_map:
                    col_map["inv_no"] = ci
                elif any(k in h for k in ("invoice date", "inv date", "dt")) and "inv_date" not in col_map:
                    col_map["inv_date"] = ci
                elif "taxable" in h and "txval" not in col_map:
                    col_map["txval"] = ci
                elif "integrated" in h or h == "igst":
                    col_map["igst"] = ci
                elif "central" in h or h == "cgst":
                    col_map["cgst"] = ci
                elif "state" in h or "ut tax" in h or h == "sgst":
                    col_map["sgst"] = ci
                elif "cess" in h:
                    col_map["cess"] = ci
                elif "invoice value" in h or "total" in h:
                    col_map["total"] = ci
                elif "itc availability" in h or "itc avl" in h:
                    col_map["itcavl"] = ci
            break

    if hdr_idx == -1:
        raise ValueError(
            "Could not detect GSTR-2B B2B columns (GSTIN and Invoice Number) in Excel file."
        )

    rows: List[Dict[str, Any]] = []
    for row in raw_rows[hdr_idx + 1:]:
        def g(k: str) -> Any:
            ci = col_map.get(k)
            return row[ci] if ci is not None and ci < len(row) else None

        gstin = str(g("gstin") or "").strip().upper()
        inv_no = str(g("inv_no") or "").strip().upper()
        if not gstin and not inv_no:
            continue
        txval = parse_amount(g("txval")) or 0.0
        igst = parse_amount(g("igst")) or 0.0
        cgst = parse_amount(g("cgst")) or 0.0
        sgst = parse_amount(g("sgst")) or 0.0
        cess = parse_amount(g("cess")) or 0.0
        total = parse_amount(g("total")) or round2(txval + igst + cgst + sgst + cess)
        itc_raw = str(g("itcavl") or "Yes").strip()
        rows.append(
            {
                "supplier_gstin": gstin,
                "supplier_name": str(g("name") or "").strip(),
                "invoice_number": inv_no,
                "invoice_date": to_ddmmyyyy(str(g("inv_date") or "")),
                "invoice_type": "R",
                "taxable_value": round2(txval),
                "igst": round2(igst),
                "cgst": round2(cgst),
                "sgst": round2(sgst),
                "cess": round2(cess),
                "invoice_total": round2(total),
                "itc_availability": "No" if itc_raw.lower().startswith("n") else "Yes",
            }
        )
    return rows


def _inv_digits_only(inv_no: str) -> str:
    m = re.findall(r"\d+", inv_no or "")
    return m[-1].lstrip("0") if m else ""


class GSTR2BReconciler:
    """Performs strict client-wise GSTR-2B reconciliation and generates Excel reports."""

    def __init__(self, paths: AppPaths, db: Database) -> None:
        self.paths = paths
        self.db = db

    def import_gstr2b_file(self, client: Dict[str, Any], return_period: str, file_path: Path | str) -> int:
        p = Path(file_path)
        if not p.exists():
            raise FileNotFoundError(f"GSTR-2B file not found: {p}")
        ext = p.suffix.lower()
        if ext == ".json":
            rows = parse_gstr2b_json(p)
        elif ext in (".xlsx", ".xlsm"):
            rows = parse_gstr2b_excel(p)
        else:
            raise ValueError("GSTR-2B import supports official .json or .xlsx files only.")
        return self.db.replace_gstr2b_records(client["client_id"], return_period.upper(), rows, p.name)

    def reconcile(self, client: Dict[str, Any], return_period: str) -> Dict[str, Any]:
        cid = client["client_id"]
        cname = client["client_name"]
        rp = return_period.upper()
        fy = mmmyy_to_fy(rp)

        # Books: purchase + fixed assets + GST-bearing expenses strictly for this client+period
        all_recs = self.db.get_extracted_records(cid, rp)
        books = [r for r in all_recs if r["record_type"] in ("PURCHASE", "FIXED_ASSET", "EXPENSE")]
        portal = self.db.get_gstr2b_records(cid, rp)

        matched_portal_idxs: set[int] = set()
        results: List[Dict[str, Any]] = []
        stats = {
            "Matched": 0,
            "Books Only (Not in GSTR-2B)": 0,
            "GSTR-2B Only (Not in Books)": 0,
            "GSTIN Mismatch": 0,
            "Invoice Number Mismatch": 0,
            "Taxable Value Difference": 0,
            "Tax Amount Difference": 0,
            "ITC Eligibility Issue": 0,
            "Manual Review (Note / ISD)": 0,
        }

        for b in books:
            b_gstin = (b.get("party_gstin") or "").strip().upper()
            b_inv = (b.get("invoice_number") or "").strip().upper()
            b_norm = normalize_invoice_number(b_inv)
            b_sub = (b.get("doc_subtype") or "INVOICE").upper()
            b_tx = round2(b.get("taxable_value") or 0)
            b_tax = round2((b.get("cgst") or 0) + (b.get("sgst") or 0) + (b.get("igst") or 0) + (b.get("cess") or 0))
            b_itc_flag = "Ineligible" in (b.get("itc_status") or "")

            def _type_compatible(portal_type: str) -> bool:
                if portal_type in ("ISD_UNSUPPORTED", "CDN_UNCLEAR"):
                    return False
                if b_sub == "CREDIT_NOTE":
                    return portal_type == "CDN_C"
                if b_sub == "DEBIT_NOTE":
                    return portal_type == "CDN_D"
                return not portal_type.startswith("CDN_")

            # Pass 1: Exact GSTIN + normalized Invoice/Note Number + compatible type
            match_idx = None
            match_mode = ""
            for idx, p in enumerate(portal):
                if idx in matched_portal_idxs or not _type_compatible(p.get("invoice_type", "R")):
                    continue
                if b_gstin and b_gstin == p["supplier_gstin"] and b_norm and b_norm == normalize_invoice_number(p["invoice_number"]):
                    match_idx = idx
                    match_mode = "EXACT_KEY"
                    break

            # Pass 2: Same Invoice/Note Number, DIFFERENT GSTIN (compatible type)
            if match_idx is None and b_norm:
                for idx, p in enumerate(portal):
                    if idx in matched_portal_idxs or not _type_compatible(p.get("invoice_type", "R")):
                        continue
                    if b_norm == normalize_invoice_number(p["invoice_number"]) and b_gstin != p["supplier_gstin"]:
                        match_idx = idx
                        match_mode = "GSTIN_MISMATCH"
                        break

            # Pass 3: Same GSTIN + trailing digits match (compatible type)
            if match_idx is None and b_gstin and b_inv:
                b_dig = _inv_digits_only(b_inv)
                for idx, p in enumerate(portal):
                    if idx in matched_portal_idxs or not _type_compatible(p.get("invoice_type", "R")):
                        continue
                    if b_gstin == p["supplier_gstin"] and b_dig and b_dig == _inv_digits_only(p["invoice_number"]):
                        if abs(b_tx - p["taxable_value"]) <= 5.0:
                            match_idx = idx
                            match_mode = "INV_NO_MISMATCH"
                            break

            if match_idx is None:
                status = "Manual Review (Note / ISD)" if b_sub in ("CREDIT_NOTE", "DEBIT_NOTE") else "Books Only (Not in GSTR-2B)"
                stats[status] += 1
                note_msg = (
                    f"Purchase {b_sub} not matched in GSTR-2B CDNR — manual review required; ITC NOT adjusted."
                    if b_sub in ("CREDIT_NOTE", "DEBIT_NOTE")
                    else "Follow up with supplier to upload in GSTR-1 / IFF before claiming ITC."
                )
                results.append({
                    "status": status,
                    "books_gstin": b_gstin,
                    "portal_gstin": "",
                    "supplier": b.get("party_name", ""),
                    "books_inv": b_inv,
                    "portal_inv": "",
                    "books_date": b.get("invoice_date", ""),
                    "portal_date": "",
                    "books_taxable": b_tx,
                    "portal_taxable": 0.0,
                    "taxable_diff": b_tx,
                    "books_tax": b_tax,
                    "portal_tax": 0.0,
                    "tax_diff": b_tax,
                    "itc_note": note_msg,
                })
                continue

            matched_portal_idxs.add(match_idx)
            p = portal[match_idx]
            p_tax = round2(p["cgst"] + p["sgst"] + p["igst"] + p["cess"])
            tx_diff = round2(b_tx - p["taxable_value"])
            tax_diff = round2(b_tax - p_tax)

            reasons: List[str] = []
            if match_mode == "GSTIN_MISMATCH":
                status = "GSTIN Mismatch"
                reasons.append(f"Books GSTIN {b_gstin or '(blank)'} vs 2B {p['supplier_gstin']}.")
            elif match_mode == "INV_NO_MISMATCH":
                status = "Invoice Number Mismatch"
                reasons.append(f"Books '{b_inv}' vs 2B '{p['invoice_number']}'.")
            elif abs(tx_diff) > TOLERANCE:
                status = "Taxable Value Difference"
                reasons.append(f"Diff ₹{tx_diff:,.2f} (Books vs 2B).")
            elif abs(tax_diff) > TOLERANCE:
                status = "Tax Amount Difference"
                reasons.append(f"Tax diff ₹{tax_diff:,.2f} (Books vs 2B).")
            elif p.get("itc_availability") == "No" or b_itc_flag:
                status = "ITC Eligibility Issue"
                reasons.append("2B marks ITC unavailable or invoice flagged Sec 17(5) — review before claiming.")
            else:
                status = "Matched"
                reasons.append("Matched within tolerance.")

            stats[status] += 1
            results.append({
                "status": status,
                "books_gstin": b_gstin,
                "portal_gstin": p["supplier_gstin"],
                "supplier": p["supplier_name"] or b.get("party_name", ""),
                "books_inv": b_inv,
                "portal_inv": p["invoice_number"],
                "books_date": b.get("invoice_date", ""),
                "portal_date": p["invoice_date"],
                "books_taxable": b_tx,
                "portal_taxable": p["taxable_value"],
                "taxable_diff": tx_diff,
                "books_tax": b_tax,
                "portal_tax": p_tax,
                "tax_diff": tax_diff,
                "itc_note": " ".join(reasons),
            })

        # Unmatched GSTR-2B rows -> ISD / unclear notes go to Manual Review; others to GSTR-2B Only
        for idx, p in enumerate(portal):
            if idx in matched_portal_idxs:
                continue
            p_tax = round2(p["cgst"] + p["sgst"] + p["igst"] + p["cess"])
            ptype = p.get("invoice_type", "R")
            if ptype == "ISD_UNSUPPORTED":
                status = "Manual Review (Note / ISD)"
                note = "UNSUPPORTED ISD record in GSTR-2B — manual review required; NOT auto-claimed in GSTR-3B."
            elif ptype in ("CDN_C", "CDN_D", "CDN_UNCLEAR"):
                status = "Manual Review (Note / ISD)"
                note = f"GSTR-2B {ptype} note not matched in books — manual review required."
            else:
                status = "GSTR-2B Only (Not in Books)"
                note = "Missing purchase invoice in books — request invoice from client/supplier before claiming ITC."
            stats[status] += 1
            results.append({
                "status": status,
                "books_gstin": "",
                "portal_gstin": p["supplier_gstin"],
                "supplier": p["supplier_name"],
                "books_inv": "",
                "portal_inv": p["invoice_number"],
                "books_date": "",
                "portal_date": p["invoice_date"],
                "books_taxable": 0.0,
                "portal_taxable": p["taxable_value"],
                "taxable_diff": round2(-p["taxable_value"]),
                "books_tax": 0.0,
                "portal_tax": p_tax,
                "tax_diff": round2(-p_tax),
                "itc_note": note,
            })

        # Write Reconciliation Excel Report
        safe_id = sanitize_folder_name(cid, 20).upper()
        safe_name = sanitize_folder_name(cname, 40)
        out_dir = self.paths.processed_data_dir / f"{safe_id}_{safe_name}" / rp
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / f"{cid}_{rp}_GSTR2B_RECONCILIATION.xlsx"

        wb = openpyxl.Workbook()
        sum_ws = wb.active
        sum_ws.title = "SUMMARY"
        sum_ws["A1"] = f"GSTR-2B RECONCILIATION SUMMARY — {cname} ({rp})"
        sum_ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
        sum_ws.append([])
        sum_ws.append(["Category", "Count"])
        for ref in ("A3", "B3"):
            sum_ws[ref].fill = PatternFill("solid", fgColor="1B4F72")
            sum_ws[ref].font = Font(bold=True, color="FFFFFF")
        for k, v in stats.items():
            sum_ws.append([k, v])
        sum_ws.append(["Total Books Rows", len(books)])
        sum_ws.append(["Total GSTR-2B Rows", len(portal)])
        sum_ws.column_dimensions["A"].width = 36
        sum_ws.column_dimensions["B"].width = 16

        ws = wb.create_sheet(title="RECONCILIATION")
        headers = [
            "Reconciliation Status", "Supplier Name", "Books GSTIN", "2B GSTIN",
            "Books Inv No", "2B Inv No", "Books Date", "2B Date",
            "Books Taxable", "2B Taxable", "Taxable Diff",
            "Books Tax", "2B Tax", "Tax Diff", "Action / Notes",
        ]
        ws.append(headers)
        thin = Side(border_style="thin", color="D0D7DE")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=ci)
            c.fill = PatternFill("solid", fgColor="1B4F72")
            c.font = Font(bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border

        green = PatternFill("solid", fgColor="D1E7DD")
        yellow = PatternFill("solid", fgColor="FFF3CD")
        red = PatternFill("solid", fgColor="F8D7DA")

        for ri, row in enumerate(results, start=2):
            vals = [
                row["status"], row["supplier"], row["books_gstin"], row["portal_gstin"],
                row["books_inv"], row["portal_inv"], row["books_date"], row["portal_date"],
                row["books_taxable"], row["portal_taxable"], row["taxable_diff"],
                row["books_tax"], row["portal_tax"], row["tax_diff"], row["itc_note"],
            ]
            ws.append(vals)
            fill = green if row["status"] == "Matched" else (red if "Books Only" in row["status"] or "GSTIN" in row["status"] else yellow)
            for ci in range(1, len(headers) + 1):
                c = ws.cell(row=ri, column=ci)
                c.border = border
                c.alignment = Alignment(vertical="center", wrap_text=True)
                if ci == 1:
                    c.fill = fill
                if ci in (9, 10, 11, 12, 13, 14):
                    c.number_format = "#,##0.00"
                    c.alignment = Alignment(horizontal="right", vertical="center")
        for ci in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 18 if ci not in (2, 15) else 34
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"
        wb.active = 1
        wb.save(out_path)

        # Update return status tracking
        has_diff = any(v > 0 for k, v in stats.items() if k != "Matched")
        recon_label = "Reconciled (Differences Found)" if has_diff else ("Matched" if portal else "No GSTR-2B Data")
        self.db.upsert_gst_return_status({
            "client_id": cid,
            "financial_year": fy,
            "return_period": rp,
            "return_type": "GSTR2B_RECON",
            "prep_status": "Prepared",
            "recon_status": recon_label,
            "approval_status": "Pending CA Review",
            "output_file": str(out_path),
            "notes": f"Matched={stats['Matched']}, BooksOnly={stats['Books Only (Not in GSTR-2B)']}, 2BOnly={stats['GSTR-2B Only (Not in Books)']}",
        })

        return {"stats": stats, "report_path": str(out_path), "recon_status": recon_label, "rows": results}
