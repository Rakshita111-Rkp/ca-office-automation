"""Phase 2 GST Return Preparation: GSTR-1 (Excel + GSTN-schema JSON), GSTR-3B (Excel), GSTR-9 (FY Excel).

STRICT RULES:
- Never mixes clients.
- Never invents missing tax rates or invoice values.
- Never auto-claims uncertain or Sec 17(5) ITC in GSTR-3B.
- Every output is explicitly marked DRAFT — PENDING CA REVIEW & HUMAN APPROVAL.
- Always recommend validating generated JSON in the official GST Offline Tool from gst.gov.in before upload.
"""

from __future__ import annotations

import json
import re
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import AppPaths
from .database import Database
from .folder_manager import sanitize_folder_name
from .gst_utils import (
    fy_months_mmmyy,
    mmmyy_to_fy,
    mmmyy_to_mmyyyy,
    resolve_pos_code,
    round2,
    validate_gstin,
)

# Effective 1 Aug 2024 vide Notification No. 12/2024 - Central Tax (Rule 59(4))
B2CL_THRESHOLD = 100000.0
# Optional JSON schema version: pass explicitly or set in settings if required by current Offline Tool;
# never hardcode a stale version string.
DEFAULT_GSTR1_VERSION: Optional[str] = None


def _natural_sort_key(text: str) -> List[Any]:
    """Natural sort key so 'ST-2' precedes 'ST-10'."""
    parts = re.split(r"(\d+)", str(text or ""))
    return [int(p) if p.isdigit() else p.upper() for p in parts]


def _split_series_and_num(inum: str) -> Tuple[str, Optional[int]]:
    """Extract (series_prefix, trailing_integer) for Table 13 grouping & gap checks."""
    s = (inum or "").strip().upper()
    m = re.match(r"^(.*?)(\d+)$", s)
    if not m:
        return s or "UNNUMBERED", None
    return (m.group(1) or "NUM"), int(m.group(2))


def _is_cancelled_record(rec: Dict[str, Any]) -> bool:
    """Detect explicitly cancelled invoices/notes without guessing."""
    sub = str(rec.get("doc_subtype") or "").upper()
    notes = str(rec.get("notes") or "").upper()
    itc = str(rec.get("itc_status") or "").upper()
    return (
        "CANCEL" in sub
        or "CANCELLED" in notes
        or "CANCELED" in notes
        or "CANCELLED" in itc
    )


def _extract_optional_field(rec: Dict[str, Any], key: str) -> str:
    val = rec.get(key)
    return str(val).strip() if val is not None else ""


def _header_style(ws, row_idx: int, col_count: int) -> None:
    fill = PatternFill("solid", fgColor="1B4F72")
    font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ci in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=ci)
        c.fill = fill
        c.font = font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _autosize(ws, col_count: int) -> None:
    for ci in range(1, col_count + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 19


class GSTReturnPreparer:
    """Prepares draft GSTR-1, GSTR-3B, and GSTR-9 files strictly per client & period."""

    def __init__(self, paths: AppPaths, db: Database) -> None:
        self.paths = paths
        self.db = db

    def _client_gst_dir(self, client: Dict[str, Any], subfolder: str) -> Path:
        safe_id = sanitize_folder_name(client["client_id"], 20).upper()
        safe_name = sanitize_folder_name(client["client_name"], 40)
        d = self.paths.gst_returns_dir / f"{safe_id}_{safe_name}" / subfolder.upper()
        d.mkdir(parents=True, exist_ok=True)
        return d

    # -----------------------------------------------------------------
    # A. GSTR-1 DRAFT (Excel + GSTN-schema-aligned JSON)
    # -----------------------------------------------------------------
    def prepare_gstr1(
        self,
        client: Dict[str, Any],
        return_period: str,
        prev_fy_turnover: float = 0.0,
        cur_fy_turnover: float = 0.0,
        schema_version: Optional[str] = DEFAULT_GSTR1_VERSION,
        write_review_report: bool = False,
    ) -> Dict[str, Any]:
        cid = client["client_id"]
        cname = client["client_name"]
        client_gstin = (client.get("gstin") or "").strip().upper()
        client_state = client_gstin[:2] if len(client_gstin) >= 2 and client_gstin[:2].isdigit() else ""
        rp = return_period.upper()
        fy = mmmyy_to_fy(rp)
        fp = mmmyy_to_mmyyyy(rp)

        sales = self.db.get_extracted_records(cid, rp, record_type="SALES")

        b2b_groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        b2cl_groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        b2cl_rows: List[Dict[str, Any]] = []
        b2cs_map: Dict[tuple, Dict[str, Any]] = {}
        cdnr_groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        cdnr_rows: List[Dict[str, Any]] = []
        exp_groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        exp_rows: List[Dict[str, Any]] = []
        b2b_recs: List[Dict[str, Any]] = []
        b2cs_recs: List[Dict[str, Any]] = []
        unsupported_rows: List[Dict[str, Any]] = []

        # Separate Table 12 HSN accumulators (never double-count B2B vs B2C!)
        hsn_b2b_map: Dict[tuple, Dict[str, Any]] = {}
        hsn_b2c_map: Dict[tuple, Dict[str, Any]] = {}
        missing_hsn_records: List[Dict[str, Any]] = []

        # Validation issues (never silently fix or guess values!)
        validation_issues: List[Dict[str, Any]] = []

        def _add_issue(doc_name: str, inv_no: str, issue: str, reason: str, action: str, severity: str = "WARNING") -> None:
            validation_issues.append({
                "client_name": cname,
                "financial_year": fy,
                "return_period": rp,
                "document_name": doc_name,
                "invoice_number": inv_no,
                "detected_issue": issue,
                "reason": reason,
                "suggested_action": action,
                "approval_status": "Pending CA Review",
                "severity": severity,
            })

        # Header validation
        if not client_gstin:
            _add_issue("CLIENT_MASTER.xlsx", "", "Missing Client GSTIN", "Header GSTIN is blank.", "Enter valid 15-character client GSTIN.", "ERROR")
        else:
            ok_cg, msg_cg = validate_gstin(client_gstin)
            if not ok_cg:
                _add_issue("CLIENT_MASTER.xlsx", "", "Invalid Client GSTIN", msg_cg, "Correct client GSTIN before portal upload.", "ERROR")
        if not fp:
            _add_issue("RETURN_PERIOD", "", "Invalid Return Period", f"Cannot convert '{rp}' to MMYYYY.", "Use MMMYY format (e.g. DEC26).", "ERROR")

        # Track duplicates & Table 13 document series
        seen_inums: Dict[Tuple[int, str], int] = defaultdict(int)
        # series_tracker[(doc_num, series_prefix)] -> list of dicts
        series_tracker: Dict[Tuple[int, str], List[Dict[str, Any]]] = defaultdict(list)

        # Source totals for HSN reconciliation (credit notes negate outward value)
        src_b2b_totals = {"txval": 0.0, "iamt": 0.0, "camt": 0.0, "samt": 0.0, "csamt": 0.0}
        src_b2c_totals = {"txval": 0.0, "iamt": 0.0, "camt": 0.0, "samt": 0.0, "csamt": 0.0}

        def _accumulate_hsn(target_map: Dict[tuple, Dict[str, Any]], rec: Dict[str, Any], sign: float, bucket_label: str) -> None:
            hsn_code = (rec.get("hsn_sac") or "").strip().upper()
            uqc = _extract_optional_field(rec, "uqc").upper()
            qty_raw = rec.get("qty")
            qty_val = float(qty_raw) if qty_raw is not None else 0.0
            desc = _extract_optional_field(rec, "description") or _extract_optional_field(rec, "asset_description")
            rt = round2(rec.get("tax_rate") or 0)
            txval = round2(sign * (rec.get("taxable_value") or 0))
            iamt = round2(sign * (rec.get("igst") or 0))
            camt = round2(sign * (rec.get("cgst") or 0))
            samt = round2(sign * (rec.get("sgst") or 0))
            csamt = round2(sign * (rec.get("cess") or 0))
            raw_line_tot = rec.get("invoice_total")
            line_val = round2(sign * raw_line_tot) if raw_line_tot is not None else round2(txval + iamt + camt + samt + csamt)

            inum = (rec.get("invoice_number") or "").strip()
            dname = rec.get("document_name", "")

            if not hsn_code:
                missing_hsn_records.append(rec)
                _add_issue(
                    dname, inum, "Missing HSN/SAC Code",
                    f"{bucket_label} invoice has no HSN/SAC code — NOT fabricated and NOT silently discarded.",
                    "Enter verified HSN/SAC code (4/6/8 digits per turnover rules) before generating final JSON.",
                    "ERROR",
                )
                return

            # Services (SAC starting with 99) use 'NA' UQC per GSTN rules; goods need actual UQC
            is_sac = hsn_code.startswith("99")
            if not uqc:
                if is_sac:
                    uqc = "NA"
                else:
                    _add_issue(
                        dname, inum, "Missing UQC",
                        f"Goods HSN '{hsn_code}' in {bucket_label} is missing Unit Quantity Code (UQC) — NOT guessed.",
                        "Provide official GSTN UQC (e.g., NOS, PCS, KGS) and quantity before final upload.",
                        "WARNING",
                    )
            if not is_sac and qty_raw is None:
                _add_issue(
                    dname, inum, "Missing Quantity",
                    f"Goods HSN '{hsn_code}' in {bucket_label} has no quantity extracted — NOT invented.",
                    "Confirm actual quantity from invoice.",
                    "WARNING",
                )

            key = (hsn_code, uqc or "", rt)
            if key not in target_map:
                entry: Dict[str, Any] = {
                    "hsn_sc": hsn_code,
                    "desc": desc[:30] if desc else "",
                    "uqc": uqc or "",
                    "qty": 0.0,
                    "val": 0.0,
                    "rt": rt,
                    "txval": 0.0,
                    "iamt": 0.0,
                    "camt": 0.0,
                    "samt": 0.0,
                    "csamt": 0.0,
                }
                target_map[key] = entry
            target_map[key]["val"] = round2(target_map[key]["val"] + line_val)
            target_map[key]["txval"] = round2(target_map[key]["txval"] + txval)
            target_map[key]["iamt"] = round2(target_map[key]["iamt"] + iamt)
            target_map[key]["camt"] = round2(target_map[key]["camt"] + camt)
            target_map[key]["samt"] = round2(target_map[key]["samt"] + samt)
            target_map[key]["csamt"] = round2(target_map[key]["csamt"] + csamt)
            target_map[key]["qty"] = round2(target_map[key]["qty"] + (sign * qty_val))

        for s in sales:
            dname = s.get("document_name", "")
            inum = (s.get("invoice_number") or "").strip()
            idt = (s.get("invoice_date") or "").strip()
            subtype = (s.get("doc_subtype") or "INVOICE").upper()
            is_cancelled = _is_cancelled_record(s)

            # Determine Table 13 doc_num: 1=Invoices for outward supply, 4=Debit Note, 5=Credit Note
            if "DEBIT" in subtype:
                doc_num = 4
            elif "CREDIT" in subtype:
                doc_num = 5
            else:
                doc_num = 1

            # Record EVERY document (active or cancelled!) in Table 13 doc_issue tracker
            if inum:
                prefix, seq_no = _split_series_and_num(inum)
                series_tracker[(doc_num, prefix)].append({
                    "inum": inum,
                    "seq_no": seq_no,
                    "cancelled": is_cancelled,
                    "doc_name": dname,
                })
                seen_inums[(doc_num, inum.upper())] += 1
                if seen_inums[(doc_num, inum.upper())] > 1:
                    _add_issue(
                        dname, inum, "Duplicate Invoice Number",
                        f"Document number '{inum}' appears {seen_inums[(doc_num, inum.upper())]} times in GSTR-1 period {rp}.",
                        "Remove duplicate or confirm cancellation/amendment before upload.",
                        "ERROR",
                    )
            else:
                _add_issue(dname, "", "Missing Invoice Number", "Document has no invoice/note number.", "Enter exact document number.", "ERROR")

            # Cancelled documents appear in Table 13 count ONLY — excluded from taxable outward tables!
            if is_cancelled:
                continue

            # Mandatory field checks (never invent missing values!)
            if not idt:
                _add_issue(dname, inum, "Missing Invoice Date", "Invoice/note date is blank.", "Enter DD-MM-YYYY date from source document.", "ERROR")

            raw_tx = s.get("taxable_value")
            txval = round2(raw_tx or 0)
            camt = round2(s.get("cgst") or 0)
            samt = round2(s.get("sgst") or 0)
            iamt = round2(s.get("igst") or 0)
            csamt = round2(s.get("cess") or 0)
            raw_tot = s.get("invoice_total")
            tax_sum = round2(camt + samt + iamt + csamt)
            val = round2(raw_tot if raw_tot is not None else (txval + tax_sum))
            rt_raw = s.get("tax_rate")
            rt = round2(rt_raw or 0)
            if raw_tx is None:
                _add_issue(dname, inum, "Missing Taxable Value", "Taxable value is missing — NOT invented.", "Verify taxable value on original document.", "ERROR")
            if rt_raw is None and tax_sum > 0:
                _add_issue(dname, inum, "Missing Tax Rate", "Tax amounts exist but GST rate (%) is missing.", "Enter correct tax rate slab.", "ERROR")
            if raw_tx is not None and raw_tot is not None and abs(round2(raw_tot - (txval + tax_sum))) > 1.0:
                _add_issue(
                    dname, inum, "Tax Calculation / Total Mismatch",
                    f"Taxable ({txval:,.2f}) + Tax ({tax_sum:,.2f}) = {txval + tax_sum:,.2f} vs Total ({val:,.2f}).",
                    "Check round-off, discounts, or extraction accuracy.",
                    "ERROR",
                )

            ctin = (s.get("party_gstin") or "").strip().upper()
            pos_raw = s.get("place_of_supply", "")
            pos = resolve_pos_code(pos_raw, fallback_gstin=ctin or client_gstin)
            if not pos and subtype != "EXPORT":
                _add_issue(dname, inum, "Missing Place of Supply", "Place of supply could not be determined.", "Enter 2-digit GST State Code.", "ERROR")
                pos = "97"
            elif subtype == "EXPORT" and not pos:
                pos = "96"

            nature = (s.get("nature_of_supply") or "").upper()
            if not nature or nature == "UNCERTAIN":
                if subtype == "EXPORT":
                    nature = "EXPORT"
                elif pos and client_state:
                    nature = "INTRA" if pos == client_state else "INTER"
                elif iamt > 0 and camt == 0 and samt == 0:
                    nature = "INTER"
                elif (camt > 0 or samt > 0) and iamt == 0:
                    nature = "INTRA"
                else:
                    _add_issue(dname, inum, "Uncertain Supply Classification", "Cannot classify INTRA vs INTER supply confidently.", "Confirm Place of Supply and tax heads.", "ERROR")
                    nature = "INTRA"

            # Check IGST vs CGST/SGST consistency
            if nature == "INTRA" and iamt > 0 and camt == 0 and samt == 0:
                _add_issue(dname, inum, "Wrong Tax Head (INTRA has IGST)", "Intra-state supply shows IGST instead of CGST+SGST.", "Confirm Place of Supply / tax charged.", "ERROR")
            if nature == "INTER" and (camt > 0 or samt > 0) and iamt == 0:
                _add_issue(dname, inum, "Wrong Tax Head (INTER has CGST/SGST)", "Inter-state supply shows CGST/SGST instead of IGST.", "Confirm Place of Supply / tax charged.", "ERROR")

            rchrg = (s.get("reverse_charge") or "N").upper()
            if rchrg not in ("Y", "N"):
                rchrg = "N"

            # --- Classify into EXACTLY ONE GSTR-1 section ---
            if subtype == "EXPORT":
                exp_rows.append(s)
                exp_typ = "WPAY" if iamt > 0 else "WOPAY"
                exp_inv: Dict[str, Any] = {
                    "inum": inum,
                    "idt": idt,
                    "val": val,
                    "itms": [
                        {"txval": txval, "rt": rt, "iamt": iamt, "csamt": csamt}
                    ],
                }
                sbpcode = _extract_optional_field(s, "sbpcode")
                sbnum = _extract_optional_field(s, "sbnum")
                sbdt = _extract_optional_field(s, "sbdt")
                if sbpcode:
                    exp_inv["sbpcode"] = sbpcode
                if sbnum:
                    exp_inv["sbnum"] = sbnum
                if sbdt:
                    exp_inv["sbdt"] = sbdt
                if not (sbpcode and sbnum and sbdt):
                    _add_issue(
                        dname, inum, "Export Shipping Bill Details Missing",
                        f"Export ({exp_typ}) has no port code / shipping bill number / date stored (required for goods exports).",
                        "Add sbpcode/sbnum/sbdt in official GST Offline Tool if goods export; ignore only for service exports.",
                        "WARNING",
                    )
                exp_groups[exp_typ].append(exp_inv)
                src_b2c_totals["txval"] = round2(src_b2c_totals["txval"] + txval)
                src_b2c_totals["iamt"] = round2(src_b2c_totals["iamt"] + iamt)
                src_b2c_totals["csamt"] = round2(src_b2c_totals["csamt"] + csamt)
                _accumulate_hsn(hsn_b2c_map, s, +1.0, "B2C/EXP")

            elif subtype in ("CREDIT_NOTE", "DEBIT_NOTE"):
                ntty = "C" if subtype == "CREDIT_NOTE" else "D"
                sign = -1.0 if ntty == "C" else +1.0
                if ctin:
                    ok_ctin, msg_ctin = validate_gstin(ctin)
                    if not ok_ctin:
                        _add_issue(dname, inum, "Invalid CDNR Recipient GSTIN", msg_ctin, "Verify recipient GSTIN before upload.", "ERROR")
                    cdnr_rows.append(s)
                    nt_obj: Dict[str, Any] = {
                        "ntty": ntty,
                        "nt_num": inum,
                        "nt_dt": idt,
                        "val": val,
                        "pos": pos,
                        "rchrg": rchrg,
                        "inv_typ": "R",
                        "itms": [
                            {
                                "num": 1,
                                "itm_det": {
                                    "rt": rt,
                                    "txval": txval,
                                    "iamt": iamt,
                                    "camt": camt,
                                    "samt": samt,
                                    "csamt": csamt,
                                },
                            }
                        ],
                    }
                    orig_inum = _extract_optional_field(s, "orig_inv_no")
                    orig_idt = _extract_optional_field(s, "orig_inv_date")
                    if orig_inum:
                        nt_obj["inum"] = orig_inum
                    if orig_idt:
                        nt_obj["idt"] = orig_idt
                    if not (orig_inum and orig_idt):
                        _add_issue(
                            dname, inum, "CDNR Original Invoice Ref Missing",
                            "Credit/Debit note is missing original invoice number/date (orig_inv_no/orig_inv_date) — NOT guessed.",
                            "Fill original invoice number and date using CA Corrections Excel.",
                            "WARNING",
                        )
                    cdnr_groups[ctin].append(nt_obj)
                    src_b2b_totals["txval"] = round2(src_b2b_totals["txval"] + sign * txval)
                    src_b2b_totals["iamt"] = round2(src_b2b_totals["iamt"] + sign * iamt)
                    src_b2b_totals["camt"] = round2(src_b2b_totals["camt"] + sign * camt)
                    src_b2b_totals["samt"] = round2(src_b2b_totals["samt"] + sign * samt)
                    src_b2b_totals["csamt"] = round2(src_b2b_totals["csamt"] + sign * csamt)
                    _accumulate_hsn(hsn_b2b_map, s, sign, "B2B/CDNR")
                else:
                    # Unregistered CDN (CDNUR) requires special classification (B2CL/EXPWP/EXPWOP) — flag!
                    unsupported_rows.append(s)
                    _add_issue(
                        dname, inum, "Unregistered Credit/Debit Note (CDNUR)",
                        "Note has no recipient GSTIN — requires manual CDNUR classification (B2CL / EXPWP / EXPWOP).",
                        "Confirm and enter manually in GST Offline Tool Table 9B (Unregistered).",
                        "ERROR",
                    )

            elif subtype != "INVOICE":
                unsupported_rows.append(s)
                _add_issue(
                    dname, inum, "Unsupported Document Subtype",
                    f"Subtype '{subtype}' is not automatically mapped in GSTR-1 JSON.",
                    "Review and report manually in appropriate GSTR-1 table.",
                    "ERROR",
                )

            elif ctin:
                ok_ctin, msg_ctin = validate_gstin(ctin)
                if not ok_ctin:
                    _add_issue(dname, inum, "Invalid B2B Customer GSTIN", msg_ctin, "Verify recipient GSTIN before upload.", "ERROR")
                b2b_recs.append(s)
                b2b_groups[ctin].append({
                    "inum": inum,
                    "idt": idt,
                    "val": val,
                    "pos": pos,
                    "rchrg": rchrg,
                    "inv_typ": "R",
                    "itms": [
                        {
                            "num": 1,
                            "itm_det": {
                                "rt": rt,
                                "txval": txval,
                                "iamt": iamt,
                                "camt": camt,
                                "samt": samt,
                                "csamt": csamt,
                            },
                        }
                    ],
                })
                src_b2b_totals["txval"] = round2(src_b2b_totals["txval"] + txval)
                src_b2b_totals["iamt"] = round2(src_b2b_totals["iamt"] + iamt)
                src_b2b_totals["camt"] = round2(src_b2b_totals["camt"] + camt)
                src_b2b_totals["samt"] = round2(src_b2b_totals["samt"] + samt)
                src_b2b_totals["csamt"] = round2(src_b2b_totals["csamt"] + csamt)
                _accumulate_hsn(hsn_b2b_map, s, +1.0, "B2B")

            elif nature == "INTER" and val > B2CL_THRESHOLD:
                b2cl_rows.append(s)
                b2cl_groups[pos].append({
                    "inum": inum,
                    "idt": idt,
                    "val": val,
                    "itms": [
                        {
                            "num": 1,
                            "itm_det": {
                                "rt": rt,
                                "txval": txval,
                                "iamt": iamt,
                                "csamt": csamt,
                            },
                        }
                    ],
                })
                src_b2c_totals["txval"] = round2(src_b2c_totals["txval"] + txval)
                src_b2c_totals["iamt"] = round2(src_b2c_totals["iamt"] + iamt)
                src_b2c_totals["csamt"] = round2(src_b2c_totals["csamt"] + csamt)
                _accumulate_hsn(hsn_b2c_map, s, +1.0, "B2C/B2CL")

            else:
                b2cs_recs.append(s)
                sply_ty = "INTER" if nature == "INTER" else "INTRA"
                key = (sply_ty, pos, rt)
                if key not in b2cs_map:
                    b2cs_map[key] = {"sply_ty": sply_ty, "pos": pos, "typ": "OE", "rt": rt, "txval": 0.0, "iamt": 0.0, "camt": 0.0, "samt": 0.0, "csamt": 0.0}
                b2cs_map[key]["txval"] = round2(b2cs_map[key]["txval"] + txval)
                b2cs_map[key]["iamt"] = round2(b2cs_map[key]["iamt"] + iamt)
                b2cs_map[key]["camt"] = round2(b2cs_map[key]["camt"] + camt)
                b2cs_map[key]["samt"] = round2(b2cs_map[key]["samt"] + samt)
                b2cs_map[key]["csamt"] = round2(b2cs_map[key]["csamt"] + csamt)
                src_b2c_totals["txval"] = round2(src_b2c_totals["txval"] + txval)
                src_b2c_totals["iamt"] = round2(src_b2c_totals["iamt"] + iamt)
                src_b2c_totals["camt"] = round2(src_b2c_totals["camt"] + camt)
                src_b2c_totals["samt"] = round2(src_b2c_totals["samt"] + samt)
                src_b2c_totals["csamt"] = round2(src_b2c_totals["csamt"] + csamt)
                _accumulate_hsn(hsn_b2c_map, s, +1.0, "B2C/B2CS")

        # Build JSON sections (omit empty sections — never emit fabricated records!)
        b2b_json = [
            {"ctin": ctin, "inv": sorted(invs, key=lambda x: _natural_sort_key(x["inum"]))}
            for ctin, invs in sorted(b2b_groups.items())
        ]
        b2cl_json = [
            {"pos": pos_c, "inv": sorted(invs, key=lambda x: _natural_sort_key(x["inum"]))}
            for pos_c, invs in sorted(b2cl_groups.items())
        ]
        b2cs_json = []
        for row in sorted(b2cs_map.values(), key=lambda x: (x["sply_ty"], x["pos"], x["rt"])):
            if row["sply_ty"] == "INTRA":
                b2cs_json.append({
                    "sply_ty": "INTRA", "pos": row["pos"], "typ": row["typ"], "rt": row["rt"],
                    "txval": row["txval"], "camt": row["camt"], "samt": row["samt"], "csamt": row["csamt"],
                })
            else:
                b2cs_json.append({
                    "sply_ty": "INTER", "pos": row["pos"], "typ": row["typ"], "rt": row["rt"],
                    "txval": row["txval"], "iamt": row["iamt"], "csamt": row["csamt"],
                })
        cdnr_json = [
            {"ctin": ctin, "nt": sorted(nts, key=lambda x: _natural_sort_key(x["nt_num"]))}
            for ctin, nts in sorted(cdnr_groups.items())
        ]
        exp_json = [
            {"exp_typ": etyp, "inv": sorted(invs, key=lambda x: _natural_sort_key(x["inum"]))}
            for etyp, invs in sorted(exp_groups.items())
        ]

        # Table 12: Separate HSN B2B & B2C arrays (NEVER legacy hsn.data!)
        def _finalize_hsn(hmap: Dict[tuple, Dict[str, Any]]) -> List[Dict[str, Any]]:
            out = []
            for idx, entry in enumerate(
                sorted(hmap.values(), key=lambda x: (x["hsn_sc"], x.get("uqc", ""), x["rt"])),
                start=1,
            ):
                out.append({"num": idx, **entry})
            return out

        hsn_b2b_json = _finalize_hsn(hsn_b2b_map)
        hsn_b2c_json = _finalize_hsn(hsn_b2c_map)

        # Reconcile HSN summary totals vs corresponding invoice-level source totals
        def _check_hsn_recon(label: str, hlist: List[Dict[str, Any]], src: Dict[str, float]) -> Dict[str, Any]:
            ht = {k: round2(sum(r.get(k, 0.0) for r in hlist)) for k in ("txval", "iamt", "camt", "samt", "csamt")}
            diffs = {k: round2(src[k] - ht[k]) for k in ht if abs(src[k] - ht[k]) > 0.05}
            if diffs:
                _add_issue(
                    f"HSN_{label}", "", f"HSN {label} Reconciliation Mismatch",
                    f"HSN {label} totals do not match source invoices. Differences: {diffs}",
                    "Fill missing HSN/SAC codes or verify invoice tax breakup before portal upload.",
                    "ERROR",
                )
            return {"source": src, "hsn": ht, "diffs": diffs, "balanced": len(diffs) == 0}

        hsn_b2b_recon = _check_hsn_recon("B2B", hsn_b2b_json, src_b2b_totals)
        hsn_b2c_recon = _check_hsn_recon("B2C", hsn_b2c_json, src_b2c_totals)

        # Table 13: doc_issue with natural numeric sorting, multi-series support, real cancelled count & gap checks
        doc_det_by_type: Dict[int, List[Dict[str, Any]]] = defaultdict(list)
        for (doc_num, series_prefix), recs in sorted(series_tracker.items()):
            ordered = sorted(recs, key=lambda r: _natural_sort_key(r["inum"]))
            # Deduplicate counts ONLY by unique serial number for from/to; flag duplicates separately
            unique_by_num: Dict[str, Dict[str, Any]] = {}
            for r in ordered:
                key = r["inum"].upper()
                if key not in unique_by_num:
                    unique_by_num[key] = r
                elif r["cancelled"]:
                    unique_by_num[key]["cancelled"] = True

            uniq_ordered = sorted(unique_by_num.values(), key=lambda r: _natural_sort_key(r["inum"]))
            totnum = len(uniq_ordered)
            cancel_cnt = sum(1 for r in uniq_ordered if r["cancelled"])
            net_issue = totnum - cancel_cnt

            # Detect missing serial gaps within purely sequential numeric series
            seq_nums = sorted({r["seq_no"] for r in uniq_ordered if r["seq_no"] is not None})
            if len(seq_nums) >= 2:
                expected_span = (seq_nums[-1] - seq_nums[0]) + 1
                if expected_span > len(seq_nums):
                    missing_cnt = expected_span - len(seq_nums)
                    _add_issue(
                        f"DOC_SERIES_{series_prefix}", f"{uniq_ordered[0]['inum']}..{uniq_ordered[-1]['inum']}",
                        "Missing Document Numbers in Series",
                        f"Series '{series_prefix}' has {missing_cnt} missing serial number(s) between {uniq_ordered[0]['inum']} and {uniq_ordered[-1]['inum']}.",
                        "Confirm whether those serials were cancelled, unused, or missing from collected emails.",
                        "WARNING",
                    )

            doc_det_by_type[doc_num].append({
                "num": len(doc_det_by_type[doc_num]) + 1,
                "from": uniq_ordered[0]["inum"],
                "to": uniq_ordered[-1]["inum"],
                "totnum": totnum,
                "cancel": cancel_cnt,
                "net_issue": net_issue,
            })

        doc_issue = {}
        if doc_det_by_type:
            doc_issue = {
                "doc_det": [
                    {"doc_num": dnum, "docs": docs}
                    for dnum, docs in sorted(doc_det_by_type.items())
                ]
            }

        payload: Dict[str, Any] = {
            "gstin": client_gstin,
            "fp": fp,
            "gt": round2(prev_fy_turnover),
            "cur_gt": round2(cur_fy_turnover),
        }
        if schema_version:
            payload["version"] = schema_version
        if b2b_json:
            payload["b2b"] = b2b_json
        if b2cl_json:
            payload["b2cl"] = b2cl_json
        if b2cs_json:
            payload["b2cs"] = b2cs_json
        if cdnr_json:
            payload["cdnr"] = cdnr_json
        if exp_json:
            payload["exp"] = exp_json
        hsn_obj: Dict[str, Any] = {}
        if hsn_b2b_json:
            hsn_obj["hsn_b2b"] = hsn_b2b_json
        if hsn_b2c_json:
            hsn_obj["hsn_b2c"] = hsn_b2c_json
        if hsn_obj:
            payload["hsn"] = hsn_obj
        if doc_issue:
            payload["doc_issue"] = doc_issue

        out_dir = self._client_gst_dir(client, rp)
        json_path = out_dir / f"{cid}_{rp}_GSTR1_UPLOAD.json"
        json_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

        # Optionally write GSTR-1 issues to GST_REVIEW_REPORT.xlsx (without touching DB schema)
        review_report_path = ""
        if write_review_report and validation_issues:
            from .gst_validator import _write_review_workbook
            rep = self.paths.reports_dir / "GST_REVIEW_REPORT.xlsx"
            existing_db_issues = self.db.get_gst_validation_issues()
            review_report_path = str(_write_review_workbook(rep, existing_db_issues + validation_issues, "All Clients"))

        # Write Human-Review Excel Draft (preserves all existing sheets + adds B2CL, EXP, CDNR, DOC_ISSUE)
        xlsx_path = out_dir / f"{cid}_{rp}_GSTR1_DRAFT.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "SUMMARY"
        ws["A1"] = f"GSTR-1 DRAFT SUMMARY — {cname} ({client_gstin or 'GSTIN MISSING'}) — {rp}"
        ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
        ws["A2"] = "DRAFT ONLY — Validate in official GST Returns Offline Tool (gst.gov.in) and obtain CA approval before upload/filing."
        ws["A2"].font = Font(italic=True, color="B03A2E")
        ws.append([])
        ws.append(["Section", "Records", "Taxable Value", "IGST", "CGST", "SGST", "Cess"])
        _header_style(ws, 4, 7)

        def _sum_recs(recs: List[Dict[str, Any]]):
            return (
                len(recs),
                round2(sum(r.get("taxable_value") or 0 for r in recs)),
                round2(sum(r.get("igst") or 0 for r in recs)),
                round2(sum(r.get("cgst") or 0 for r in recs)),
                round2(sum(r.get("sgst") or 0 for r in recs)),
                round2(sum(r.get("cess") or 0 for r in recs)),
            )

        active_sales = [s for s in sales if not _is_cancelled_record(s)]
        ws.append(["B2B Invoices (Table 4)", *_sum_recs(b2b_recs)])
        ws.append(["B2CL Invoices > Rs.1L (Table 5)", *_sum_recs(b2cl_rows)])
        ws.append(["B2CS Supplies (Table 7)", *_sum_recs(b2cs_recs)])
        ws.append(["Credit/Debit Notes Reg. (Table 9B)", *_sum_recs(cdnr_rows)])
        ws.append(["Exports (Table 6A)", *_sum_recs(exp_rows)])
        if unsupported_rows:
            ws.append(["Flagged / Unsupported (Review Req.)", *_sum_recs(unsupported_rows)])
        ws.append(["TOTAL ACTIVE OUTWARD", *_sum_recs(active_sales)])
        _autosize(ws, 7)

        # B2B sheet
        b2b_ws = wb.create_sheet("B2B")
        b2b_headers = ["Customer GSTIN", "Customer Name", "Invoice No", "Invoice Date", "POS", "Reverse Charge", "Rate %", "Taxable Value", "IGST", "CGST", "SGST", "Cess", "Invoice Total"]
        b2b_ws.append(b2b_headers)
        _header_style(b2b_ws, 1, len(b2b_headers))
        for s in b2b_recs:
            b2b_ws.append([s["party_gstin"], s["party_name"], s["invoice_number"], s["invoice_date"], s["place_of_supply"], s["reverse_charge"], s["tax_rate"], s["taxable_value"], s["igst"], s["cgst"], s["sgst"], s["cess"], s["invoice_total"]])
        _autosize(b2b_ws, len(b2b_headers))

        # B2CL sheet
        b2cl_ws = wb.create_sheet("B2CL")
        b2cl_headers = ["POS", "Customer Name", "Invoice No", "Invoice Date", "Rate %", "Taxable Value", "IGST", "Cess", "Invoice Total"]
        b2cl_ws.append(b2cl_headers)
        _header_style(b2cl_ws, 1, len(b2cl_headers))
        for s in b2cl_rows:
            b2cl_ws.append([s["place_of_supply"], s["party_name"], s["invoice_number"], s["invoice_date"], s["tax_rate"], s["taxable_value"], s["igst"], s["cess"], s["invoice_total"]])
        _autosize(b2cl_ws, len(b2cl_headers))

        # B2CS sheet
        b2cs_ws = wb.create_sheet("B2CS")
        b2cs_headers = ["Supply Type", "POS", "Type", "Rate %", "Taxable Value", "IGST", "CGST", "SGST", "Cess"]
        b2cs_ws.append(b2cs_headers)
        _header_style(b2cs_ws, 1, len(b2cs_headers))
        for row in b2cs_map.values():
            b2cs_ws.append([row["sply_ty"], row["pos"], row["typ"], row["rt"], row["txval"], row["iamt"], row["camt"], row["samt"], row["csamt"]])
        _autosize(b2cs_ws, len(b2cs_headers))

        # CDNR sheet
        cdnr_ws = wb.create_sheet("CDNR")
        cdnr_headers = ["Recipient GSTIN", "Note Type", "Note No", "Note Date", "POS", "Rate %", "Taxable Value", "IGST", "CGST", "SGST", "Cess", "Note Value"]
        cdnr_ws.append(cdnr_headers)
        _header_style(cdnr_ws, 1, len(cdnr_headers))
        for s in cdnr_rows:
            ntty = "C" if (s.get("doc_subtype") or "").upper() == "CREDIT_NOTE" else "D"
            cdnr_ws.append([s["party_gstin"], ntty, s["invoice_number"], s["invoice_date"], s["place_of_supply"], s["tax_rate"], s["taxable_value"], s["igst"], s["cgst"], s["sgst"], s["cess"], s["invoice_total"]])
        _autosize(cdnr_ws, len(cdnr_headers))

        # EXP sheet
        exp_ws = wb.create_sheet("EXP")
        exp_headers = ["Export Type", "Invoice No", "Invoice Date", "Rate %", "Taxable Value", "IGST", "Cess", "Invoice Value"]
        exp_ws.append(exp_headers)
        _header_style(exp_ws, 1, len(exp_headers))
        for s in exp_rows:
            et = "WPAY" if (s.get("igst") or 0) > 0 else "WOPAY"
            exp_ws.append([et, s["invoice_number"], s["invoice_date"], s["tax_rate"], s["taxable_value"], s["igst"], s["cess"], s["invoice_total"]])
        _autosize(exp_ws, len(exp_headers))

        # HSN_SAC sheet (preserves existing tab name, now shows B2B/B2C split clearly!)
        hsn_ws = wb.create_sheet("HSN_SAC")
        hsn_headers = ["Bucket", "HSN/SAC", "UQC", "Qty", "Rate %", "Taxable Value", "IGST", "CGST", "SGST", "Cess"]
        hsn_ws.append(hsn_headers)
        _header_style(hsn_ws, 1, len(hsn_headers))
        for h in hsn_b2b_json:
            hsn_ws.append(["B2B", h["hsn_sc"], h.get("uqc", ""), h.get("qty", 0), h["rt"], h["txval"], h["iamt"], h["camt"], h["samt"], h["csamt"]])
        for h in hsn_b2c_json:
            hsn_ws.append(["B2C", h["hsn_sc"], h.get("uqc", ""), h.get("qty", 0), h["rt"], h["txval"], h["iamt"], h["camt"], h["samt"], h["csamt"]])
        for rec in missing_hsn_records:
            hsn_ws.append(["MISSING_HSN_REVIEW", "", "", "", rec.get("tax_rate"), rec.get("taxable_value"), rec.get("igst"), rec.get("cgst"), rec.get("sgst"), rec.get("cess")])
        _autosize(hsn_ws, len(hsn_headers))

        # DOC_ISSUE sheet
        doc_ws = wb.create_sheet("DOC_ISSUE")
        doc_headers = ["Doc Num", "From", "To", "Total Issued", "Cancelled", "Net Issued"]
        doc_ws.append(doc_headers)
        _header_style(doc_ws, 1, len(doc_headers))
        for blk in doc_issue.get("doc_det", []):
            for d in blk["docs"]:
                doc_ws.append([blk["doc_num"], d["from"], d["to"], d["totnum"], d["cancel"], d["net_issue"]])
        _autosize(doc_ws, len(doc_headers))

        wb.save(xlsx_path)

        status_note = (
            f"{len(sales)} record(s) processed ({len(validation_issues)} validation issue(s)). "
            "Must validate JSON in official GST Returns Offline Tool before upload."
        )
        self.db.upsert_gst_return_status({
            "client_id": cid,
            "financial_year": fy,
            "return_period": rp,
            "return_type": "GSTR1",
            "prep_status": "Draft Prepared" if not any(i["severity"] == "ERROR" for i in validation_issues) else "Draft (Review Errors)",
            "recon_status": "N/A",
            "approval_status": "Pending Approval",
            "portal_upload_status": "Not Uploaded",
            "filing_status": "Not Filed",
            "output_file": str(xlsx_path),
            "json_file": str(json_path),
            "notes": status_note,
        })

        return {
            "excel_path": str(xlsx_path),
            "json_path": str(json_path),
            "record_count": len(sales),
            "payload": payload,
            "validation_issues": validation_issues,
            "hsn_reconciliation": {"b2b": hsn_b2b_recon, "b2c": hsn_b2c_recon},
            "missing_hsn_count": len(missing_hsn_records),
            "review_report_path": review_report_path,
        }

    # -----------------------------------------------------------------
    # B. GSTR-3B DRAFT (Excel — uncertain ITC strictly excluded!)
    # -----------------------------------------------------------------
    def prepare_gstr3b(self, client: Dict[str, Any], return_period: str) -> Dict[str, Any]:
        cid = client["client_id"]
        cname = client["client_name"]
        client_gstin = (client.get("gstin") or "").strip().upper()
        rp = return_period.upper()
        fy = mmmyy_to_fy(rp)

        sales = self.db.get_extracted_records(cid, rp, record_type="SALES")
        itc_recs = [
            r for r in self.db.get_extracted_records(cid, rp)
            if r["record_type"] in ("PURCHASE", "FIXED_ASSET", "EXPENSE")
        ]

        # Table 3.1 Outward supplies (never silently drop taxable rows where tax_rate wasn't extracted!)
        out_taxable = [
            s for s in sales
            if s.get("doc_subtype") != "EXPORT"
            and ((s.get("tax_rate") or 0) > 0 or ((s.get("cgst") or 0) + (s.get("sgst") or 0) + (s.get("igst") or 0) + (s.get("cess") or 0)) > 0)
        ]
        out_zero = [s for s in sales if s.get("doc_subtype") == "EXPORT"]
        out_nil = [
            s for s in sales
            if s.get("doc_subtype") != "EXPORT"
            and (s.get("tax_rate") or 0) == 0
            and ((s.get("cgst") or 0) + (s.get("sgst") or 0) + (s.get("igst") or 0) + (s.get("cess") or 0)) == 0
        ]
        inward_rcm = [r for r in itc_recs if r.get("reverse_charge") == "Y"]

        def sums(rows):
            return (
                round2(sum(r.get("taxable_value") or 0 for r in rows)),
                round2(sum(r.get("igst") or 0 for r in rows)),
                round2(sum(r.get("cgst") or 0 for r in rows)),
                round2(sum(r.get("sgst") or 0 for r in rows)),
                round2(sum(r.get("cess") or 0 for r in rows)),
            )

        t31_a = sums(out_taxable)
        t31_b = sums(out_zero)
        t31_c = sums(out_nil)
        t31_d = sums(inward_rcm)

        # Table 4 ITC: ONLY clearly confirmed/eligible ITC — NEVER auto-claim uncertain or blocked ITC!
        # Credit Notes matched & eligible in GSTR-2B CDNR reduce ITC (-1); matched eligible Debit Notes add (+1).
        gstr2b_rows = self.db.get_gstr2b_records(cid, rp)
        gstr2b_map: Dict[Tuple[str, str], str] = {}
        for gr in gstr2b_rows:
            if gr.get("itc_availability") == "Yes" and gr.get("invoice_type") not in ("ISD_UNSUPPORTED", "CDN_UNCLEAR"):
                gstr2b_map[(gr["supplier_gstin"].upper(), gr["invoice_number"].upper())] = gr.get("invoice_type", "R")

        eligible_itc = []
        eligible_cdn_credits = []
        eligible_cdn_debits = []
        ineligible_itc = []
        uncertain_itc = []
        for r in itc_recs:
            st = (r.get("itc_status") or "").lower()
            sub = (r.get("doc_subtype") or "INVOICE").upper()
            if "ineligible" in st:
                ineligible_itc.append(r)
            elif gstr2b_rows:
                key = ((r.get("party_gstin") or "").upper(), (r.get("invoice_number") or "").upper())
                ptype = gstr2b_map.get(key)
                if ptype is None:
                    uncertain_itc.append(r)
                elif sub == "CREDIT_NOTE" and ptype == "CDN_C":
                    eligible_cdn_credits.append(r)
                elif sub == "DEBIT_NOTE" and ptype == "CDN_D":
                    eligible_cdn_debits.append(r)
                elif sub not in ("CREDIT_NOTE", "DEBIT_NOTE") and not ptype.startswith("CDN_"):
                    eligible_itc.append(r)
                else:
                    uncertain_itc.append(r)
            else:
                uncertain_itc.append(r)

        def _net_itc(base_rows, dn_rows, cn_rows):
            b, d, c = sums(base_rows), sums(dn_rows), sums(cn_rows)
            return tuple(round2(b[i] + d[i] - c[i]) for i in range(5))

        t4_elig = _net_itc(eligible_itc, eligible_cdn_debits, eligible_cdn_credits)
        t4_inelig = sums(ineligible_itc)
        t4_uncert = sums(uncertain_itc)

        # Draft liability (Output tax + RCM - Eligible ITC ONLY; uncertain ITC NOT deducted!)
        liab_igst = round2(t31_a[1] + t31_b[1] + t31_d[1])
        liab_cgst = round2(t31_a[2] + t31_d[2])
        liab_sgst = round2(t31_a[3] + t31_d[3])
        liab_cess = round2(t31_a[4] + t31_d[4])

        net_igst = round2(liab_igst - t4_elig[1])
        net_cgst = round2(liab_cgst - t4_elig[2])
        net_sgst = round2(liab_sgst - t4_elig[3])
        net_cess = round2(liab_cess - t4_elig[4])

        out_dir = self._client_gst_dir(client, rp)
        xlsx_path = out_dir / f"{cid}_{rp}_GSTR3B_DRAFT.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "GSTR3B_DRAFT"
        ws["A1"] = f"GSTR-3B DRAFT SUMMARY — {cname} ({client_gstin or 'GSTIN MISSING'}) — {rp}"
        ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
        ws["A2"] = "DRAFT FOR CA REVIEW ONLY — Uncertain ITC is EXCLUDED until GSTR-2B match & CA confirmation. No payment/filing done."
        ws["A2"].font = Font(italic=True, color="B03A2E")

        ws.append([])
        ws.append(["Table 3.1 — Outward Supplies & Inward RCM", "Taxable Value", "IGST", "CGST", "SGST", "Cess"])
        _header_style(ws, 4, 6)
        ws.append(["(a) Outward taxable supplies (other than zero/nil/exempt)", *t31_a])
        ws.append(["(b) Outward taxable supplies (zero rated / exports)", *t31_b])
        ws.append(["(c) Other outward supplies (nil rated / exempted)", *t31_c])
        ws.append(["(d) Inward supplies liable to reverse charge", *t31_d])

        ws.append([])
        ws.append(["Table 4 — Eligible & Blocked ITC (Conservative Draft)", "Taxable Value", "IGST", "CGST", "SGST", "Cess"])
        _header_style(ws, 10, 6)
        ws.append(["Eligible ITC (Matched in GSTR-2B & not blocked)", *t4_elig])
        ws.append(["Ineligible / Sec 17(5) Flagged ITC (DO NOT CLAIM without CA review)", *t4_inelig])
        ws.append(["Pending / Unmatched ITC (Held — NOT auto-claimed)", *t4_uncert])

        ws.append([])
        ws.append(["Table 6.1 — Estimated Liability Summary (CA Review Required)", "Gross Liability", "Eligible ITC Only", "Indicative Net Payable*"])
        _header_style(ws, 15, 4)
        ws.append(["IGST", liab_igst, t4_elig[1], net_igst])
        ws.append(["CGST", liab_cgst, t4_elig[2], net_cgst])
        ws.append(["SGST/UTGST", liab_sgst, t4_elig[3], net_sgst])
        ws.append(["Cess", liab_cess, t4_elig[4], net_cess])
        ws.append([])
        ws.append(["* Note: Cross-utilization rules (Sec 49/49A/49B) and cash/credit ledger balances must be verified on gst.gov.in by the CA."])

        _autosize(ws, 6)
        ws.column_dimensions["A"].width = 54
        wb.save(xlsx_path)

        self.db.upsert_gst_return_status({
            "client_id": cid,
            "financial_year": fy,
            "return_period": rp,
            "return_type": "GSTR3B",
            "prep_status": "Draft Prepared",
            "recon_status": "2B Applied" if gstr2b_rows else "Pending 2B",
            "approval_status": "Pending Approval",
            "portal_upload_status": "Not Uploaded",
            "filing_status": "Not Filed",
            "output_file": str(xlsx_path),
            "notes": f"Draft created. Held uncertain ITC count: {len(uncertain_itc)}.",
        })

        return {
            "excel_path": str(xlsx_path),
            "output_liability": {"igst": liab_igst, "cgst": liab_cgst, "sgst": liab_sgst, "cess": liab_cess},
            "eligible_itc": {"igst": t4_elig[1], "cgst": t4_elig[2], "sgst": t4_elig[3], "cess": t4_elig[4]},
            "uncertain_itc_count": len(uncertain_itc),
        }

    # -----------------------------------------------------------------
    # C. GSTR-9 ANNUAL DRAFT (Excel — FY summary + applicability flag)
    # -----------------------------------------------------------------
    def prepare_gstr9(self, client: Dict[str, Any], financial_year: str) -> Dict[str, Any]:
        cid = client["client_id"]
        cname = client["client_name"]
        client_gstin = (client.get("gstin") or "").strip().upper()
        months = fy_months_mmmyy(financial_year)

        out_dir = self._client_gst_dir(client, financial_year)
        xlsx_path = out_dir / f"{cid}_{financial_year}_GSTR9_DRAFT.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "GSTR9_FY_SUMMARY"
        ws["A1"] = f"GSTR-9 ANNUAL DRAFT — {cname} ({client_gstin or 'GSTIN MISSING'}) — {financial_year}"
        ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
        ws["A2"] = "Verify GSTR-9 / 9C turnover exemption threshold against latest CBIC notification & filed returns before preparing final return."
        ws["A2"].font = Font(italic=True, color="B03A2E")

        ws.append([])
        headers = ["Month", "Sales Taxable", "Sales Tax", "Purchase Taxable", "Purchase Tax", "Expenses Total", "Fixed Assets Total", "GSTR-1 Status", "GSTR-3B Status"]
        ws.append(headers)
        _header_style(ws, 4, len(headers))

        annual_sales_tx = 0.0
        annual_sales_tax = 0.0
        annual_pur_tx = 0.0
        annual_pur_tax = 0.0

        statuses = {
            (s["return_period"], s["return_type"]): s
            for s in self.db.get_gst_return_statuses(cid, financial_year)
        }

        for m in months:
            recs = self.db.get_extracted_records(cid, m)
            s_rows = [r for r in recs if r["record_type"] == "SALES"]
            p_rows = [r for r in recs if r["record_type"] == "PURCHASE"]
            e_rows = [r for r in recs if r["record_type"] == "EXPENSE"]
            f_rows = [r for r in recs if r["record_type"] == "FIXED_ASSET"]

            s_tx = round2(sum(r.get("taxable_value") or 0 for r in s_rows))
            s_tax = round2(sum((r.get("cgst") or 0) + (r.get("sgst") or 0) + (r.get("igst") or 0) for r in s_rows))
            p_tx = round2(sum(r.get("taxable_value") or 0 for r in p_rows))
            p_tax = round2(sum((r.get("cgst") or 0) + (r.get("sgst") or 0) + (r.get("igst") or 0) for r in p_rows))
            e_tot = round2(sum(r.get("invoice_total") or 0 for r in e_rows))
            f_tot = round2(sum(r.get("invoice_total") or 0 for r in f_rows))

            annual_sales_tx = round2(annual_sales_tx + s_tx)
            annual_sales_tax = round2(annual_sales_tax + s_tax)
            annual_pur_tx = round2(annual_pur_tx + p_tx)
            annual_pur_tax = round2(annual_pur_tax + p_tax)

            g1_st = statuses.get((m, "GSTR1"), {}).get("filing_status", "Not Filed")
            g3_st = statuses.get((m, "GSTR3B"), {}).get("filing_status", "Not Filed")
            ws.append([m, s_tx, s_tax, p_tx, p_tax, e_tot, f_tot, g1_st, g3_st])

        ws.append(["ANNUAL TOTAL", annual_sales_tx, annual_sales_tax, annual_pur_tx, annual_pur_tax, "", "", "", ""])
        ws.append([])
        # Applicability note (never blindly assumes applicability!)
        if annual_sales_tx > 20000000:  # Rs 2 Cr reference note
            app_note = "Turnover in extracted data exceeds Rs. 2 Cr — GSTR-9 likely MANDATORY (verify against filed returns & latest CBIC rules)."
        elif annual_sales_tx > 0:
            app_note = "Extracted turnover is <= Rs. 2 Cr — GSTR-9 may be exempt/optional under typical CBIC threshold; CA must confirm against full books & latest notifications."
        else:
            app_note = "No annual sales extracted yet — confirm applicability manually."
        ws.append(["Applicability Check:", app_note])
        _autosize(ws, len(headers))
        wb.save(xlsx_path)

        self.db.upsert_gst_return_status({
            "client_id": cid,
            "financial_year": financial_year,
            "return_period": "ANNUAL",
            "return_type": "GSTR9",
            "prep_status": "Draft Prepared",
            "recon_status": "Pending Annual Check",
            "approval_status": "Pending Approval",
            "portal_upload_status": "Not Uploaded",
            "filing_status": "Not Filed",
            "output_file": str(xlsx_path),
            "notes": app_note,
        })

        return {"excel_path": str(xlsx_path), "annual_sales_taxable": annual_sales_tx, "applicability_note": app_note}
