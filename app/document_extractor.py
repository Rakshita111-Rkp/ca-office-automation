"""Phase 2 structured accounting data extractor for Sales, Purchase, Expense, Fixed Asset, and Bank Statements.

Rules:
- Strictly local processing (never uploads client files anywhere).
- Strictly isolated per client_id (never mixes clients).
- NEVER guesses or invents missing amounts, dates, or invoice numbers — leaves them None/blank so Validator flags them.
- Supports both text documents (PDF/DOCX/XLSX/CSV) and tabular multi-row Excel/CSV statements.
"""

from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import AppPaths
from .database import Database
from .folder_manager import FolderManager, sanitize_folder_name
from .gst_utils import (
    STATE_CODES,
    format_pos,
    mmmyy_to_fy,
    parse_amount,
    resolve_pos_code,
    round2,
    to_ddmmyyyy,
)
from .text_extractor import extract_document_content

_GSTIN_INLINE_RE = re.compile(r"\b(\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z])\b")
_HSN_RE = re.compile(r"\b(?:HSN|SAC)(?:\s*/\s*SAC)?(?:\s*CODE)?\s*[:\-#]?\s*(\d{4,8})\b", re.IGNORECASE)
_POS_RE = re.compile(
    r"(?:place\s*of\s*supply|pos)\s*[:\-]?\s*([A-Za-z0-9 \-&,]{2,40})",
    re.IGNORECASE,
)
_RATE_RE = re.compile(r"(?:gst\s*rate|tax\s*rate|rate)\s*[:\-]?\s*(\d{1,2}(?:\.\d{1,2})?)\s*%", re.IGNORECASE)

_AMT_TOKEN = r"(?:Rs\.?|INR|₹)?\s*([\d,]+(?:\.\d{1,2})?)"

# Section 17(5) blocked / review-worthy ITC keywords (NEVER auto-claimed; flagged for CA judgement!)
_BLOCKED_ITC_KEYWORDS = [
    ("motor vehicle", "Possible Sec 17(5) blocked credit: motor vehicle / car expense"),
    ("car ", "Possible Sec 17(5) blocked credit: passenger vehicle"),
    ("food", "Possible Sec 17(5) blocked credit: food & beverages"),
    ("restaurant", "Possible Sec 17(5) blocked credit: restaurant / catering"),
    ("catering", "Possible Sec 17(5) blocked credit: catering"),
    ("hotel", "Verify ITC eligibility: hotel / accommodation (place of supply check)"),
    ("club membership", "Possible Sec 17(5) blocked credit: club membership"),
    ("health insurance", "Possible Sec 17(5) blocked credit: health/life insurance"),
    ("personal", "Possible personal expense — ITC ineligible under Sec 17(5)"),
    ("gift", "Possible Sec 17(5) blocked credit: gifts/free samples"),
]

_FIXED_ASSET_HINTS = [
    "laptop", "desktop", "computer", "macbook", "workstation", "server",
    "printer", "scanner", "projector", "machinery", "machine", "equipment",
    "air conditioner", "ac ", "inverter", "ups", "cctv", "furniture",
    "chair", "table", "generator", "vehicle", "forklift", "cnc",
]

_EXPENSE_CAT_MAP = [
    (("electricity", "bescom", "msedcl", "tata power", "adani electricity", "kwh", "discom"), "Electricity & Power"),
    (("internet", "broadband", "airtel", "jiofiber", "telecom", "telephone", "mobile"), "Telecom & Internet"),
    (("rent", "lease"), "Rent"),
    (("fuel", "petrol", "diesel"), "Fuel & Conveyance"),
    (("travel", "flight", "hotel", "train", "uber", "ola"), "Travel & Stay"),
    (("courier", "freight", "shipping"), "Courier & Logistics"),
    (("insurance",), "Insurance"),
    (("repair", "maintenance", "housekeeping", "security"), "Repairs & Maintenance"),
    (("audit fee", "legal fee", "professional fee", "consult"), "Professional & Legal Fees"),
    (("water",), "Water Charges"),
    (("software", "subscription", "cloud", "hosting"), "Software & Subscriptions"),
]


def _extract_labeled_amount(text: str, labels: List[str]) -> Optional[float]:
    for lbl in labels:
        pat = re.compile(rf"(?:{lbl})\s*[:\-|]?\s*{_AMT_TOKEN}", re.IGNORECASE)
        m = pat.search(text or "")
        if m:
            val = parse_amount(m.group(1))
            if val is not None:
                return val
    return None


def _extract_party_name(text: str, record_type: str, client_name: str) -> str:
    """Extract counterparty (customer for Sales, supplier/vendor for Purchase/Expense/Asset)."""
    c_low = (client_name or "").strip().lower()
    if record_type == "SALES":
        patterns = [
            r"(?:bill\s*to|billed\s*to|buyer|customer|recipient|sold\s*to)\s*[:\-|]?\s*([^\n|]{3,80})",
        ]
    else:
        patterns = [
            r"(?:seller|supplier|vendor|from|billed\s*by|issued\s*by|merchant)\s*[:\-|]?\s*([^\n|]{3,80})",
        ]
    for p in patterns:
        m = re.search(p, text or "", re.IGNORECASE)
        if m:
            name = m.group(1).strip(" :-|.,")
            # Ignore if accidentally matched GSTIN/label/same client
            if name and not _GSTIN_INLINE_RE.fullmatch(name.upper()) and name.lower() != c_low:
                return name
    # Fallback: check top line of vendor/utility bills for non-client name
    if record_type != "SALES":
        for line in (text or "").splitlines()[:5]:
            ln = line.strip(" |-")
            if len(ln) >= 4 and ln.upper() not in ("TAX INVOICE", "INVOICE", "BILL", "RECEIPT"):
                if c_low and c_low in ln.lower():
                    continue
                if "gstin" in ln.lower() or "date" in ln.lower() or "invoice no" in ln.lower():
                    continue
                return ln[:80]
    return ""


def _extract_party_gstin(text: str, client_gstin: str, record_type: str) -> str:
    """Find counterparty GSTIN (excluding client's own GSTIN whenever possible)."""
    cg = (client_gstin or "").strip().upper()
    all_gstins = list(dict.fromkeys(m.upper() for m in _GSTIN_INLINE_RE.findall((text or "").upper())))
    others = [g for g in all_gstins if g != cg]

    if record_type == "SALES":
        # Prefer GSTIN appearing after Bill To / Buyer
        m_buyer = re.search(
            r"(?:bill\s*to|billed\s*to|buyer|customer|recipient).{0,220}?(\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z])",
            (text or "").upper(),
            re.DOTALL,
        )
        if m_buyer and m_buyer.group(1) != cg:
            return m_buyer.group(1)
        return others[0] if others else ""

    # Purchase / Expense / Fixed Asset -> supplier GSTIN
    m_sup = re.search(
        r"(?:supplier|seller|vendor|from|billed\s*by).{0,220}?(\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z])",
        (text or "").upper(),
        re.DOTALL,
    )
    if m_sup and m_sup.group(1) != cg:
        return m_sup.group(1)
    return others[0] if others else ""


def _detect_doc_subtype(text: str, filename: str) -> str:
    combined = f"{filename} {text}".lower()
    if "credit note" in combined or "cdn" in combined:
        return "CREDIT_NOTE"
    if "debit note" in combined:
        return "DEBIT_NOTE"
    if "export invoice" in combined or "export supply" in combined or "lut " in combined or "zero rated" in combined:
        return "EXPORT"
    return "INVOICE"


def _detect_expense_category(text: str, filename: str) -> str:
    combined = f"{filename} {text}".lower()
    for keys, label in _EXPENSE_CAT_MAP:
        if any(k in combined for k in keys):
            return label
    return "General Expense"


def _detect_asset_description(text: str, filename: str) -> str:
    m = re.search(r"(?:item\s*description|description|particulars|asset)\s*[:\-|]\s*([^\n|]{3,90})", text or "", re.IGNORECASE)
    if m:
        return m.group(1).strip(" :-|")
    combined = f"{filename} {text}".lower()
    for h in _FIXED_ASSET_HINTS:
        if h in combined:
            return h.strip().title()
    return ""


def _detect_itc_status(text: str, filename: str, record_type: str, cgst: Optional[float], sgst: Optional[float], igst: Optional[float]) -> Tuple[str, str]:
    if record_type == "SALES":
        return "N/A", ""
    total_tax = (cgst or 0) + (sgst or 0) + (igst or 0)
    if total_tax == 0 and cgst is None and sgst is None and igst is None:
        return "Uncertain - Review Required", "No GST tax amounts extracted; confirm whether bill has GST/ITC."
    combined = f"{filename} {text}".lower()
    for kw, note in _BLOCKED_ITC_KEYWORDS:
        if kw in combined:
            return "Ineligible / Review Sec 17(5)", note
    if record_type in ("PURCHASE", "FIXED_ASSET", "EXPENSE"):
        return "Pending GSTR-2B Check", ""
    return "Uncertain - Review Required", ""


def _extract_invoice_fields(
    doc: Dict[str, Any],
    client: Dict[str, Any],
    text: str,
    record_type: str,
) -> Dict[str, Any]:
    filename = doc.get("original_filename", "")
    client_gstin = (client.get("gstin") or "").strip().upper()
    client_name = client.get("client_name", "")
    client_state = client_gstin[:2] if len(client_gstin) >= 2 and client_gstin[:2] in STATE_CODES else ""

    party_name = _extract_party_name(text, record_type, client_name)
    party_gstin = _extract_party_gstin(text, client_gstin, record_type)

    # Amounts (strictly extracted — NEVER fabricated!)
    taxable = _extract_labeled_amount(
        text, [r"taxable\s*value", r"taxable\s*amt\.?", r"taxable\s*amount", r"\btaxable\b", r"sub\s*total", r"basic\s*value", r"base\s*amount"]
    )
    cgst = _extract_labeled_amount(text, [r"cgst(?:\s*@\s*\d+(?:\.\d+)?%?)?", r"central\s*tax"])
    sgst = _extract_labeled_amount(text, [r"sgst(?:\s*@\s*\d+(?:\.\d+)?%?)?", r"utgst", r"state\s*tax"])
    igst = _extract_labeled_amount(text, [r"igst(?:\s*@\s*\d+(?:\.\d+)?%?)?", r"integrated\s*tax"])
    cess = _extract_labeled_amount(text, [r"gst\s*cess", r"cess"])
    total = _extract_labeled_amount(
        text,
        [r"grand\s*total", r"invoice\s*total", r"total\s*amount", r"amount\s*payable", r"net\s*payable", r"bill\s*amount", r"\btotal\b"],
    )

    # Place of Supply
    pos_raw = ""
    m_pos = _POS_RE.search(text or "")
    if m_pos:
        pos_raw = m_pos.group(1).strip(" :-|,.")
    pos_code = resolve_pos_code(pos_raw, fallback_gstin=party_gstin if record_type == "SALES" else client_gstin)
    pos_display = format_pos(pos_code) if pos_code else pos_raw

    # Nature of Supply
    doc_subtype = _detect_doc_subtype(text, filename)
    if doc_subtype == "EXPORT":
        nature = "EXPORT"
    elif pos_code and client_state:
        nature = "INTRA" if pos_code == client_state else "INTER"
    elif (igst or 0) > 0 and not (cgst or 0) and not (sgst or 0):
        nature = "INTER"
    elif ((cgst or 0) > 0 or (sgst or 0) > 0) and not (igst or 0):
        nature = "INTRA"
    else:
        nature = "UNCERTAIN"

    # HSN / SAC
    m_hsn = _HSN_RE.search(text or "")
    hsn_sac = m_hsn.group(1) if m_hsn else ""

    # Tax rate (if explicitly shown OR inferable cleanly from taxable + tax!)
    tax_rate: Optional[float] = None
    m_rt = _RATE_RE.search(text or "")
    if m_rt:
        tax_rate = round2(float(m_rt.group(1)))
    elif taxable and taxable > 0:
        tax_sum = (cgst or 0) + (sgst or 0) + (igst or 0)
        if tax_sum > 0:
            tax_rate = round2((tax_sum / taxable) * 100.0)

    # Reverse charge detection
    rchrg = "Y" if re.search(r"reverse\s*charge\s*[:\-]?\s*(yes|y|applicable)", text or "", re.IGNORECASE) else "N"

    # Invoice date (from document's extracted date!)
    inv_date = to_ddmmyyyy(doc.get("document_date", ""))
    inv_no = (doc.get("invoice_number") or "").strip().upper()

    itc_status, itc_note = _detect_itc_status(text, filename, record_type, cgst, sgst, igst)

    # Confidence indicator (for CA review priority)
    filled_score = sum(
        bool(x) for x in (inv_no, inv_date, party_name, taxable is not None, total is not None)
    )
    confidence = "HIGH" if filled_score >= 4 else ("MEDIUM" if filled_score >= 2 else "LOW")

    return {
        "client_id": client["client_id"],
        "document_id": doc["id"],
        "return_period": doc.get("detected_month", "UNKNOWN_MONTH"),
        "financial_year": mmmyy_to_fy(doc.get("detected_month", "")),
        "record_type": record_type,
        "doc_subtype": doc_subtype,
        "document_name": filename,
        "party_name": party_name,
        "party_gstin": party_gstin,
        "invoice_number": inv_no,
        "invoice_date": inv_date,
        "place_of_supply": pos_display,
        "nature_of_supply": nature,
        "expense_category": _detect_expense_category(text, filename) if record_type == "EXPENSE" else "",
        "asset_description": _detect_asset_description(text, filename) if record_type == "FIXED_ASSET" else "",
        "hsn_sac": hsn_sac,
        "tax_rate": tax_rate,
        "taxable_value": taxable,
        "cgst": cgst,
        "sgst": sgst,
        "igst": igst,
        "cess": cess,
        "invoice_total": total,
        "reverse_charge": rchrg,
        "itc_status": itc_status,
        "extraction_confidence": confidence,
        "notes": itc_note,
    }


def _extract_bank_transactions_from_file(file_path: Path) -> List[Dict[str, Any]]:
    """Extract Date | Description | Debit | Credit | Balance rows from bank statement XLSX/CSV."""
    ext = file_path.suffix.lower()
    raw_rows: List[List[Any]] = []
    if ext in (".xlsx", ".xlsm"):
        try:
            wb = openpyxl.load_workbook(str(file_path), data_only=True, read_only=True)
            ws = wb.active
            for r in ws.iter_rows(values_only=True):
                raw_rows.append(list(r))
            wb.close()
        except Exception:
            return []
    elif ext == ".csv":
        try:
            txt = file_path.read_text(encoding="utf-8-sig", errors="replace")
            raw_rows = list(csv.reader(txt.splitlines()))
        except Exception:
            return []
    else:
        return []

    # Find header row containing Date + (Debit/Withdrawal or Credit/Deposit or Balance)
    header_idx = -1
    col_map: Dict[str, int] = {}
    for idx, row in enumerate(raw_rows[:40]):
        low = [str(c or "").strip().lower() for c in row]
        if any("date" in c for c in low) and any(
            k in c for c in low for k in ("debit", "withdrawal", "credit", "deposit", "balance", "dr", "cr")
        ):
            header_idx = idx
            for cidx, cell_lbl in enumerate(low):
                if "date" in cell_lbl and "txn_date" not in col_map:
                    col_map["txn_date"] = cidx
                elif any(k in cell_lbl for k in ("description", "narration", "particular", "remarks")) and "description" not in col_map:
                    col_map["description"] = cidx
                elif any(k in cell_lbl for k in ("debit", "withdrawal", "dr")) and "debit" not in col_map:
                    col_map["debit"] = cidx
                elif any(k in cell_lbl for k in ("credit", "deposit", "cr")) and "credit" not in col_map:
                    col_map["credit"] = cidx
                elif "balance" in cell_lbl and "balance" not in col_map:
                    col_map["balance"] = cidx
            break

    if header_idx == -1 or "txn_date" not in col_map:
        return []

    txns: List[Dict[str, Any]] = []
    for row in raw_rows[header_idx + 1:]:
        if not any(c is not None and str(c).strip() for c in row):
            continue
        def _get(k: str) -> Any:
            ci = col_map.get(k)
            if ci is None or ci >= len(row):
                return None
            return row[ci]

        dt_val = _get("txn_date")
        dt_str = str(dt_val).strip()[:10] if dt_val is not None else ""
        if not dt_str or not re.match(r"^\d{1,4}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}$", dt_str):
            continue
        txns.append(
            {
                "txn_date": to_ddmmyyyy(dt_str),
                "description": str(_get("description") or "").strip(),
                "debit": parse_amount(_get("debit")),
                "credit": parse_amount(_get("credit")),
                "balance": parse_amount(_get("balance")),
            }
        )
    return txns


def _style_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, headers: List[str], num_cols: List[int]) -> None:
    header_fill = PatternFill("solid", fgColor="1B4F72")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=ci)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[1].height = 26

    for ri in range(2, ws.max_row + 1):
        for ci in range(1, len(headers) + 1):
            c = ws.cell(row=ri, column=ci)
            c.font = body_font
            c.border = border
            if ci in num_cols and isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(vertical="center", wrap_text=True)

    for ci in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = max(14, min(36, len(headers[ci - 1]) + 8))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"


class AccountingDataExtractor:
    """Extracts structured accounting records strictly per client & return period and writes Excel reports."""

    def __init__(self, paths: AppPaths, db: Database, folder_mgr: FolderManager) -> None:
        self.paths = paths
        self.db = db
        self.folder_mgr = folder_mgr

    def get_client_processed_dir(self, client_id: str, client_name: str, return_period: str) -> Path:
        safe_id = sanitize_folder_name(client_id, max_length=20).upper()
        safe_name = sanitize_folder_name(client_name, max_length=40)
        d = self.paths.processed_data_dir / f"{safe_id}_{safe_name}" / return_period.upper()
        d.mkdir(parents=True, exist_ok=True)
        return d

    def extract_for_client_period(self, client: Dict[str, Any], return_period: str) -> Dict[str, Any]:
        """Extract accounting data from all classified docs of ONE client + ONE month."""
        client_id = client["client_id"]
        docs = self.db.get_documents_for_client(client_id, return_period)

        cat_to_type = {
            "01_SALES": "SALES",
            "02_PURCHASE": "PURCHASE",
            "03_EXPENSES": "EXPENSE",
            "04_FIXED_ASSETS": "FIXED_ASSET",
        }
        counts = {"SALES": 0, "PURCHASE": 0, "EXPENSE": 0, "FIXED_ASSET": 0, "BANK_TXNS": 0, "SKIPPED": 0}

        for doc in docs:
            cat = doc.get("detected_category", "")
            saved_path = Path(doc.get("saved_path", ""))
            if not saved_path.exists():
                counts["SKIPPED"] += 1
                continue

            if cat in cat_to_type:
                extraction = extract_document_content(saved_path)
                rec = _extract_invoice_fields(doc, client, extraction.text, cat_to_type[cat])
                self.db.upsert_extracted_record(rec)
                counts[cat_to_type[cat]] += 1
            elif cat == "05_BANK_STATEMENTS":
                txns = _extract_bank_transactions_from_file(saved_path)
                if txns:
                    n = self.db.replace_bank_transactions_for_doc(
                        client_id, doc["id"], return_period.upper(), txns, doc.get("original_filename", "")
                    )
                    counts["BANK_TXNS"] += n
            else:
                counts["SKIPPED"] += 1

        exported = self.export_client_period_excels(client, return_period)
        return {"counts": counts, "files": exported}

    def export_client_period_excels(self, client: Dict[str, Any], return_period: str) -> Dict[str, str]:
        """Write clean Excel outputs like CLIENT001_DEC26_SALES.xlsx, _PURCHASE.xlsx, etc."""
        cid = client["client_id"]
        cname = client["client_name"]
        rp = return_period.upper()
        out_dir = self.get_client_processed_dir(cid, cname, rp)
        prefix = f"{cid}_{rp}"
        files: Dict[str, str] = {}

        # Sales
        sales_rows = self.db.get_extracted_records(cid, rp, record_type="SALES")
        if sales_rows:
            p = out_dir / f"{prefix}_SALES.xlsx"
            headers = [
                "Supplier/Client Name", "Customer Name", "Customer GSTIN", "Invoice Number",
                "Invoice Date", "Place of Supply", "Nature of Supply", "Type", "HSN/SAC",
                "Tax Rate %", "Taxable Value", "CGST", "SGST", "IGST", "Cess", "Invoice Total",
                "Document Name", "Confidence",
            ]
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "SALES"
            ws.append(headers)
            for r in sales_rows:
                ws.append([
                    cname, r["party_name"], r["party_gstin"], r["invoice_number"],
                    r["invoice_date"], r["place_of_supply"], r["nature_of_supply"], r["doc_subtype"],
                    r["hsn_sac"], r["tax_rate"], r["taxable_value"], r["cgst"], r["sgst"],
                    r["igst"], r["cess"], r["invoice_total"], r["document_name"], r["extraction_confidence"],
                ])
            _style_sheet(ws, headers, [10, 11, 12, 13, 14, 15, 16])
            wb.save(p)
            files["SALES"] = str(p)

        # Purchase
        pur_rows = self.db.get_extracted_records(cid, rp, record_type="PURCHASE")
        if pur_rows:
            p = out_dir / f"{prefix}_PURCHASE.xlsx"
            headers = [
                "Supplier Name", "Supplier GSTIN", "Invoice Number", "Invoice Date",
                "Place of Supply", "Nature of Supply", "HSN/SAC", "Tax Rate %",
                "Taxable Value", "CGST", "SGST", "IGST", "Cess", "Invoice Total",
                "ITC Status", "Notes", "Document Name", "Confidence",
            ]
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "PURCHASE"
            ws.append(headers)
            for r in pur_rows:
                ws.append([
                    r["party_name"], r["party_gstin"], r["invoice_number"], r["invoice_date"],
                    r["place_of_supply"], r["nature_of_supply"], r["hsn_sac"], r["tax_rate"],
                    r["taxable_value"], r["cgst"], r["sgst"], r["igst"], r["cess"], r["invoice_total"],
                    r["itc_status"], r["notes"], r["document_name"], r["extraction_confidence"],
                ])
            _style_sheet(ws, headers, [8, 9, 10, 11, 12, 13, 14])
            wb.save(p)
            files["PURCHASE"] = str(p)

        # Expenses
        exp_rows = self.db.get_extracted_records(cid, rp, record_type="EXPENSE")
        if exp_rows:
            p = out_dir / f"{prefix}_EXPENSES.xlsx"
            headers = [
                "Vendor Name", "Vendor GSTIN", "Invoice Number", "Invoice Date",
                "Expense Category", "Taxable Value", "CGST", "SGST", "IGST",
                "Total Amount", "ITC Status", "Document Name",
            ]
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "EXPENSES"
            ws.append(headers)
            for r in exp_rows:
                ws.append([
                    r["party_name"], r["party_gstin"], r["invoice_number"], r["invoice_date"],
                    r["expense_category"], r["taxable_value"], r["cgst"], r["sgst"], r["igst"],
                    r["invoice_total"], r["itc_status"], r["document_name"],
                ])
            _style_sheet(ws, headers, [6, 7, 8, 9, 10])
            wb.save(p)
            files["EXPENSE"] = str(p)

        # Fixed Assets
        fa_rows = self.db.get_extracted_records(cid, rp, record_type="FIXED_ASSET")
        if fa_rows:
            p = out_dir / f"{prefix}_FIXED_ASSETS.xlsx"
            headers = [
                "Asset Description", "Vendor Name", "Vendor GSTIN", "Invoice Number",
                "Invoice Date", "Taxable Value", "CGST", "SGST", "IGST", "Total Amount",
                "ITC Status", "Document Name",
            ]
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "FIXED_ASSETS"
            ws.append(headers)
            for r in fa_rows:
                ws.append([
                    r["asset_description"], r["party_name"], r["party_gstin"], r["invoice_number"],
                    r["invoice_date"], r["taxable_value"], r["cgst"], r["sgst"], r["igst"],
                    r["invoice_total"], r["itc_status"], r["document_name"],
                ])
            _style_sheet(ws, headers, [6, 7, 8, 9, 10])
            wb.save(p)
            files["FIXED_ASSET"] = str(p)

        # Bank Statements
        bank_rows = self.db.get_bank_transactions(cid, rp)
        if bank_rows:
            p = out_dir / f"{prefix}_BANK_STATEMENTS.xlsx"
            headers = ["Transaction Date", "Description", "Debit", "Credit", "Balance", "Source File"]
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "BANK_STATEMENTS"
            ws.append(headers)
            for b in bank_rows:
                ws.append([b["txn_date"], b["description"], b["debit"], b["credit"], b["balance"], b["source_filename"]])
            _style_sheet(ws, headers, [3, 4, 5])
            wb.save(p)
            files["BANK_STATEMENTS"] = str(p)

        return files
