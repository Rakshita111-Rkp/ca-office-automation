"""Rule-based local document classifier for CA offices.

Key guarantees:
- Identifies client conservatively (never guesses when ambiguous).
- Determines accounting month FROM THE DOCUMENT (content/dates), NOT upload/email date.
- Distinguishes Sales vs Purchase invoices using Seller/Buyer GSTIN & name cues when available.
- Flags uncertain cases cleanly for 08_REVIEW_REQUIRED (or 11_UNIDENTIFIED_DOCUMENTS).
- 100% local deterministic rules — no external AI uploads.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Set, Tuple

from .client_master import normalize_emails
from .folder_manager import format_mmmyy
from .text_extractor import ExtractionResult

# Indian GSTIN format: 2 digits + 5 uppercase + 4 digits + 1 uppercase + 1 alnum + Z + 1 alnum
_GSTIN_RE = re.compile(r"\b(\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z])\b")

# Date patterns
_MONTH_MAP = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}

_DATE_LABELED_PATTERNS = [
    # e.g., Invoice Date: 15-12-2026 or Bill Date: 15/12/2026 or Date : 15 Dec 2026
    re.compile(
        r"(?:invoice\s*date|inv\.?\s*date|bill\s*date|tax\s*invoice\s*date|"
        r"statement\s*period|billing\s*period|bill\s*month|return\s*period|"
        r"for\s+the\s+(?:month|period)\s+of|dated?|date)\s*[:\-]?\s*"
        r"(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}|\d{1,2}\s+[A-Za-z]{3,9}\s*,?\s*\d{4}|[A-Za-z]{3,9}\s*[\-\s']?\s*\d{2,4}|\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})",
        re.IGNORECASE,
    ),
]

_GENERIC_DATE_DMY_RE = re.compile(r"\b(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](20\d{2}|\d{2})\b")
_GENERIC_DATE_YMD_RE = re.compile(r"\b(20\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})\b")
_GENERIC_DATE_TXT_RE = re.compile(
    r"\b(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|"
    r"jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|"
    r"nov(?:ember)?|dec(?:ember)?)\s*,?\s*(20\d{2})\b",
    re.IGNORECASE,
)
_MONTH_YEAR_RE = re.compile(
    r"\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|"
    r"jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|"
    r"nov(?:ember)?|dec(?:ember)?)\s*[\-\/'\s]?\s*(20\d{2}|\d{2})\b",
    re.IGNORECASE,
)
# Filename MMMYY pattern like DEC26, JAN27
_FILENAME_MMMYY_RE = re.compile(
    r"(?:^|[_\-\s])(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[\-_]?(2\d|202\d)(?:[_\-\s\.]|$)",
    re.IGNORECASE,
)
# GSTR-2B period like 122026 or 012027 (MMYYYY)
_MMYYYY_RE = re.compile(r"(?:return\s*period|tax\s*period|fp)\s*[:\-]?\s*(\d{2})(20\d{2})", re.IGNORECASE)

# Invoice number patterns (strict to avoid matching dates/phone numbers/GSTINs)
_INVOICE_NO_PATTERNS = [
    re.compile(
        r"(?:tax\s*invoice\s*no\.?|invoice\s*no\.?|invoice\s*number|inv\.?\s*no\.?|"
        r"bill\s*no\.?|bill\s*number|voucher\s*no\.?|receipt\s*no\.?|document\s*no\.?)"
        r"\s*[:\-#]?\s*([A-Z0-9][A-Z0-9\/\-\_]{1,28})",
        re.IGNORECASE,
    ),
    re.compile(
        r"(?:sales\s*invoice|purchase\s*invoice|tax\s*invoice|purchase\s*bill|electricity\s*bill)"
        r"\s*[\-\u2013\u2014:]\s*([A-Z0-9][A-Z0-9\/\-\_]{2,28})",
        re.IGNORECASE,
    ),
]

# Category keywords
_GST_KEYWORDS = [
    "gstr-1", "gstr1", "gstr 1",
    "gstr-2a", "gstr2a", "gstr 2a",
    "gstr-2b", "gstr2b", "gstr 2b",
    "gstr-3b", "gstr3b", "gstr 3b",
    "gstr-9", "gstr9", "gstr 9",
    "gstr-9c", "gstr9c",
    "gst return", "gst challan", "pmt-06", "pmt06", "gst payment receipt",
    "auto-drafted itc", "gstin portal", "goods and services tax",
    "arn :", "arn:", "form gstr",
]

_BANK_KEYWORDS = [
    "bank statement", "account statement", "statement of account",
    "opening balance", "closing balance", "debit", "credit",
    "ifsc", "account number", "a/c no", "passbook",
    "hdfc bank", "icici bank", "state bank of india", "sbi ",
    "axis bank", "kotak mahindra", "punjab national bank", "bank of baroda",
    "canara bank", "union bank", "indusind bank", "yes bank", "idfc first",
    "neft", "rtgs", "imps", "upi/", "utr",
]

_FIXED_ASSET_KEYWORDS = [
    "laptop", "desktop computer", "macbook", "workstation", "server",
    "printer", "scanner", "projector", "machinery", "machine", "equipment",
    "air conditioner", "ac split", "inverter", "ups system", "cctv",
    "office furniture", "executive chair", "conference table", "generator",
    "motor vehicle", "commercial vehicle", "forklift", "cnc machine",
    "capital goods", "fixed asset",
]

_EXPENSE_KEYWORDS = [
    "electricity bill", "electric bill", "bescom", "msedcl", "tata power",
    "adani electricity", "torrent power", "cesc", "bses", "kwh", "units consumed",
    "consumer number", "meter reading", "power supply", "discom",
    "water bill", "internet bill", "broadband", "airtel fiber", "jiofiber",
    "telephone bill", "mobile bill", "rent invoice", "office rent", "lease rent",
    "housekeeping", "security charges", "courier charges", "fuel bill", "petrol",
    "diesel", "hotel bill", "travel bill", "insurance premium", "maintenance bill",
    "repairs and maintenance", "audit fees", "legal fees", "professional fees",
    "advertising expense", "subscription invoice", "cloud hosting",
]

_SALES_KEYWORDS = [
    "sales invoice", "sale invoice", "sales bill", "our tax invoice",
    "customer invoice", "client billing", "sales register", "outward supply",
]

_PURCHASE_KEYWORDS = [
    "purchase invoice", "purchase bill", "vendor invoice", "supplier invoice",
    "supplier bill", "purchase register", "inward supply", "material purchase",
]

_INVOICE_GENERIC_KEYWORDS = [
    "tax invoice", "invoice no", "invoice number", "inv no", "gst invoice",
    "bill of supply", "taxable value", "cgst", "sgst", "igst", "hsn", "sac",
    "sub total", "grand total", "bill to", "billed to", "billed by",
]

_OTHER_DOC_KEYWORDS = [
    "agreement", "mou", "incorporation", "certificate", "pan card",
    "aadhaar", "kyc", "board resolution", "engagement letter", "audit report",
    "balance sheet", "profit and loss", "trial balance", "form 16", "tds certificate",
    "form 26as", "ais ", "itr-", "income tax return", "salary slip", "payroll",
]


@dataclass
class ClassificationResult:
    """Output of classifying a single collected document."""

    client_id: Optional[str] = None
    client_name: str = "UNIDENTIFIED"
    client_match_method: str = ""
    detected_month: str = "UNKNOWN_MONTH"
    document_date: str = ""
    month_source: str = ""
    detected_category: str = "08_REVIEW_REQUIRED"
    category_reason: str = ""
    invoice_number: str = ""
    confidence: str = "LOW"  # HIGH, MEDIUM, LOW
    needs_review: bool = False
    issues: List[Tuple[str, str]] = field(default_factory=list)  # (Issue Code, Human Reason)


def _safe_date(year: int, month: int, day: int = 1) -> Optional[date]:
    if year < 100:
        year += 2000
    if not (2000 <= year <= 2099 and 1 <= month <= 12 and 1 <= day <= 31):
        return None
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _parse_date_token(token: str) -> Optional[Tuple[date, bool]]:
    """Parse a date string into (date, has_explicit_day)."""
    t = token.strip().strip(",.;:")
    if not t:
        return None

    m = _GENERIC_DATE_YMD_RE.fullmatch(t)
    if m:
        d = _safe_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if d:
            return d, True

    m = _GENERIC_DATE_DMY_RE.fullmatch(t)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        # Indian standard: DD/MM/YYYY unless second number > 12
        if b > 12 and a <= 12:
            d = _safe_date(y, a, b)
        else:
            d = _safe_date(y, b, a)
        if d:
            return d, True

    m = _GENERIC_DATE_TXT_RE.fullmatch(t)
    if m:
        mo = _MONTH_MAP.get(m.group(2).lower())
        if mo:
            d = _safe_date(int(m.group(3)), mo, int(m.group(1)))
            if d:
                return d, True

    m = _MONTH_YEAR_RE.fullmatch(t)
    if m:
        mo = _MONTH_MAP.get(m.group(1).lower())
        if mo:
            d = _safe_date(int(m.group(2)), mo, 1)
            if d:
                return d, False

    return None


def _extract_accounting_month(
    text: str, filename: str, metadata: Dict[str, str]
) -> Tuple[str, str, str, bool]:
    """Extract accounting month FROM the document itself (NEVER email/upload date).

    Returns (mmmyy_or_UNKNOWN_MONTH, document_date_str, source_label, is_uncertain).
    """
    candidates_labeled: List[Tuple[str, str]] = []

    # 1. Explicit return period MMYYYY (e.g., GSTR-2B)
    for m in _MMYYYY_RE.finditer(text or ""):
        mo, yr = int(m.group(1)), int(m.group(2))
        d = _safe_date(yr, mo, 1)
        if d:
            candidates_labeled.append((format_mmmyy(d), f"{d.year}-{d.month:02d}"))

    # 2. Explicitly labeled date fields inside document text
    for pat in _DATE_LABELED_PATTERNS:
        for m in pat.finditer(text or ""):
            parsed = _parse_date_token(m.group(1))
            if parsed:
                dt, has_day = parsed
                label = dt.isoformat() if has_day else f"{dt.year}-{dt.month:02d}"
                candidates_labeled.append((format_mmmyy(dt), label))

    if candidates_labeled:
        unique_months = list(dict.fromkeys(mm for mm, _ in candidates_labeled))
        if len(unique_months) == 1:
            return unique_months[0], candidates_labeled[0][1], "document_labeled_date", False
        # Multiple distinct labeled dates found: check if it's a bank statement spanning months or conflict
        # If first date dominates (>=2 hits vs 1), prefer it ONLY cautiously; otherwise mark uncertain!
        counts: Dict[str, int] = {}
        for mm, _ in candidates_labeled:
            counts[mm] = counts.get(mm, 0) + 1
        top_month, top_count = max(counts.items(), key=lambda x: x[1])
        other_months = [mm for mm in unique_months if mm != top_month]
        # Bank statements often list From-To inside the same month or adjacent month; flag if conflicting
        if len(other_months) >= 1 and counts.get(other_months[0], 0) >= top_count:
            return "UNKNOWN_MONTH", "", f"conflicting_dates({','.join(unique_months[:3])})", True
        return top_month, candidates_labeled[0][1], "document_labeled_date", False

    # 3. Any explicit DD/MM/YYYY, YYYY-MM-DD, or DD Mon YYYY inside document text
    generic_dates: List[Tuple[str, str]] = []
    if text:
        for m in _GENERIC_DATE_TXT_RE.finditer(text):
            mo = _MONTH_MAP.get(m.group(2).lower())
            if mo:
                d = _safe_date(int(m.group(3)), mo, int(m.group(1)))
                if d:
                    generic_dates.append((format_mmmyy(d), d.isoformat()))
        for m in _GENERIC_DATE_YMD_RE.finditer(text):
            d = _safe_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            if d:
                generic_dates.append((format_mmmyy(d), d.isoformat()))
        for m in _GENERIC_DATE_DMY_RE.finditer(text):
            a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            d = _safe_date(y, a, b) if (b > 12 and a <= 12) else _safe_date(y, b, a)
            if d:
                generic_dates.append((format_mmmyy(d), d.isoformat()))

    if generic_dates:
        unique_months = list(dict.fromkeys(mm for mm, _ in generic_dates))
        if len(unique_months) == 1:
            return unique_months[0], generic_dates[0][1], "document_text_date", False
        # Too many different dates in text (e.g., bank statement across months): pick most frequent only if clear
        counts = {}
        for mm, _ in generic_dates:
            counts[mm] = counts.get(mm, 0) + 1
        top_month, top_count = max(counts.items(), key=lambda x: x[1])
        if top_count >= len(generic_dates) * 0.65:
            return top_month, generic_dates[0][1], "document_majority_date", False
        return "UNKNOWN_MONTH", "", f"multiple_dates({','.join(unique_months[:4])})", True

    # 4. Month-year text like "December 2026" or "Nov 2026" inside document
    my_hits: List[Tuple[str, str]] = []
    for m in _MONTH_YEAR_RE.finditer(text or ""):
        mo = _MONTH_MAP.get(m.group(1).lower())
        if mo:
            yr_str = m.group(2)
            yr = int(yr_str)
            # Avoid accidentally matching words + 2-digit numbers like "May 15"
            if len(yr_str) == 2 and not (20 <= yr <= 40):
                continue
            d = _safe_date(yr, mo, 1)
            if d:
                my_hits.append((format_mmmyy(d), f"{d.year}-{d.month:02d}"))
    if my_hits:
        unique = list(dict.fromkeys(mm for mm, _ in my_hits))
        if len(unique) == 1:
            return unique[0], my_hits[0][1], "document_month_year", False

    # 5. Clear MMMYY pattern in original filename (secondary document hint, NOT email date!)
    m = _FILENAME_MMMYY_RE.search(filename or "")
    if m:
        mo = _MONTH_MAP.get(m.group(1).lower())
        yr = int(m.group(2))
        if yr < 100:
            yr += 2000
        d = _safe_date(yr, mo or 1, 1)
        if d:
            return format_mmmyy(d), f"{d.year}-{d.month:02d}", "filename_hint", False

    # 6. Never silently fall back to email date / upload date! Flag as uncertain.
    return "UNKNOWN_MONTH", "", "missing_in_document", True


def _extract_invoice_number(text: str, filename: str) -> str:
    combined = f"{text or ''}"
    invalid_tokens = {
        "DATE", "DATED", "NO", "NUMBER", "INVOICE", "BILL", "GST",
        "GSTIN", "TAX", "TOTAL", "AMOUNT", "RS", "INR", "TO", "FROM", "NA", "N/A",
    }
    for pat in _INVOICE_NO_PATTERNS:
        for m in pat.finditer(combined):
            val = m.group(1).strip().strip(".,;:|")
            if len(val) < 2:
                continue
            if val.upper() in invalid_tokens:
                continue
            # Ignore values that look like GSTIN (15-char standard GSTIN)
            if _GSTIN_RE.fullmatch(val.upper()):
                continue
            # Must contain at least one digit to be an invoice number
            if not any(ch.isdigit() for ch in val):
                continue
            return val.upper()

    # Weak filename pattern like INV-2026-101 or INV_104
    fm = re.search(r"\b(INV|BILL|SI|PI)[_\-\s]?([A-Z0-9][A-Z0-9\-]{1,18})\b", filename or "", re.IGNORECASE)
    if fm and any(ch.isdigit() for ch in fm.group(2)):
        return f"{fm.group(1).upper()}-{fm.group(2).upper()}"
    return ""


def _identify_client(
    clients: List[Dict[str, Any]],
    sender_email: str,
    drive_folder_id: str,
    drive_folder_path: str,
    email_subject: str,
    filename: str,
    doc_text: str,
) -> Tuple[Optional[Dict[str, Any]], str, bool]:
    """Identify client strictly; return (client_dict_or_None, match_method, is_ambiguous)."""
    active_clients = [c for c in clients if str(c.get("status", "Active")).lower() == "active"]
    if not active_clients:
        return None, "no_active_clients", False

    # 1. Exact Google Drive Folder ID match (highest reliability for Drive)
    if drive_folder_id:
        matches = [
            c for c in active_clients
            if c.get("drive_folder_id") and c["drive_folder_id"] == drive_folder_id
        ]
        if len(matches) == 1:
            return matches[0], "drive_folder_id", False

    # 2. Exact Sender Email Address match (highest reliability for Gmail)
    sender_norm = (sender_email or "").strip().lower()
    if sender_norm:
        email_matches = []
        for c in active_clients:
            if sender_norm in normalize_emails(c.get("email_address", "")):
                email_matches.append(c)
        if len(email_matches) == 1:
            return email_matches[0], "sender_email", False
        if len(email_matches) > 1:
            return None, "ambiguous_sender_email", True

    # 3. Exact GSTIN found inside document text (very reliable if unique to one client)
    gstins_in_doc: Set[str] = {m.upper() for m in _GSTIN_RE.findall((doc_text or "").upper())}
    if gstins_in_doc:
        gstin_matches = [
            c for c in active_clients
            if c.get("gstin") and c["gstin"].strip().upper() in gstins_in_doc
        ]
        if len(gstin_matches) == 1:
            return gstin_matches[0], "document_gstin", False
        if len(gstin_matches) > 1:
            return None, "ambiguous_document_gstin", True

    # 4. Exact Drive parent folder name or Client ID match
    context_meta = f"{drive_folder_path} {email_subject} {filename}".lower()
    id_matches = [
        c for c in active_clients
        if c.get("client_id") and re.search(rf"\b{re.escape(c['client_id'].lower())}\b", context_meta)
    ]
    if len(id_matches) == 1:
        return id_matches[0], "client_id_in_metadata", False

    # 5. Full Client Name match in Drive folder path / email subject / filename
    name_matches = []
    for c in active_clients:
        cname = (c.get("client_name") or "").strip().lower()
        # Require distinctive name length (>= 5 chars)
        core_name = re.sub(r"\b(pvt|private|ltd|limited|llp|inc|co|services|traders|enterprise|enterprises)\b", "", cname)
        core_name = re.sub(r"\s+", " ", core_name).strip()
        if len(cname) >= 5 and cname in context_meta:
            name_matches.append(c)
        elif len(core_name) >= 5 and core_name in drive_folder_path.lower():
            name_matches.append(c)
    if len(name_matches) == 1:
        return name_matches[0], "client_name_in_path", False
    if len(name_matches) > 1:
        return None, "ambiguous_client_name", True

    return None, "not_matched", False


def _detect_sales_vs_purchase(
    doc_text: str,
    context_text: str,
    client: Optional[Dict[str, Any]],
) -> Tuple[Optional[str], str]:
    """Use GSTIN & Seller/Buyer roles + explicit keywords to separate Sales vs Purchase."""
    text_lower = (doc_text or "").lower()
    ctx_lower = (context_text or "").lower()

    # Check explicit keywords in subject/filename/headers
    explicit_sales = any(k in ctx_lower for k in _SALES_KEYWORDS) or any(
        k in text_lower for k in ("sales invoice", "outward supply", "sales register")
    )
    explicit_purchase = any(k in ctx_lower for k in _PURCHASE_KEYWORDS) or any(
        k in text_lower for k in ("purchase invoice", "inward supply", "purchase register")
    )
    if explicit_sales and not explicit_purchase:
        return "01_SALES", "Explicit sales invoice keyword detected."
    if explicit_purchase and not explicit_sales:
        return "02_PURCHASE", "Explicit purchase invoice keyword detected."

    if not client:
        return None, "Invoice detected, but client is unidentified so Sales vs Purchase cannot be determined."

    client_gstin = (client.get("gstin") or "").strip().upper()
    client_name = (client.get("client_name") or "").strip().lower()
    lines = [ln.strip() for ln in (doc_text or "").splitlines() if ln.strip()]

    # Heuristic 1: Header position — Supplier/Seller is usually at top; Buyer is after "Bill To"/"Billed To"/"Recipient"
    joined_upper = (doc_text or "").upper()
    if client_gstin and client_gstin in joined_upper:
        # Look for explicit seller/buyer labels near client GSTIN
        seller_zone = re.findall(
            r"(?:seller|supplier|from|sold\s*by|issued\s*by|vendor)[^\n]{0,180}",
            doc_text or "",
            re.IGNORECASE,
        )
        buyer_zone = re.findall(
            r"(?:buyer|bill\s*to|billed\s*to|customer|recipient|ship\s*to|sold\s*to)[^\n]{0,180}",
            doc_text or "",
            re.IGNORECASE,
        )
        in_seller = any(client_gstin in z.upper() for z in seller_zone)
        in_buyer = any(client_gstin in z.upper() for z in buyer_zone)
        if in_seller and not in_buyer:
            return "01_SALES", f"Client GSTIN ({client_gstin}) appears in Seller/Supplier section."
        if in_buyer and not in_seller:
            return "02_PURCHASE", f"Client GSTIN ({client_gstin}) appears in Buyer/Bill-To section."

        # Check line position: if client GSTIN appears BEFORE "bill to" marker, likely seller
        pos_client = joined_upper.find(client_gstin)
        pos_bill_to = min(
            [p for p in (
                joined_upper.find("BILL TO"),
                joined_upper.find("BILLED TO"),
                joined_upper.find("BUYER"),
                joined_upper.find("RECIPIENT"),
            ) if p != -1],
            default=-1,
        )
        if pos_bill_to != -1:
            if pos_client < pos_bill_to:
                return "01_SALES", f"Client GSTIN ({client_gstin}) appears as issuer before Bill-To section."
            else:
                return "02_PURCHASE", f"Client GSTIN ({client_gstin}) appears after Bill-To section (buyer)."

    # Heuristic 2: Client name in Seller vs Buyer section (or header top 4 lines)
    if client_name and len(client_name) >= 5:
        header_block = " ".join(lines[:4]).lower()
        bill_to_matches = re.findall(
            r"(?:bill\s*to|billed\s*to|buyer|recipient|customer\s*name)[^\n]{0,180}",
            doc_text or "",
            re.IGNORECASE,
        )
        in_buyer_name = any(client_name in z.lower() for z in bill_to_matches)
        if in_buyer_name and client_name not in header_block:
            return "02_PURCHASE", f"Client name '{client['client_name']}' appears under Bill-To/Buyer."
        if client_name in header_block and not in_buyer_name:
            return "01_SALES", f"Client name '{client['client_name']}' appears in invoice header (issuer)."

    return None, "Tax invoice found, but Seller vs Buyer role is unclear — refusing to guess."


def _classify_category(
    doc_text: str,
    context_text: str,
    client: Optional[Dict[str, Any]],
) -> Tuple[str, str, str]:
    """Return (category_folder, reason, confidence)."""
    text_l = (doc_text or "").lower()
    ctx_l = (context_text or "").lower()
    combined = f"{ctx_l}\n{text_l}"

    # 1. GST Documents (GSTR-1, GSTR-2B, GSTR-3B, challan, etc.)
    gst_hits = [k for k in _GST_KEYWORDS if k in combined]
    if any(k in combined for k in ("gstr-1", "gstr1", "gstr 1", "gstr-2a", "gstr2a", "gstr 2a",
                                   "gstr-2b", "gstr2b", "gstr 2b", "gstr-3b", "gstr3b", "gstr 3b",
                                   "gstr-9", "gstr9", "gst return", "gst challan", "pmt-06", "form gstr")):
        return "06_GST_DOCUMENTS", f"Matched GST document keywords: {', '.join(gst_hits[:3])}.", "HIGH"

    # 2. Bank Statements
    bank_hits = [k for k in _BANK_KEYWORDS if k in combined]
    strong_bank = any(k in combined for k in ("bank statement", "account statement", "statement of account", "passbook"))
    if strong_bank or (len(bank_hits) >= 3 and ("opening balance" in combined or "closing balance" in combined)):
        return "05_BANK_STATEMENTS", f"Matched bank statement indicators: {', '.join(bank_hits[:3])}.", "HIGH"

    # 3. Electricity / Utility / Operating Expense Bills
    exp_hits = [k for k in _EXPENSE_KEYWORDS if k in combined]
    if exp_hits:
        return "03_EXPENSES", f"Matched expense bill keywords: {', '.join(exp_hits[:3])}.", "HIGH"

    # 4. Fixed Assets (computers, machinery, equipment, office furniture, capital goods)
    asset_hits = [k for k in _FIXED_ASSET_KEYWORDS if k in combined]
    has_invoice_cue = any(k in combined for k in _INVOICE_GENERIC_KEYWORDS)
    if asset_hits and (has_invoice_cue or "invoice" in ctx_l or "bill" in ctx_l):
        return "04_FIXED_ASSETS", f"Matched fixed asset purchase keywords: {', '.join(asset_hits[:3])}.", "HIGH"

    # 5. Sales vs Purchase Invoice
    is_sales_or_purchase_cue = (
        has_invoice_cue
        or any(k in combined for k in _SALES_KEYWORDS)
        or any(k in combined for k in _PURCHASE_KEYWORDS)
    )
    if is_sales_or_purchase_cue:
        sp_cat, sp_reason = _detect_sales_vs_purchase(doc_text, context_text, client)
        if sp_cat:
            return sp_cat, sp_reason, "HIGH"
        return "08_REVIEW_REQUIRED", sp_reason, "LOW"

    # 6. Other known non-invoice client documents
    other_hits = [k for k in _OTHER_DOC_KEYWORDS if k in combined]
    if other_hits:
        return "07_OTHER_DOCUMENTS", f"Matched general client document keywords: {', '.join(other_hits[:3])}.", "MEDIUM"

    # 7. Do NOT guess when uncertain!
    return "08_REVIEW_REQUIRED", "Document category could not be determined confidently.", "LOW"


def classify_document(
    extraction: ExtractionResult,
    clients: List[Dict[str, Any]],
    original_filename: str,
    source: str,
    sender_email: str = "",
    email_subject: str = "",
    drive_folder_id: str = "",
    drive_folder_path: str = "",
) -> ClassificationResult:
    """Classify a document into client, accounting month, category, and review flags."""
    res = ClassificationResult()

    # Context text is used carefully alongside document text
    context_text = " ".join(
        p for p in [original_filename, email_subject, drive_folder_path] if p
    )

    # 1. Identify client
    client, match_method, client_ambiguous = _identify_client(
        clients=clients,
        sender_email=sender_email,
        drive_folder_id=drive_folder_id,
        drive_folder_path=drive_folder_path,
        email_subject=email_subject,
        filename=original_filename,
        doc_text=extraction.text,
    )
    res.client_match_method = match_method

    if client:
        res.client_id = client["client_id"]
        res.client_name = client["client_name"]
    else:
        res.client_id = None
        res.client_name = "UNIDENTIFIED"
        reason = (
            "Multiple clients matched sender/document metadata — manual assignment required."
            if client_ambiguous
            else "No matching active client found in CLIENT_MASTER.xlsx."
        )
        res.issues.append(("Missing Client", reason))

    # 2. Check readability
    if not extraction.readable:
        res.issues.append(("Unreadable Document", extraction.error_reason or "File could not be read."))
    elif extraction.is_scanned_or_image and not extraction.text.strip():
        res.issues.append((
            "Unreadable Document",
            extraction.error_reason or "No readable text found (image/scanned document).",
        ))

    # 3. Extract accounting month FROM DOCUMENT (never upload/email date)
    month_code, doc_date, month_src, month_uncertain = _extract_accounting_month(
        extraction.text, original_filename, extraction.metadata
    )
    res.detected_month = month_code
    res.document_date = doc_date
    res.month_source = month_src
    if month_uncertain:
        res.issues.append((
            "Uncertain Month",
            f"Accounting month could not be reliably determined from document contents ({month_src}).",
        ))

    # 4. Detect category
    category, cat_reason, cat_conf = _classify_category(extraction.text, context_text, client)
    res.detected_category = category
    res.category_reason = cat_reason
    res.confidence = cat_conf
    if category == "08_REVIEW_REQUIRED":
        res.issues.append(("Uncertain Category", cat_reason))

    # 5. Detect invoice number (where applicable)
    res.invoice_number = _extract_invoice_number(extraction.text, original_filename)
    invoice_expected_cats = {"01_SALES", "02_PURCHASE", "04_FIXED_ASSETS"}
    if res.detected_category in invoice_expected_cats and not res.invoice_number:
        res.issues.append((
            "Missing Invoice Number",
            "Invoice/bill number could not be detected in this invoice document.",
        ))

    # 6. If unreadable or uncertain month/category, route to 08_REVIEW_REQUIRED (if client known)
    if res.client_id:
        critical_review_issues = {"Unreadable Document", "Uncertain Category", "Uncertain Month"}
        if any(code in critical_review_issues for code, _ in res.issues):
            res.detected_category = "08_REVIEW_REQUIRED"

    res.needs_review = len(res.issues) > 0
    if res.needs_review and res.confidence == "HIGH":
        res.confidence = "MEDIUM"
    return res
