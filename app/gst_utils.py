"""GSTIN validation, Indian state codes, Financial Year / Return Period helpers, and currency parsing."""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Dict, List, Optional, Tuple

# Official Indian GST State / UT Codes
STATE_CODES: Dict[str, str] = {
    "01": "Jammu & Kashmir",
    "02": "Himachal Pradesh",
    "03": "Punjab",
    "04": "Chandigarh",
    "05": "Uttarakhand",
    "06": "Haryana",
    "07": "Delhi",
    "08": "Rajasthan",
    "09": "Uttar Pradesh",
    "10": "Bihar",
    "11": "Sikkim",
    "12": "Arunachal Pradesh",
    "13": "Nagaland",
    "14": "Manipur",
    "15": "Mizoram",
    "16": "Tripura",
    "17": "Meghalaya",
    "18": "Assam",
    "19": "West Bengal",
    "20": "Jharkhand",
    "21": "Odisha",
    "22": "Chhattisgarh",
    "23": "Madhya Pradesh",
    "24": "Gujarat",
    "25": "Daman & Diu",
    "26": "Dadra & Nagar Haveli and Daman & Diu",
    "27": "Maharashtra",
    "28": "Andhra Pradesh (Old)",
    "29": "Karnataka",
    "30": "Goa",
    "31": "Lakshadweep",
    "32": "Kerala",
    "33": "Tamil Nadu",
    "34": "Puducherry",
    "35": "Andaman & Nicobar Islands",
    "36": "Telangana",
    "37": "Andhra Pradesh",
    "38": "Ladakh",
    "97": "Other Territory",
}

STATE_NAME_TO_CODE: Dict[str, str] = {v.lower(): k for k, v in STATE_CODES.items()}
STATE_NAME_TO_CODE.update({
    "mh": "27", "maharastra": "27", "mumbai": "27", "pune": "27",
    "gj": "24", "ahmedabad": "24", "surat": "24",
    "dl": "07", "new delhi": "07",
    "ka": "29", "bengaluru": "29", "bangalore": "29",
    "tn": "33", "chennai": "33",
    "up": "09", "noida": "09",
    "hr": "06", "gurugram": "06", "gurgaon": "06",
    "rj": "08", "jaipur": "08",
    "wb": "19", "kolkata": "19",
    "ts": "36", "hyderabad": "36",
    "ap": "37",
    "kl": "32", "kochi": "32",
    "mp": "23", "indore": "23",
    "pb": "03",
})

GSTIN_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
GSTIN_RE = re.compile(r"^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]$")

_MONTH_NUM = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}
_NUM_MONTH = {v: k for k, v in _MONTH_NUM.items()}

# Standard GST rate slabs in India (used to flag odd tax rates for CA confirmation)
STANDARD_GST_RATES = {0.0, 0.1, 0.25, 1.0, 1.5, 3.0, 5.0, 6.0, 7.5, 12.0, 18.0, 28.0}


def round2(val: float | int | Decimal | None) -> float:
    if val is None:
        return 0.0
    try:
        return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    except (InvalidOperation, ValueError):
        return 0.0


def parse_amount(raw: str | float | int | None) -> Optional[float]:
    """Parse Indian/standard formatted numeric amount like '1,23,456.78' or 'Rs. 45,000/-'.

    Returns None when value is blank or unparseable (NEVER invents 0.0 for missing numbers!).
    """
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return round2(raw)
    s = str(raw).strip()
    if not s or s.upper() in ("-", "NA", "N/A", "NIL", "NONE"):
        return None
    # Strip currency symbols, suffixes, commas, spaces
    s = re.sub(r"(?:INR|RS\.?|₹|/-|\s)", "", s, flags=re.IGNORECASE)
    s = s.replace(",", "")
    # Handle bracketed negatives like (1250.00)
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    if not re.fullmatch(r"-?\d+(?:\.\d+)?", s):
        return None
    val = float(s)
    if neg:
        val = -val
    return round2(val)


def compute_gstin_checksum(gstin_14: str) -> str:
    """Official GSTN mod-36 check character calculation for first 14 characters."""
    factor = 1
    total = 0
    for ch in gstin_14.upper():
        code_point = GSTIN_CHARS.index(ch)
        digit = factor * code_point
        factor = 2 if factor == 1 else 1
        digit = (digit // 36) + (digit % 36)
        total += digit
    check_code = (36 - (total % 36)) % 36
    return GSTIN_CHARS[check_code]


def validate_gstin(gstin: str) -> Tuple[bool, str]:
    """Validate GSTIN structure, state code, and mod-36 checksum.

    Note: This validates format/checksum locally. Live taxpayer active status
    requires checking gst.gov.in Search Taxpayer or an authorised GSP API.
    """
    g = (gstin or "").strip().upper()
    if not g:
        return False, "GSTIN is blank."
    if len(g) != 15:
        return False, f"GSTIN '{g}' must be exactly 15 characters (found {len(g)})."
    if not GSTIN_RE.fullmatch(g):
        return False, f"GSTIN '{g}' does not match official format (2 digits + PAN + entity + Z + check)."
    state_code = g[:2]
    if state_code not in STATE_CODES:
        return False, f"GSTIN '{g}' has invalid state code '{state_code}'."
    expected_check = compute_gstin_checksum(g[:14])
    if g[14] != expected_check:
        return (
            False,
            f"GSTIN '{g}' check digit mismatch (expected '{expected_check}', found '{g[14]}'). "
            "Verify against official GST portal Search Taxpayer.",
        )
    return True, f"Valid format ({STATE_CODES[state_code]})."


def mmmyy_to_mmyyyy(mmmyy: str) -> str:
    """Convert 'DEC26' -> '122026' (official GSTN 'fp' format)."""
    s = (mmmyy or "").strip().upper()
    m = re.fullmatch(r"([A-Z]{3})(\d{2})", s)
    if not m or m.group(1) not in _MONTH_NUM:
        return ""
    return f"{_MONTH_NUM[m.group(1)]:02d}{2000 + int(m.group(2))}"


def mmyyyy_to_mmmyy(mmyyyy: str) -> str:
    """Convert '122026' -> 'DEC26'."""
    s = (mmyyyy or "").strip()
    m = re.fullmatch(r"(\d{2})(20\d{2})", s)
    if not m:
        return ""
    mo = int(m.group(1))
    yr = int(m.group(2)) % 100
    if mo not in _NUM_MONTH:
        return ""
    return f"{_NUM_MONTH[mo]}{yr:02d}"


def mmmyy_to_fy(mmmyy: str) -> str:
    """Convert 'DEC26' -> 'FY2026-27', 'JAN27' -> 'FY2026-27', 'APR27' -> 'FY2027-28'."""
    s = (mmmyy or "").strip().upper()
    m = re.fullmatch(r"([A-Z]{3})(\d{2})", s)
    if not m or m.group(1) not in _MONTH_NUM:
        return "UNKNOWN_FY"
    mo = _MONTH_NUM[m.group(1)]
    yr = 2000 + int(m.group(2))
    start_yr = yr if mo >= 4 else yr - 1
    return f"FY{start_yr}-{(start_yr + 1) % 100:02d}"


def fy_months_mmmyy(fy_label: str) -> List[str]:
    """Return ordered list of 12 MMMYY codes for 'FY2026-27' (APR26 .. MAR27)."""
    m = re.search(r"(20\d{2})", fy_label or "")
    if not m:
        return []
    start_yr = int(m.group(1))
    months = []
    for mo in range(4, 13):
        months.append(f"{_NUM_MONTH[mo]}{start_yr % 100:02d}")
    for mo in range(1, 4):
        months.append(f"{_NUM_MONTH[mo]}{(start_yr + 1) % 100:02d}")
    return months


def resolve_pos_code(raw_pos: str, fallback_gstin: str = "") -> str:
    """Resolve 2-digit GST state code from text like '27-Maharashtra', 'Gujarat', or GSTIN."""
    s = (raw_pos or "").strip()
    if s:
        m = re.search(r"\b(\d{2})\b", s)
        if m and m.group(1) in STATE_CODES:
            return m.group(1)
        sl = s.lower()
        for name, code in STATE_NAME_TO_CODE.items():
            if name in sl:
                return code
    if fallback_gstin and len(fallback_gstin.strip()) >= 2:
        sc = fallback_gstin.strip()[:2]
        if sc in STATE_CODES:
            return sc
    return ""


def format_pos(code: str) -> str:
    if code in STATE_CODES:
        return f"{code}-{STATE_CODES[code]}"
    return ""


def normalize_invoice_number(inv_no: str) -> str:
    """Normalize invoice number for reconciliation matching (removes spaces/leading zeros in segments)."""
    if not inv_no:
        return ""
    s = re.sub(r"[^A-Z0-9]", "", inv_no.strip().upper())
    return s


def to_ddmmyyyy(raw_date: str) -> str:
    """Normalize date string to GSTN official 'DD-MM-YYYY' format when clearly parseable."""
    s = (raw_date or "").strip()
    if not s:
        return ""
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d %b %Y", "%d %B %Y", "%d-%b-%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%d-%m-%Y")
        except ValueError:
            continue
    return s


def get_default_fy_options() -> List[str]:
    now = datetime.now()
    cur_start = now.year if now.month >= 4 else now.year - 1
    return [f"FY{y}-{(y + 1) % 100:02d}" for y in (cur_start - 1, cur_start, cur_start + 1)]
