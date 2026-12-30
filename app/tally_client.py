"""Official TallyPrime HTTP/XML integration client.

Uses TallyPrime's built-in XML Server interface (configurable host/port — never hardcoded).
Guarantees:
- Never assumes the currently open Tally company is the right client.
- Never enables auto-creation of ledgers or silent modification of amounts.
- Parses actual TallyPrime XML response tags (<CREATED>, <ALTERED>, <ERRORS>, <LINEERROR>, <LASTVCHID>).
- Handles unavailable service, bad port, timeouts, and malformed XML cleanly.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape


def _r2(val: float | int | Decimal) -> Decimal:
    return Decimal(str(val or 0)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _to_tally_date(date_str: str) -> str:
    """Convert DD-MM-YYYY or YYYY-MM-DD to Tally XML YYYYMMDD format."""
    s = (date_str or "").strip()
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%Y%m%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    return ""


def _sanitize_xml_text(val: Any) -> str:
    text = str(val or "")
    # Remove XML-illegal control characters
    cleaned = "".join(ch for ch in text if ch in ("\t", "\n", "\r") or ord(ch) >= 0x20)
    return xml_escape(cleaned)


@dataclass
class TallyResponse:
    ok: bool = False
    created: int = 0
    altered: int = 0
    deleted: int = 0
    errors: int = 0
    exceptions: int = 0
    last_vch_id: str = ""
    line_errors: List[str] = field(default_factory=list)
    raw_xml: str = ""
    transport_error: str = ""


def detect_tally_installation(configured_path: str = "") -> Dict[str, Any]:
    """Detect TallyPrime executable on Windows without assuming a single hardcoded path."""
    candidates: List[Path] = []
    if configured_path:
        p = Path(configured_path)
        if p.is_dir():
            candidates.append(p / "tally.exe")
        else:
            candidates.append(p)

    for env_var in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        base = os.environ.get(env_var)
        if base:
            candidates.append(Path(base) / "TallyPrime" / "tally.exe")
            candidates.append(Path(base) / "Tally.ERP9" / "tally.exe")
    candidates.extend([
        Path(r"C:\TallyPrime\tally.exe"),
        Path(r"D:\TallyPrime\tally.exe"),
        Path(r"C:\Tally\tally.exe"),
    ])

    found_exe = ""
    for c in candidates:
        try:
            if c.exists() and c.is_file():
                found_exe = str(c)
                break
        except Exception:
            continue

    running = is_tally_process_running()
    return {
        "installed": bool(found_exe),
        "executable_path": found_exe,
        "process_running": running,
    }


def is_tally_process_running() -> bool:
    """Check if TallyPrime process is currently running (Windows)."""
    if sys.platform != "win32":
        return False
    try:
        proc = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq tally.exe", "/NH"],
            capture_output=True,
            text=True,
            timeout=5,
            check=False,
        )
        return "tally.exe" in (proc.stdout or "").lower()
    except Exception:
        return False


def post_tally_xml(host: str, port: int, xml_body: str, timeout: int = 15) -> Tuple[bool, str, str]:
    """Send raw XML request to TallyPrime HTTP server.

    Returns (success, response_text, error_message).
    """
    clean_host = (host or "127.0.0.1").strip()
    try:
        clean_port = int(port)
        if not (1 <= clean_port <= 65535):
            return False, "", f"Invalid port number: {port}. Must be between 1 and 65535."
    except (TypeError, ValueError):
        return False, "", f"Invalid port number: {port}."

    url = f"http://{clean_host}:{clean_port}"
    data = xml_body.encode("utf-8")
    req = urllib.request.Request(
        url,
        data=data,
        method="POST",
        headers={"Content-Type": "text/xml; charset=utf-8"},
    )
    try:
        with urllib.request.urlopen(req, timeout=max(3, int(timeout))) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            return True, raw, ""
    except urllib.error.URLError as exc:
        reason = getattr(exc, "reason", exc)
        return (
            False,
            "",
            f"Cannot connect to TallyPrime at {url} ({reason}). "
            "Ensure TallyPrime is running with HTTP/XML Client/Server enabled on this port "
            "(Gateway of Tally -> F1 Help -> Settings -> Connectivity -> Client/Server configuration).",
        )
    except TimeoutError:
        return False, "", f"Connection to TallyPrime at {url} timed out after {timeout}s."
    except Exception as exc:
        return False, "", f"TallyPrime communication error: {exc}"


def build_list_companies_xml() -> str:
    return (
        "<ENVELOPE>"
        "<HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>"
        "<TYPE>Collection</TYPE><ID>List of Companies</ID></HEADER>"
        "<BODY><DESC><STATICVARIABLES>"
        "<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"
        "</STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"List of Companies\" ISMODIFY=\"No\">"
        "<TYPE>Company</TYPE>"
        "<NATIVEMETHOD>NAME</NATIVEMETHOD>"
        "<NATIVEMETHOD>GUID</NATIVEMETHOD>"
        "<NATIVEMETHOD>BOOKSFROM</NATIVEMETHOD>"
        "</COLLECTION>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def list_open_companies(host: str, port: int, timeout: int = 10) -> Tuple[bool, List[Dict[str, str]], str]:
    """Query TallyPrime for currently open companies (returns NAME, GUID, BOOKSFROM)."""
    ok, raw, err = post_tally_xml(host, port, build_list_companies_xml(), timeout=timeout)
    if not ok:
        return False, [], err
    try:
        root = ET.fromstring(raw)
        companies: List[Dict[str, str]] = []
        for elem in root.iter("COMPANY"):
            name = (elem.attrib.get("NAME") or elem.findtext("NAME") or "").strip()
            guid = (elem.findtext("GUID") or "").strip()
            books_from = (elem.findtext("BOOKSFROM") or "").strip()
            if name:
                companies.append({"name": name, "guid": guid, "books_from": books_from})
        return True, companies, ""
    except ET.ParseError as exc:
        return False, [], f"TallyPrime returned non-XML or invalid XML response: {exc}"


def build_list_ledgers_xml(company_name: str) -> str:
    safe_co = _sanitize_xml_text(company_name)
    return (
        "<ENVELOPE>"
        "<HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>"
        "<TYPE>Collection</TYPE><ID>CA_LEDGER_LIST</ID></HEADER>"
        "<BODY><DESC><STATICVARIABLES>"
        f"<SVCURRENTCOMPANY>{safe_co}</SVCURRENTCOMPANY>"
        "<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"
        "</STATICVARIABLES>"
        "<TDL><TDLMESSAGE>"
        "<COLLECTION NAME=\"CA_LEDGER_LIST\" ISMODIFY=\"No\">"
        "<TYPE>Ledger</TYPE>"
        "<NATIVEMETHOD>NAME</NATIVEMETHOD>"
        "<NATIVEMETHOD>PARENT</NATIVEMETHOD>"
        "<NATIVEMETHOD>PARTYGSTIN</NATIVEMETHOD>"
        "</COLLECTION>"
        "</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"
    )


def fetch_company_ledgers(
    host: str, port: int, company_name: str, timeout: int = 15
) -> Tuple[bool, List[Dict[str, str]], str]:
    """Fetch existing ledgers from a specific verified TallyPrime company."""
    ok, raw, err = post_tally_xml(host, port, build_list_ledgers_xml(company_name), timeout=timeout)
    if not ok:
        return False, [], err
    try:
        root = ET.fromstring(raw)
        ledgers: List[Dict[str, str]] = []
        for elem in root.iter("LEDGER"):
            name = (elem.attrib.get("NAME") or elem.findtext("NAME") or "").strip()
            parent = (elem.findtext("PARENT") or "").strip()
            gstin = (elem.findtext("PARTYGSTIN") or "").strip()
            if name:
                ledgers.append({"name": name, "parent": parent, "gstin": gstin})
        return True, ledgers, ""
    except ET.ParseError as exc:
        return False, [], f"Invalid ledger XML response from TallyPrime: {exc}"


def verify_company_open(
    expected_company: str,
    open_companies: List[Dict[str, str]],
    expected_guid: str = "",
) -> Tuple[bool, Optional[Dict[str, str]], str]:
    """Strictly verify expected client company is open — rejects missing or ambiguous matches."""
    target = (expected_company or "").strip()
    if not target and not expected_guid:
        return False, None, "No Tally company name is mapped for this client."

    if expected_guid:
        guid_matches = [c for c in open_companies if c.get("guid") and c["guid"].lower() == expected_guid.lower()]
        if len(guid_matches) == 1:
            return True, guid_matches[0], f"Verified by GUID: {guid_matches[0]['name']}"
        if len(guid_matches) > 1:
            return False, None, "Ambiguous Tally company GUID match — please confirm manually."

    exact = [c for c in open_companies if c["name"].strip().lower() == target.lower()]
    if len(exact) == 1:
        return True, exact[0], f"Verified exact open company: {exact[0]['name']}"
    if len(exact) > 1:
        return False, None, f"Multiple open companies match '{target}' — refusing to import."

    names = ", ".join(c["name"] for c in open_companies) if open_companies else "(none)"
    return (
        False,
        None,
        f"Expected Tally company '{target}' is NOT open. Currently open: {names}. "
        "Please open the correct client company in TallyPrime before importing.",
    )


def build_voucher_import_xml(company_name: str, voucher: Dict[str, Any]) -> str:
    """Build official TallyPrime XML Import payload for a single balanced voucher.

    NEVER sets ACTION='Create' on ledgers — missing ledgers fail loudly in Tally response.
    Sign convention in Tally XML:
      Debit line  : ISDEEMEDPOSITIVE=Yes, AMOUNT = -abs(val)
      Credit line : ISDEEMEDPOSITIVE=No,  AMOUNT = +abs(val)
    """
    vdate = _to_tally_date(voucher["voucher_date"])
    if not vdate:
        raise ValueError(f"Invalid voucher date for Tally XML: {voucher.get('voucher_date')}")
    vtype = (voucher.get("voucher_type") or "").strip()
    if not vtype:
        raise ValueError("Voucher type is required.")

    lines = voucher.get("lines") or []
    if len(lines) < 2:
        raise ValueError("Voucher must have at least 2 ledger lines (debit & credit).")

    dr_total = sum((_r2(ln["amount"]) for ln in lines if ln.get("is_deemed_positive")), Decimal("0.00"))
    cr_total = sum((_r2(ln["amount"]) for ln in lines if not ln.get("is_deemed_positive")), Decimal("0.00"))
    if abs(dr_total - cr_total) > Decimal("0.01"):
        raise ValueError(f"Unbalanced voucher: Debit ₹{dr_total} != Credit ₹{cr_total}.")

    safe_co = _sanitize_xml_text(company_name)
    safe_vtype = _sanitize_xml_text(vtype)
    safe_vnum = _sanitize_xml_text(voucher.get("voucher_number", ""))
    safe_party = _sanitize_xml_text(voucher.get("party_ledger", ""))
    safe_narr = _sanitize_xml_text(voucher.get("narration", ""))
    remote_id = _sanitize_xml_text(voucher.get("voucher_uid", ""))

    entries_xml: List[str] = []
    for ln in lines:
        amt = abs(_r2(ln["amount"]))
        is_dr = bool(ln.get("is_deemed_positive"))
        signed_amt = f"-{amt:.2f}" if is_dr else f"{amt:.2f}"
        pos_flag = "Yes" if is_dr else "No"
        safe_ledger = _sanitize_xml_text(ln["ledger"])
        entries_xml.append(
            "<ALLLEDGERENTRIES.LIST>"
            f"<LEDGERNAME>{safe_ledger}</LEDGERNAME>"
            f"<ISDEEMEDPOSITIVE>{pos_flag}</ISDEEMEDPOSITIVE>"
            f"<AMOUNT>{signed_amt}</AMOUNT>"
            "</ALLLEDGERENTRIES.LIST>"
        )

    return (
        "<ENVELOPE>"
        "<HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER>"
        "<BODY><IMPORTDATA>"
        "<REQUESTDESC><REPORTNAME>Vouchers</REPORTNAME>"
        "<STATICVARIABLES>"
        f"<SVCURRENTCOMPANY>{safe_co}</SVCURRENTCOMPANY>"
        "</STATICVARIABLES></REQUESTDESC>"
        "<REQUESTDATA>"
        "<TALLYMESSAGE xmlns:UDF=\"TallyUDF\">"
        f"<VOUCHER REMOTEID=\"{remote_id}\" VCHTYPE=\"{safe_vtype}\" ACTION=\"Create\">"
        f"<DATE>{vdate}</DATE>"
        f"<VOUCHERTYPENAME>{safe_vtype}</VOUCHERTYPENAME>"
        f"<VOUCHERNUMBER>{safe_vnum}</VOUCHERNUMBER>"
        f"<REFERENCE>{safe_vnum}</REFERENCE>"
        f"<PARTYLEDGERNAME>{safe_party}</PARTYLEDGERNAME>"
        f"<NARRATION>{safe_narr}</NARRATION>"
        "<PERSISTEDVIEW>Accounting Voucher View</PERSISTEDVIEW>"
        + "".join(entries_xml)
        + "</VOUCHER>"
        "</TALLYMESSAGE>"
        "</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"
    )


def parse_tally_import_response(raw_xml: str) -> TallyResponse:
    """Parse actual TallyPrime XML response accurately (never assumes success)."""
    resp = TallyResponse(raw_xml=raw_xml)
    if not raw_xml or not raw_xml.strip():
        resp.transport_error = "TallyPrime returned an empty response."
        return resp
    try:
        root = ET.fromstring(raw_xml)
    except ET.ParseError as exc:
        resp.transport_error = f"Could not parse TallyPrime response XML: {exc}"
        return resp

    def _int_tag(tag: str) -> int:
        val = root.findtext(f".//{tag}")
        try:
            return int((val or "0").strip())
        except ValueError:
            return 0

    resp.created = _int_tag("CREATED")
    resp.altered = _int_tag("ALTERED")
    resp.deleted = _int_tag("DELETED")
    resp.errors = _int_tag("ERRORS")
    resp.exceptions = _int_tag("EXCEPTIONS")
    resp.last_vch_id = (root.findtext(".//LASTVCHID") or "").strip()
    resp.line_errors = [
        (el.text or "").strip()
        for el in root.iter("LINEERROR")
        if (el.text or "").strip()
    ]
    resp.ok = (resp.created > 0 or resp.altered > 0) and resp.errors == 0 and resp.exceptions == 0 and not resp.line_errors
    return resp


def send_voucher_to_tally(
    host: str, port: int, company_name: str, voucher: Dict[str, Any], timeout: int = 20
) -> TallyResponse:
    """Build XML, POST to TallyPrime, and parse exact response."""
    try:
        xml_payload = build_voucher_import_xml(company_name, voucher)
    except Exception as exc:
        return TallyResponse(ok=False, transport_error=str(exc), line_errors=[str(exc)])

    ok, raw, err = post_tally_xml(host, port, xml_payload, timeout=timeout)
    if not ok:
        return TallyResponse(ok=False, transport_error=err, line_errors=[err])
    return parse_tally_import_response(raw)
