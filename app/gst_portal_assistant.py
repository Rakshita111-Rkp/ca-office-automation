"""Safe, compliant Level-2 GST Portal Assistant (https://www.gst.gov.in/).

Security & Compliance Guarantees:
- NO scraping, NO CAPTCHA bypass, NO OTP/DSC automation.
- NO storage of GST portal passwords or OTPs.
- Opens official https://www.gst.gov.in/ in the user's normal browser.
- Validates generated GSTR-1 JSON before assisted upload.
- Tracks explicit human approvals & portal confirmation references (ARN/Ack).
"""

from __future__ import annotations

import json
import webbrowser
from pathlib import Path
from typing import Any, Dict, List, Tuple

from .config import AppPaths
from .database import Database
from .gst_utils import validate_gstin

GST_PORTAL_URL = "https://www.gst.gov.in/"
GST_OFFLINE_TOOLS_URL = "https://www.gst.gov.in/download/returns"


def validate_gstr1_json_structure(json_path: Path | str) -> Tuple[bool, List[str]]:
    """Pre-upload structural check for generated GSTR-1 JSON payload (b2b, b2cl, b2cs, cdnr, exp, hsn, doc_issue)."""
    p = Path(json_path)
    errors: List[str] = []
    if not p.exists():
        return False, [f"JSON file not found: {p}"]
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception as exc:
        return False, [f"Invalid JSON syntax: {exc}"]

    gstin = (data.get("gstin") or "").strip().upper()
    ok, msg = validate_gstin(gstin)
    if not ok:
        errors.append(f"Header GSTIN invalid: {msg}")

    fp = str(data.get("fp") or "")
    if len(fp) != 6 or not fp.isdigit() or not (1 <= int(fp[:2]) <= 12):
        errors.append(f"Header 'fp' (return period) must be MMYYYY (found '{fp}').")

    # B2B
    for grp in data.get("b2b") or []:
        ctin = grp.get("ctin", "")
        ok_c, msg_c = validate_gstin(ctin)
        if not ok_c:
            errors.append(f"B2B customer GSTIN invalid: {msg_c}")
        for inv in grp.get("inv") or []:
            if not inv.get("inum"):
                errors.append(f"B2B invoice for {ctin} missing 'inum'.")
            if not inv.get("idt"):
                errors.append(f"B2B invoice {inv.get('inum')} missing 'idt'.")

    # B2CL
    for grp in data.get("b2cl") or []:
        if not grp.get("pos"):
            errors.append("B2CL group missing 'pos'.")
        for inv in grp.get("inv") or []:
            if not inv.get("inum") or not inv.get("idt"):
                errors.append(f"B2CL invoice in POS {grp.get('pos')} missing 'inum' or 'idt'.")

    # B2CS (enforce INTRA has no iamt; INTER has no camt/samt)
    for row in data.get("b2cs") or []:
        sply = row.get("sply_ty")
        if sply == "INTRA" and "iamt" in row:
            errors.append(f"B2CS INTRA POS {row.get('pos')} must not include 'iamt'.")
        if sply == "INTER" and ("camt" in row or "samt" in row):
            errors.append(f"B2CS INTER POS {row.get('pos')} must not include 'camt'/'samt'.")

    # CDNR
    for grp in data.get("cdnr") or []:
        ctin = grp.get("ctin", "")
        ok_c, msg_c = validate_gstin(ctin)
        if not ok_c:
            errors.append(f"CDNR recipient GSTIN invalid: {msg_c}")
        for nt in grp.get("nt") or []:
            if nt.get("ntty") not in ("C", "D"):
                errors.append(f"CDNR note {nt.get('nt_num')} invalid 'ntty': {nt.get('ntty')}.")
            if not nt.get("nt_num") or not nt.get("nt_dt"):
                errors.append(f"CDNR note for {ctin} missing 'nt_num' or 'nt_dt'.")

    # EXP
    for grp in data.get("exp") or []:
        if grp.get("exp_typ") not in ("WPAY", "WOPAY"):
            errors.append(f"EXP group invalid 'exp_typ': {grp.get('exp_typ')}.")
        for inv in grp.get("inv") or []:
            if not inv.get("inum") or not inv.get("idt"):
                errors.append(f"EXP invoice missing 'inum' or 'idt'.")

    # HSN (disallow legacy hsn.data; enforce hsn_b2b / hsn_b2c)
    hsn = data.get("hsn")
    if isinstance(hsn, dict) and "data" in hsn:
        errors.append("HSN uses legacy 'hsn.data' — must use 'hsn_b2b' and 'hsn_b2c'.")

    # Table 13 doc_issue math check
    doc_issue = data.get("doc_issue")
    if isinstance(doc_issue, dict):
        for blk in doc_issue.get("doc_det") or []:
            for d in blk.get("docs") or []:
                if int(d.get("totnum", 0)) - int(d.get("cancel", 0)) != int(d.get("net_issue", -1)):
                    errors.append(f"doc_issue {d.get('from')}..{d.get('to')}: totnum - cancel != net_issue.")

    return len(errors) == 0, errors


def generate_portal_checklist(
    client: Dict[str, Any],
    return_period: str,
    gstr1_json_path: str,
    gstr3b_excel_path: str,
    out_dir: Path,
) -> Path:
    """Create a clear copy-friendly checklist for the CA to review & upload on gst.gov.in."""
    out_dir.mkdir(parents=True, exist_ok=True)
    ok_json, json_errs = validate_gstr1_json_structure(gstr1_json_path) if gstr1_json_path else (False, ["Not generated yet"])
    chk_path = out_dir / f"{client['client_id']}_{return_period.upper()}_PORTAL_CHECKLIST.txt"

    lines = [
        "================================================================",
        "GST PORTAL ASSISTED ENTRY & UPLOAD CHECKLIST (HUMAN APPROVED)",
        "================================================================",
        f"Client ID     : {client['client_id']}",
        f"Client Name   : {client['client_name']}",
        f"GSTIN         : {client.get('gstin', '') or '(MISSING)'}",
        f"Return Period : {return_period.upper()}",
        f"Official URL  : {GST_PORTAL_URL}",
        "",
        "--- GSTR-1 PRE-UPLOAD CHECK ---",
        f"JSON File     : {gstr1_json_path or '(not prepared)'}",
        f"Schema Check  : {'PASSED' if ok_json else 'FAILED — FIX BEFORE UPLOAD'}",
    ]
    for e in json_errs:
        lines.append(f"  * {e}")

    lines.extend([
        "",
        "--- STEP-BY-STEP ON GST PORTAL (USER CONTROLLED) ---",
        "1. First open the official GST Returns Offline Tool (download from:",
        f"   {GST_OFFLINE_TOOLS_URL}) and import/validate the GSTR-1 JSON above.",
        "2. Log in manually to https://www.gst.gov.in/ using your Username, Password & CAPTCHA.",
        "   (This app NEVER asks for or stores GST passwords or OTPs.)",
        "3. Navigate to: Services -> Returns -> Returns Dashboard.",
        f"4. Select Financial Year and Return Period ({return_period.upper()}) -> Search.",
        "5. Under GSTR-1 -> click 'PREPARE OFFLINE' -> Upload the validated JSON file.",
        "6. Wait for GST Portal status to show 'Processed' (check error report if any).",
        "7. Review all summary values in GSTR-1 & GSTR-3B against your Draft Excel:",
        f"   GSTR-3B Draft: {gstr3b_excel_path or '(not prepared)'}",
        "8. ONLY AFTER CA APPROVAL: verify liability, offset cash/credit ledger, and sign via DSC/EVC manually.",
        "9. Back in the desktop app, click 'Confirm Uploaded' or 'Confirm Filed' and record the ARN/Reference.",
        "",
        "NOTE: For fully automated server-to-server API upload (optional future upgrade),",
        "you would need an authorised GSP/ASP subscription (e.g., ClearTax / IRIS / Cygnet / Masters India).",
    ])
    chk_path.write_text("\n".join(lines), encoding="utf-8")
    return chk_path


class GSTPortalAssistant:
    """Level-2 assisted portal workflow with explicit human approval gates."""

    def __init__(self, paths: AppPaths, db: Database) -> None:
        self.paths = paths
        self.db = db

    def open_gst_portal(self) -> None:
        webbrowser.open(GST_PORTAL_URL)

    def open_offline_tools_page(self) -> None:
        webbrowser.open(GST_OFFLINE_TOOLS_URL)

    def record_approval(
        self,
        client_id: str,
        financial_year: str,
        return_period: str,
        return_type: str,
        approved_by: str,
        notes: str = "",
    ) -> None:
        existing = self.db.get_gst_return_statuses(client_id, financial_year, return_period)
        cur = next((r for r in existing if r["return_type"] == return_type.upper()), {})
        self.db.upsert_gst_return_status({
            **cur,
            "client_id": client_id,
            "financial_year": financial_year,
            "return_period": return_period.upper(),
            "return_type": return_type.upper(),
            "approval_status": "Approved by CA",
            "approved_by": approved_by or "CA User",
            "notes": notes or cur.get("notes", ""),
        })

    def confirm_portal_upload(
        self,
        client_id: str,
        financial_year: str,
        return_period: str,
        return_type: str,
        reference_no: str,
    ) -> None:
        existing = self.db.get_gst_return_statuses(client_id, financial_year, return_period)
        cur = next((r for r in existing if r["return_type"] == return_type.upper()), {})
        self.db.upsert_gst_return_status({
            **cur,
            "client_id": client_id,
            "financial_year": financial_year,
            "return_period": return_period.upper(),
            "return_type": return_type.upper(),
            "portal_upload_status": "Uploaded - Confirmed",
            "reference_no": reference_no.strip(),
        })

    def confirm_return_filed(
        self,
        client_id: str,
        financial_year: str,
        return_period: str,
        return_type: str,
        arn_no: str,
    ) -> None:
        existing = self.db.get_gst_return_statuses(client_id, financial_year, return_period)
        cur = next((r for r in existing if r["return_type"] == return_type.upper()), {})
        self.db.upsert_gst_return_status({
            **cur,
            "client_id": client_id,
            "financial_year": financial_year,
            "return_period": return_period.upper(),
            "return_type": return_type.upper(),
            "filing_status": "Filed - Confirmed",
            "reference_no": arn_no.strip() or cur.get("reference_no", ""),
        })
