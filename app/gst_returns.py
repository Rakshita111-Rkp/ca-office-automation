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
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List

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
)

GSTR1_SCHEMA_VERSION_NOTE = "GST3.2.4"  # Reference version; verify latest in GST Offline Tool at gst.gov.in
B2CL_THRESHOLD = 250000.0  # Inter-state unregistered invoice threshold check (confirm current CBIC notification)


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
    def prepare_gstr1(self, client: Dict[str, Any], return_period: str, prev_fy_turnover: float = 0.0, cur_fy_turnover: float = 0.0) -> Dict[str, Any]:
        cid = client["client_id"]
        cname = client["client_name"]
        client_gstin = (client.get("gstin") or "").strip().upper()
        rp = return_period.upper()
        fy = mmmyy_to_fy(rp)
        fp = mmmyy_to_mmyyyy(rp)

        sales = self.db.get_extracted_records(cid, rp, record_type="SALES")

        b2b_groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        b2cl_rows: List[Dict[str, Any]] = []
        b2cs_map: Dict[tuple, Dict[str, Any]] = {}
        cdnr_rows: List[Dict[str, Any]] = []
        exp_rows: List[Dict[str, Any]] = []
        hsn_map: Dict[str, Dict[str, Any]] = {}

        for s in sales:
            txval = round2(s.get("taxable_value") or 0)
            camt = round2(s.get("cgst") or 0)
            samt = round2(s.get("sgst") or 0)
            iamt = round2(s.get("igst") or 0)
            csamt = round2(s.get("cess") or 0)
            val = round2(s.get("invoice_total") or (txval + camt + samt + iamt + csamt))
            rt = round2(s.get("tax_rate") or 0)
            pos = resolve_pos_code(s.get("place_of_supply", ""), fallback_gstin=s.get("party_gstin") or client_gstin) or "97"
            subtype = s.get("doc_subtype", "INVOICE")
            ctin = (s.get("party_gstin") or "").strip().upper()
            inum = s.get("invoice_number", "")
            idt = s.get("invoice_date", "")
            rchrg = s.get("reverse_charge", "N") or "N"
            nature = s.get("nature_of_supply", "INTRA")

            # Classify outward supply bucket
            if subtype == "EXPORT":
                exp_rows.append(s)
            elif subtype in ("CREDIT_NOTE", "DEBIT_NOTE"):
                cdnr_rows.append(s)
            elif ctin and len(ctin) == 15:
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
            elif nature == "INTER" and val > B2CL_THRESHOLD:
                b2cl_rows.append(s)
            else:
                sply_ty = "INTER" if nature == "INTER" else "INTRA"
                key = (sply_ty, pos, rt)
                if key not in b2cs_map:
                    b2cs_map[key] = {"sply_ty": sply_ty, "pos": pos, "typ": "OE", "rt": rt, "txval": 0.0, "iamt": 0.0, "camt": 0.0, "samt": 0.0, "csamt": 0.0}
                b2cs_map[key]["txval"] = round2(b2cs_map[key]["txval"] + txval)
                b2cs_map[key]["iamt"] = round2(b2cs_map[key]["iamt"] + iamt)
                b2cs_map[key]["camt"] = round2(b2cs_map[key]["camt"] + camt)
                b2cs_map[key]["samt"] = round2(b2cs_map[key]["samt"] + samt)
                b2cs_map[key]["csamt"] = round2(b2cs_map[key]["csamt"] + csamt)

            # HSN/SAC summary
            hsn_code = (s.get("hsn_sac") or "MISSING").strip()
            if hsn_code not in hsn_map:
                hsn_map[hsn_code] = {"hsn_sc": hsn_code, "desc": "", "uqc": "OTH", "qty": 0, "val": 0.0, "txval": 0.0, "iamt": 0.0, "camt": 0.0, "samt": 0.0, "csamt": 0.0}
            hsn_map[hsn_code]["val"] = round2(hsn_map[hsn_code]["val"] + val)
            hsn_map[hsn_code]["txval"] = round2(hsn_map[hsn_code]["txval"] + txval)
            hsn_map[hsn_code]["iamt"] = round2(hsn_map[hsn_code]["iamt"] + iamt)
            hsn_map[hsn_code]["camt"] = round2(hsn_map[hsn_code]["camt"] + camt)
            hsn_map[hsn_code]["samt"] = round2(hsn_map[hsn_code]["samt"] + samt)
            hsn_map[hsn_code]["csamt"] = round2(hsn_map[hsn_code]["csamt"] + csamt)

        # Build official-schema-aligned GSTR-1 JSON
        b2b_json = [{"ctin": ctin, "inv": invs} for ctin, invs in sorted(b2b_groups.items())]
        b2cs_json = list(b2cs_map.values())
        hsn_data = []
        for idx, h in enumerate(sorted(hsn_map.values(), key=lambda x: x["hsn_sc"]), start=1):
            if h["hsn_sc"] == "MISSING":
                continue
            hsn_data.append({"num": idx, **h})

        inums = sorted(s["invoice_number"] for s in sales if s.get("invoice_number"))
        doc_issue = {}
        if inums:
            doc_issue = {
                "doc_det": [
                    {
                        "doc_num": 1,
                        "docs": [
                            {
                                "num": 1,
                                "from": inums[0],
                                "to": inums[-1],
                                "totnum": len(inums),
                                "cancel": 0,
                                "net_issue": len(inums),
                            }
                        ],
                    }
                ]
            }

        payload: Dict[str, Any] = {
            "gstin": client_gstin,
            "fp": fp,
            "gt": round2(prev_fy_turnover),
            "cur_gt": round2(cur_fy_turnover),
            "version": GSTR1_SCHEMA_VERSION_NOTE,
        }
        if b2b_json:
            payload["b2b"] = b2b_json
        if b2cs_json:
            payload["b2cs"] = b2cs_json
        if hsn_data:
            payload["hsn"] = {"data": hsn_data}
        if doc_issue:
            payload["doc_issue"] = doc_issue

        out_dir = self._client_gst_dir(client, rp)
        json_path = out_dir / f"{cid}_{rp}_GSTR1_UPLOAD.json"
        json_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

        # Write Human-Review Excel Draft
        xlsx_path = out_dir / f"{cid}_{rp}_GSTR1_DRAFT.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "SUMMARY"
        ws["A1"] = f"GSTR-1 DRAFT SUMMARY — {cname} ({client_gstin or 'GSTIN MISSING'}) — {rp}"
        ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B4F72")
        ws["A2"] = "DRAFT ONLY — Validate in official GST Offline Tool (gst.gov.in) and obtain CA approval before upload/filing."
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

        b2b_recs = [s for s in sales if (s.get("party_gstin") or "").strip() and s.get("doc_subtype") == "INVOICE"]
        b2cs_recs = [s for s in sales if not (s.get("party_gstin") or "").strip() and s.get("doc_subtype") == "INVOICE" and s not in b2cl_rows]
        ws.append(["B2B Invoices (Table 4)", *_sum_recs(b2b_recs)])
        ws.append(["B2CL Invoices (Table 5)", *_sum_recs(b2cl_rows)])
        ws.append(["B2CS Supplies (Table 7)", *_sum_recs(b2cs_recs)])
        ws.append(["Credit/Debit Notes (Table 9B)", *_sum_recs(cdnr_rows)])
        ws.append(["Exports (Table 6A)", *_sum_recs(exp_rows)])
        ws.append(["TOTAL OUTWARD", *_sum_recs(sales)])
        _autosize(ws, 7)

        # B2B sheet
        b2b_ws = wb.create_sheet("B2B")
        b2b_headers = ["Customer GSTIN", "Customer Name", "Invoice No", "Invoice Date", "POS", "Reverse Charge", "Rate %", "Taxable Value", "IGST", "CGST", "SGST", "Cess", "Invoice Total"]
        b2b_ws.append(b2b_headers)
        _header_style(b2b_ws, 1, len(b2b_headers))
        for s in b2b_recs:
            b2b_ws.append([s["party_gstin"], s["party_name"], s["invoice_number"], s["invoice_date"], s["place_of_supply"], s["reverse_charge"], s["tax_rate"], s["taxable_value"], s["igst"], s["cgst"], s["sgst"], s["cess"], s["invoice_total"]])
        _autosize(b2b_ws, len(b2b_headers))

        # B2CS sheet
        b2cs_ws = wb.create_sheet("B2CS")
        b2cs_headers = ["Supply Type", "POS", "Type", "Rate %", "Taxable Value", "IGST", "CGST", "SGST", "Cess"]
        b2cs_ws.append(b2cs_headers)
        _header_style(b2cs_ws, 1, len(b2cs_headers))
        for row in b2cs_json:
            b2cs_ws.append([row["sply_ty"], row["pos"], row["typ"], row["rt"], row["txval"], row["iamt"], row["camt"], row["samt"], row["csamt"]])
        _autosize(b2cs_ws, len(b2cs_headers))

        # HSN sheet
        hsn_ws = wb.create_sheet("HSN_SAC")
        hsn_headers = ["HSN/SAC", "UQC", "Qty", "Total Value", "Taxable Value", "IGST", "CGST", "SGST", "Cess"]
        hsn_ws.append(hsn_headers)
        _header_style(hsn_ws, 1, len(hsn_headers))
        for h in hsn_map.values():
            hsn_ws.append([h["hsn_sc"], h["uqc"], h["qty"], h["val"], h["txval"], h["iamt"], h["camt"], h["samt"], h["csamt"]])
        _autosize(hsn_ws, len(hsn_headers))

        wb.save(xlsx_path)

        self.db.upsert_gst_return_status({
            "client_id": cid,
            "financial_year": fy,
            "return_period": rp,
            "return_type": "GSTR1",
            "prep_status": "Draft Prepared",
            "recon_status": "N/A",
            "approval_status": "Pending Approval",
            "portal_upload_status": "Not Uploaded",
            "filing_status": "Not Filed",
            "output_file": str(xlsx_path),
            "json_file": str(json_path),
            "notes": f"{len(sales)} outward invoice(s) drafted. Requires GST Offline Tool validation & CA approval.",
        })

        return {"excel_path": str(xlsx_path), "json_path": str(json_path), "record_count": len(sales), "payload": payload}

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

        # Table 3.1 Outward supplies
        out_taxable = [s for s in sales if s.get("doc_subtype") != "EXPORT" and (s.get("tax_rate") or 0) > 0]
        out_zero = [s for s in sales if s.get("doc_subtype") == "EXPORT"]
        out_nil = [s for s in sales if s.get("doc_subtype") != "EXPORT" and (s.get("tax_rate") or 0) == 0 and (s.get("cgst") or 0) + (s.get("sgst") or 0) + (s.get("igst") or 0) == 0]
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
        # Check GSTR-2B matched records if 2B was imported
        gstr2b_rows = self.db.get_gstr2b_records(cid, rp)
        gstr2b_keys = {
            (r["supplier_gstin"].upper(), r["invoice_number"].upper())
            for r in gstr2b_rows
            if r.get("itc_availability") == "Yes"
        }

        eligible_itc = []
        ineligible_itc = []
        uncertain_itc = []
        for r in itc_recs:
            st = (r.get("itc_status") or "").lower()
            if "ineligible" in st:
                ineligible_itc.append(r)
            elif gstr2b_rows:
                key = ((r.get("party_gstin") or "").upper(), (r.get("invoice_number") or "").upper())
                if key in gstr2b_keys:
                    eligible_itc.append(r)
                else:
                    uncertain_itc.append(r)
            else:
                # Without GSTR-2B confirmation, keep ITC in UNCERTAIN bucket for CA approval!
                uncertain_itc.append(r)

        t4_elig = sums(eligible_itc)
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
