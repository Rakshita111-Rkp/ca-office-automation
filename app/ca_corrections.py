"""CA Correction Workflow: export records needing review to Excel, validate & import CA edits with full audit trail.

Guarantees:
- Strictly scoped by client_id (rejects any row belonging to another client).
- Never modifies or overwrites original source documents in 02_CLIENT_DOCUMENTS.
- Validates every correction before saving (GSTIN checksum, DD-MM-YYYY date, numeric amounts, math check, valid POS).
- Records old_value, new_value, corrected_by, and corrected_at in ca_correction_audit + AuditLogger.
- Bad rows produce clear errors without stopping the batch.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .audit_backup import AuditLogger
from .config import AppPaths
from .database import Database, utc_now_iso
from .folder_manager import sanitize_folder_name
from .gst_utils import (
    STATE_CODES,
    format_pos,
    parse_amount,
    resolve_pos_code,
    round2,
    to_ddmmyyyy,
    validate_gstin,
)

EDITABLE_COLUMNS = [
    ("record_id", "Record ID (DO NOT EDIT)", False),
    ("client_id", "Client ID (DO NOT EDIT)", False),
    ("document_name", "Source Document (Read-Only)", False),
    ("record_type", "Type", False),
    ("doc_subtype", "Subtype", False),
    ("invoice_number", "Invoice / Note No", True),
    ("invoice_date", "Invoice Date (DD-MM-YYYY)", True),
    ("orig_inv_no", "Orig Inv No (CDNR)", True),
    ("orig_inv_date", "Orig Inv Date (CDNR)", True),
    ("party_gstin", "Party GSTIN", True),
    ("place_of_supply", "Place of Supply", True),
    ("hsn_sac", "HSN/SAC", True),
    ("uqc", "UQC", True),
    ("qty", "Quantity", True),
    ("sbpcode", "Port Code (EXP)", True),
    ("sbnum", "Shipping Bill No (EXP)", True),
    ("sbdt", "Shipping Bill Date (EXP)", True),
    ("tax_rate", "Tax Rate %", True),
    ("taxable_value", "Taxable Value", True),
    ("cgst", "CGST", True),
    ("sgst", "SGST", True),
    ("igst", "IGST", True),
    ("cess", "Cess", True),
    ("invoice_total", "Invoice Total", True),
    ("itc_status", "ITC Status", True),
    ("notes", "Notes / Reason", True),
]

_NUMERIC_FIELDS = {"qty", "tax_rate", "taxable_value", "cgst", "sgst", "igst", "cess", "invoice_total"}
_DATE_FIELDS = {"invoice_date", "orig_inv_date", "sbdt"}


class CACorrectionWorkflow:
    """Export/import Excel correction sheets with strict validation and immutable field-level audit trail."""

    def __init__(self, paths: AppPaths, db: Database, audit: AuditLogger) -> None:
        self.paths = paths
        self.db = db
        self.audit = audit

    def export_corrections_sheet(
        self, client: Dict[str, Any], return_period: str, include_all: bool = False
    ) -> Path:
        """Export extracted records (default: those needing review / missing fields) for ONE client+period."""
        cid = client["client_id"]
        cname = client["client_name"]
        rp = return_period.upper()
        records = self.db.get_extracted_records(cid, rp)

        def _needs_ca_input(r: Dict[str, Any]) -> bool:
            if include_all:
                return True
            sub = (r.get("doc_subtype") or "").upper()
            if not r.get("invoice_number") or not r.get("invoice_date") or r.get("taxable_value") is None:
                return True
            if r.get("record_type") == "SALES" and not r.get("hsn_sac"):
                return True
            if r.get("record_type") == "SALES" and r.get("hsn_sac") and not str(r.get("hsn_sac")).startswith("99") and not r.get("uqc"):
                return True
            if sub in ("CREDIT_NOTE", "DEBIT_NOTE") and (not r.get("orig_inv_no") or not r.get("orig_inv_date")):
                return True
            if sub == "EXPORT" and (not r.get("sbpcode") or not r.get("sbnum") or not r.get("sbdt")):
                return True
            if "review" in (r.get("itc_status") or "").lower() or "ineligible" in (r.get("itc_status") or "").lower():
                return True
            if (r.get("extraction_confidence") or "").upper() != "HIGH":
                return True
            return False

        selected = [r for r in records if _needs_ca_input(r)]

        safe_id = sanitize_folder_name(cid, 20).upper()
        safe_name = sanitize_folder_name(cname, 40)
        out_dir = self.paths.processed_data_dir / f"{safe_id}_{safe_name}" / rp
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / f"{cid}_{rp}_CA_CORRECTIONS.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CORRECTIONS"
        headers = [hdr for _k, hdr, _e in EDITABLE_COLUMNS]
        ws.append(headers)
        ro_fill = PatternFill("solid", fgColor="E5E9F0")
        ed_fill = PatternFill("solid", fgColor="1B4F72")
        for ci, (_k, _h, editable) in enumerate(EDITABLE_COLUMNS, start=1):
            c = ws.cell(row=1, column=ci)
            c.fill = ed_fill if editable else ro_fill
            c.font = Font(bold=True, color="FFFFFF" if editable else "1F2937")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for r in selected:
            row_vals = []
            for key, _h, _e in EDITABLE_COLUMNS:
                if key == "record_id":
                    row_vals.append(r["id"])
                else:
                    val = r.get(key, "")
                    row_vals.append("" if val is None else val)
            ws.append(row_vals)

        for ci in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(ci)].width = max(14, min(28, len(headers[ci - 1]) + 4))
        ws.freeze_panes = "D2"
        wb.save(out_path)
        return out_path

    def import_corrections_sheet(
        self, client: Dict[str, Any], excel_path: Path | str, corrected_by: str
    ) -> Dict[str, Any]:
        """Validate & apply CA corrections strictly to client's records with full field-level audit trail.

        Bad rows/files produce clear errors and never crash or partially corrupt valid rows.
        """
        p = Path(excel_path)
        if not p.exists():
            return {"updated_records": 0, "fields_changed": 0, "errors": [f"Correction file not found: {p}"]}
        try:
            wb = openpyxl.load_workbook(str(p), data_only=True)
        except Exception as exc:
            return {"updated_records": 0, "fields_changed": 0, "errors": [f"Unreadable Excel file '{p.name}': {exc}"]}

        ws = wb["CORRECTIONS"] if "CORRECTIONS" in wb.sheetnames else wb.active
        hdr_map = {str(c.value or "").strip(): ci for ci, c in enumerate(ws[1])}
        key_by_header = {hdr: key for key, hdr, _e in EDITABLE_COLUMNS}
        idx_to_key = {ci: key_by_header[h] for h, ci in hdr_map.items() if h in key_by_header}
        if "record_id" not in idx_to_key.values() or "client_id" not in idx_to_key.values():
            wb.close()
            return {"updated_records": 0, "fields_changed": 0, "errors": ["Missing required Record ID / Client ID columns."]}

        cid = client["client_id"]
        editable_keys = {k for k, _h, e in EDITABLE_COLUMNS if e}
        updated_records = 0
        fields_changed = 0
        errors: List[str] = []
        now = utc_now_iso()

        with self.db.connect() as conn:
            for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                if not any(v is not None and str(v).strip() != "" for v in row):
                    continue
                raw_data = {key: (row[ci] if ci < len(row) else None) for ci, key in idx_to_key.items()}
                row_cid = str(raw_data.get("client_id") or "").strip().upper()
                if row_cid != cid.upper():
                    errors.append(f"Row {row_idx}: Client mismatch ('{row_cid}' != '{cid}') — rejected to protect client separation.")
                    continue
                try:
                    rec_id = int(raw_data.get("record_id"))
                except Exception:
                    errors.append(f"Row {row_idx}: Invalid Record ID '{raw_data.get('record_id')}'.")
                    continue

                cur = conn.execute(
                    "SELECT * FROM extracted_records WHERE id = ? AND client_id = ?",
                    (rec_id, cid),
                ).fetchone()
                if not cur:
                    errors.append(f"Row {row_idx}: Record ID {rec_id} not found for client {cid}.")
                    continue
                cur_dict = dict(cur)

                # Validate editable values before updating this row
                row_errors: List[str] = []
                updates: Dict[str, Any] = {}
                for k in editable_keys:
                    if k not in raw_data:
                        continue
                    v = raw_data[k]
                    if k in _NUMERIC_FIELDS:
                        if v is None or str(v).strip() == "":
                            new_val = None
                        else:
                            parsed = parse_amount(v)
                            if parsed is None:
                                row_errors.append(f"Row {row_idx}: Invalid numeric value '{v}' in '{k}'.")
                                continue
                            if parsed < 0:
                                row_errors.append(f"Row {row_idx}: Negative value '{parsed}' not allowed in '{k}'.")
                                continue
                            new_val = parsed
                    elif k in _DATE_FIELDS:
                        s = "" if v is None else str(v).strip()
                        if s:
                            norm_d = to_ddmmyyyy(s[:10])
                            if len(norm_d) != 10 or norm_d[2] != "-" or norm_d[5] != "-":
                                row_errors.append(f"Row {row_idx}: Invalid date '{s}' in '{k}' (use DD-MM-YYYY).")
                                continue
                            new_val = norm_d
                        else:
                            new_val = ""
                    elif k == "party_gstin":
                        s = "" if v is None else str(v).strip().upper()
                        if s:
                            ok_g, msg_g = validate_gstin(s)
                            if not ok_g:
                                row_errors.append(f"Row {row_idx}: {msg_g}")
                                continue
                        new_val = s
                    elif k == "place_of_supply":
                        s = "" if v is None else str(v).strip()
                        if s:
                            if s.startswith("96"):
                                new_val = "96-Foreign"
                            else:
                                code = resolve_pos_code(s)
                                if code and code in STATE_CODES:
                                    new_val = format_pos(code)
                                else:
                                    row_errors.append(f"Row {row_idx}: Unrecognized Place of Supply '{s}'.")
                                    continue
                        else:
                            new_val = ""
                    else:
                        new_val = "" if v is None else str(v).strip()

                    old_val = cur_dict.get(k)
                    if k in _NUMERIC_FIELDS:
                        old_cmp = None if old_val is None else round2(old_val)
                        changed = old_cmp != new_val
                    else:
                        changed = ("" if old_val is None else str(old_val).strip()) != new_val
                    if changed:
                        updates[k] = new_val

                # Row-level arithmetic sanity check if both taxable & total present
                chk_tx = updates.get("taxable_value", cur_dict.get("taxable_value"))
                chk_tot = updates.get("invoice_total", cur_dict.get("invoice_total"))
                if chk_tx is not None and chk_tot is not None:
                    tax_sum = round2(
                        (updates.get("cgst", cur_dict.get("cgst")) or 0)
                        + (updates.get("sgst", cur_dict.get("sgst")) or 0)
                        + (updates.get("igst", cur_dict.get("igst")) or 0)
                        + (updates.get("cess", cur_dict.get("cess")) or 0)
                    )
                    if abs(round2(chk_tot) - round2(chk_tx + tax_sum)) > 1.0:
                        row_errors.append(
                            f"Row {row_idx}: Arithmetic mismatch (Taxable {chk_tx} + Tax {tax_sum} != Total {chk_tot})."
                        )

                if row_errors:
                    errors.extend(row_errors)
                    continue
                if not updates:
                    continue

                set_clause = ", ".join(f"{k} = ?" for k in updates.keys())
                conn.execute(
                    f"UPDATE extracted_records SET {set_clause} WHERE id = ? AND client_id = ?",
                    (*updates.values(), rec_id, cid),
                )
                for k, new_val in updates.items():
                    old_val = cur_dict.get(k)
                    conn.execute(
                        """
                        INSERT INTO ca_correction_audit (
                            client_id, extracted_record_id, field_name, old_value,
                            new_value, corrected_by, corrected_at, source_excel, notes
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            cid, rec_id, k, "" if old_val is None else str(old_val),
                            "" if new_val is None else str(new_val), corrected_by, now, p.name,
                            "Imported via CA Correction Excel",
                        ),
                    )
                    fields_changed += 1
                updated_records += 1

        wb.close()
        self.audit.record(
            event_type="CA_CORRECTIONS_IMPORTED",
            status="success" if not errors else "partial",
            client_id=cid,
            filename=p.name,
            details=f"By={corrected_by} | RecordsUpdated={updated_records} | FieldsChanged={fields_changed} | Errors={len(errors)}",
        )
        return {
            "updated_records": updated_records,
            "fields_changed": fields_changed,
            "errors": errors,
        }

    def get_correction_history(self, client_id: str) -> List[Dict[str, Any]]:
        with self.db.connect() as conn:
            return [
                dict(r) for r in conn.execute(
                    "SELECT * FROM ca_correction_audit WHERE client_id = ? ORDER BY id DESC",
                    (client_id,),
                ).fetchall()
            ]
