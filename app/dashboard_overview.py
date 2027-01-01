"""Block 1: Per-client, per-month dashboard overview + expected-documents checklist."""

from __future__ import annotations

from typing import Any, Dict, List

from .database import Database, utc_now_iso

DEFAULT_EXPECTED_CHECKLIST: List[tuple[str, str]] = [
    ("01_SALES", "Sales Invoices"),
    ("02_PURCHASE", "Purchase Invoices"),
    ("03_EXPENSES", "Expense Bills"),
    ("04_FIXED_ASSETS", "Fixed Asset Invoices"),
    ("05_BANK_STATEMENTS", "Bank Statement"),
    ("06_GST_DOCUMENTS", "GSTR-2B / GST Docs"),
]
_DEFAULT_REQUIRED_CODES = {"01_SALES", "02_PURCHASE", "05_BANK_STATEMENTS", "06_GST_DOCUMENTS"}


class DashboardOverviewService:
    """Computes per-client monthly status rows sorted with clients needing attention first."""

    def __init__(self, db: Database) -> None:
        self.db = db

    def get_expected_checklist(self, client_id: str) -> List[Dict[str, Any]]:
        with self.db.connect() as conn:
            rows = conn.execute(
                "SELECT category_code, label, expected_monthly FROM expected_documents WHERE client_id = ? ORDER BY category_code",
                (client_id,),
            ).fetchall()
        if rows:
            return [dict(r) for r in rows]
        return [
            {"category_code": code, "label": label, "expected_monthly": 1 if code in _DEFAULT_REQUIRED_CODES else 0}
            for code, label in DEFAULT_EXPECTED_CHECKLIST
        ]

    def save_expected_checklist(self, client_id: str, required_codes: set[str]) -> None:
        now = utc_now_iso()
        with self.db.connect() as conn:
            for code, label in DEFAULT_EXPECTED_CHECKLIST:
                flag = 1 if code in required_codes else 0
                conn.execute(
                    """
                    INSERT INTO expected_documents (client_id, category_code, label, expected_monthly, updated_at)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(client_id, category_code) DO UPDATE SET
                        expected_monthly=excluded.expected_monthly,
                        label=excluded.label,
                        updated_at=excluded.updated_at
                    """,
                    (client_id, code, label, flag, now),
                )

    def build_monthly_overview(self, return_period: str) -> List[Dict[str, Any]]:
        """Return one summary row per active client for return_period, attention-needed first."""
        rp = (return_period or "").upper().strip()
        clients = self.db.get_clients(active_only=True)
        rows: List[Dict[str, Any]] = []

        with self.db.connect() as conn:
            for c in clients:
                cid = c["client_id"]
                cname = c["client_name"]

                docs_received = conn.execute(
                    "SELECT COUNT(*) FROM documents WHERE client_id = ? AND UPPER(detected_month) = ?",
                    (cid, rp),
                ).fetchone()[0]
                present_cats = {
                    r[0] for r in conn.execute(
                        "SELECT DISTINCT detected_category FROM documents WHERE client_id = ? AND UPPER(detected_month) = ?",
                        (cid, rp),
                    ).fetchall()
                }
                checklist = self.get_expected_checklist(cid)
                missing_labels = [
                    it["label"] for it in checklist
                    if it["expected_monthly"] == 1 and it["category_code"] not in present_cats
                ]

                processed = conn.execute(
                    "SELECT COUNT(*) FROM extracted_records WHERE client_id = ? AND UPPER(return_period) = ?",
                    (cid, rp),
                ).fetchone()[0]
                gst_errs = conn.execute(
                    "SELECT COUNT(*) FROM gst_validation_issues WHERE client_id = ? AND UPPER(return_period) = ? AND approval_status = 'Pending CA Review'",
                    (cid, rp),
                ).fetchone()[0]
                doc_errs = conn.execute(
                    "SELECT COUNT(*) FROM documents WHERE client_id = ? AND UPPER(detected_month) = ? AND needs_review = 1",
                    (cid, rp),
                ).fetchone()[0]

                # Return statuses
                rst = {
                    r["return_type"]: dict(r)
                    for r in conn.execute(
                        "SELECT * FROM gst_return_status WHERE client_id = ? AND UPPER(return_period) = ?",
                        (cid, rp),
                    ).fetchall()
                }
                g1 = rst.get("GSTR1", {})
                g3 = rst.get("GSTR3B", {})
                r2b = rst.get("GSTR2B_RECON", {})

                gst_status = f"G1:{g1.get('filing_status', g1.get('prep_status', '-'))} / G3B:{g3.get('filing_status', g3.get('prep_status', '-'))}"
                recon_2b_status = r2b.get("recon_status", "Pending")

                # Tally import status
                tv_rows = conn.execute(
                    "SELECT import_status, approval_status FROM tally_vouchers WHERE client_id = ? AND UPPER(return_period) = ?",
                    (cid, rp),
                ).fetchall()
                tv_imported = sum(1 for r in tv_rows if r[0] == "Imported")
                tv_failed = sum(1 for r in tv_rows if r[0] == "Failed")
                tv_pending_ap = sum(1 for r in tv_rows if r[1] == "Pending Approval" and r[0] != "Imported")
                if not tv_rows:
                    tally_status = "No Vouchers"
                elif tv_failed > 0:
                    tally_status = f"{tv_failed} Failed / {tv_imported} OK"
                elif tv_imported == len(tv_rows):
                    tally_status = f"All Imported ({tv_imported})"
                else:
                    tally_status = f"{tv_imported}/{len(tv_rows)} Imported"

                # Bank recon status
                bst = conn.execute(
                    "SELECT recon_status FROM bank_statements WHERE client_id = ? AND UPPER(return_period) = ? ORDER BY id DESC LIMIT 1",
                    (cid, rp),
                ).fetchone()
                bank_status = bst[0] if bst else "Not Imported"

                gst_pending_ap = sum(
                    1 for rt in ("GSTR1", "GSTR3B")
                    if rst.get(rt, {}).get("prep_status") and rst.get(rt, {}).get("approval_status") == "Pending Approval"
                )
                pending_approvals = gst_pending_ap + tv_pending_ap
                errors_total = gst_errs + doc_errs + tv_failed

                done_items = []
                if docs_received > 0 and not missing_labels:
                    done_items.append("Docs")
                if g1.get("filing_status") == "Filed - Confirmed":
                    done_items.append("GSTR-1")
                if g3.get("filing_status") == "Filed - Confirmed":
                    done_items.append("GSTR-3B")
                if recon_2b_status == "Matched":
                    done_items.append("2B")
                if tv_rows and tv_imported == len(tv_rows):
                    done_items.append("Tally")
                if bank_status == "Reconciled":
                    done_items.append("Bank")
                completed_text = ", ".join(done_items) if done_items else "-"

                attention_score = (errors_total * 10) + (len(missing_labels) * 3) + (pending_approvals * 2)
                rows.append({
                    "client_id": cid,
                    "client_name": cname,
                    "docs_received": docs_received,
                    "missing": ", ".join(missing_labels) if missing_labels else "None",
                    "missing_count": len(missing_labels),
                    "processed": processed,
                    "gst_status": gst_status,
                    "recon_2b_status": recon_2b_status,
                    "tally_status": tally_status,
                    "bank_status": bank_status,
                    "errors": errors_total,
                    "pending_approvals": pending_approvals,
                    "completed": completed_text,
                    "attention_score": attention_score,
                })

        rows.sort(key=lambda r: (-r["attention_score"], r["client_id"]))
        return rows
