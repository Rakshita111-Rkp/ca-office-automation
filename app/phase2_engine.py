"""Phase 2 end-to-end monthly workflow orchestrator (stops strictly at Human Approval Gate)."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

from .audit_backup import AuditLogger
from .config import AppPaths
from .database import Database
from .document_extractor import AccountingDataExtractor
from .folder_manager import FolderManager, sanitize_folder_name
from .gst_portal_assistant import GSTPortalAssistant, generate_portal_checklist
from .gst_returns import GSTReturnPreparer
from .gst_utils import mmmyy_to_fy
from .gst_validator import GSTValidator
from .gstr2b_reconciler import GSTR2BReconciler


class Phase2Engine:
    """Runs Steps 4–11 of the monthly GST workflow strictly per client and return period."""

    def __init__(
        self,
        paths: AppPaths,
        db: Database,
        folder_mgr: FolderManager,
        audit: AuditLogger,
    ) -> None:
        self.paths = paths
        self.db = db
        self.folder_mgr = folder_mgr
        self.audit = audit
        self.extractor = AccountingDataExtractor(paths, db, folder_mgr)
        self.validator = GSTValidator(paths, db)
        self.reconciler = GSTR2BReconciler(paths, db)
        self.returns = GSTReturnPreparer(paths, db)
        self.portal = GSTPortalAssistant(paths, db)

    def _get_client(self, client_id: str) -> Dict[str, Any]:
        for c in self.db.get_clients(active_only=False):
            if c["client_id"].upper() == client_id.strip().upper():
                return c
        raise ValueError(f"Client '{client_id}' not found in CLIENT_MASTER.")

    def _auto_find_gstr2b_file(self, client: Dict[str, Any], return_period: str) -> Optional[Path]:
        """Look inside client's 06_GST_DOCUMENTS folder for any GSTR-2B JSON/XLSX file."""
        folder_path = client.get("folder_path")
        if not folder_path:
            return None
        gst_dir = Path(folder_path) / return_period.upper() / "06_GST_DOCUMENTS"
        if not gst_dir.exists():
            return None
        for p in gst_dir.iterdir():
            if p.is_file() and p.suffix.lower() in (".json", ".xlsx", ".xlsm"):
                if "2b" in p.name.lower() or "gstr2b" in p.name.lower():
                    return p
        return None

    def run_monthly_workflow(
        self,
        client_id: str,
        return_period: str,
        gstr2b_file: Optional[Path | str] = None,
    ) -> Dict[str, Any]:
        """Run Steps 4–11: Extract -> Validate -> Reconcile 2B -> Draft GSTR-1/3B -> Portal Checklist.

        NEVER uploads, pays tax, signs DSC/EVC, or files automatically!
        """
        client = self._get_client(client_id)
        rp = return_period.upper().strip()
        fy = mmmyy_to_fy(rp)

        # Step 4: Extract structured accounting data & export client Excel files
        ext_res = self.extractor.extract_for_client_period(client, rp)

        # Step 5 & 6: Validate extracted records & write GST_REVIEW_REPORT.xlsx
        val_res = self.validator.validate_client_period(client, rp)

        # Step 7: Reconcile purchases with GSTR-2B (if provided or found in 06_GST_DOCUMENTS)
        recon_res = None
        source_2b = Path(gstr2b_file) if gstr2b_file else self._auto_find_gstr2b_file(client, rp)
        if source_2b and source_2b.exists():
            self.reconciler.import_gstr2b_file(client, rp, source_2b)
            recon_res = self.reconciler.reconcile(client, rp)
        elif self.db.get_gstr2b_records(client_id, rp):
            recon_res = self.reconciler.reconcile(client, rp)

        # Step 8: Prepare GSTR-1 Draft (Excel + JSON) and GSTR-3B Draft (Excel)
        g1_res = self.returns.prepare_gstr1(client, rp)
        g3_res = self.returns.prepare_gstr3b(client, rp)

        # Step 10/11: Generate assisted GST Portal checklist (waits for human approval!)
        safe_id = sanitize_folder_name(client["client_id"], 20).upper()
        safe_name = sanitize_folder_name(client["client_name"], 40)
        gst_out_dir = self.paths.gst_returns_dir / f"{safe_id}_{safe_name}" / rp
        checklist_path = generate_portal_checklist(
            client=client,
            return_period=rp,
            gstr1_json_path=g1_res["json_path"],
            gstr3b_excel_path=g3_res["excel_path"],
            out_dir=gst_out_dir,
        )

        self.audit.record(
            event_type="PHASE2_WORKFLOW",
            status="draft_ready_awaiting_approval",
            client_id=client_id,
            details=(
                f"Period={rp} ({fy}) | Extracted={ext_res['counts']} | "
                f"ValidationIssues={val_res['total_issues']} (Errors={val_res['errors']}) | "
                f"2B={recon_res['recon_status'] if recon_res else 'No 2B file'} | "
                f"Awaiting CA approval."
            ),
        )

        return {
            "client_id": client_id,
            "client_name": client["client_name"],
            "financial_year": fy,
            "return_period": rp,
            "extraction": ext_res,
            "validation": val_res,
            "reconciliation": recon_res,
            "gstr1": g1_res,
            "gstr3b": g3_res,
            "checklist_path": str(checklist_path),
        }
