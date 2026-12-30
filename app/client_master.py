"""CLIENT_MASTER.xlsx management and synchronization with SQLite."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import AppPaths, CLIENT_MASTER_COLUMNS
from .database import Database
from .folder_manager import FolderManager, format_mmmyy
from datetime import datetime

# Clearly dummy sample clients for initial setup and testing
DUMMY_CLIENTS: List[Dict[str, str]] = [
    {
        "Client ID": "CL001",
        "Client Name": "Sharma Traders Pvt Ltd",
        "GSTIN": "27AABCS1234F1Z5",
        "Email Address": "accounts@sharmatraders.example.com",
        "WhatsApp Number": "+91-9000000001",
        "Google Drive Folder Link": "https://drive.google.com/drive/folders/DUMMY_FOLDER_ID_SHARMA_001",
        "Tally Company Name": "Sharma Traders Pvt Ltd (2026-27)",
        "Status": "Active",
    },
    {
        "Client ID": "CL002",
        "Client Name": "Patel Electronics LLP",
        "GSTIN": "24AADFP5678K1Z2",
        "Email Address": "billing@patelelectronics.example.com",
        "WhatsApp Number": "+91-9000000002",
        "Google Drive Folder Link": "https://drive.google.com/drive/folders/DUMMY_FOLDER_ID_PATEL_002",
        "Tally Company Name": "Patel Electronics LLP",
        "Status": "Active",
    },
    {
        "Client ID": "CL003",
        "Client Name": "Mehta Consulting Services",
        "GSTIN": "07AAECM9012M1Z8",
        "Email Address": "finance@mehtaconsulting.example.com",
        "WhatsApp Number": "+91-9000000003",
        "Google Drive Folder Link": "https://drive.google.com/drive/folders/DUMMY_FOLDER_ID_MEHTA_003",
        "Tally Company Name": "Mehta Consulting Services",
        "Status": "Active",
    },
]

_DRIVE_FOLDER_ID_PATTERNS = [
    re.compile(r"/folders/([a-zA-Z0-9_-]{10,})"),
    re.compile(r"[?&]id=([a-zA-Z0-9_-]{10,})"),
]


def extract_drive_folder_id(link_or_id: str) -> str:
    """Extract Google Drive folder ID from a Drive share URL or raw ID."""
    text = (link_or_id or "").strip()
    if not text:
        return ""
    for pat in _DRIVE_FOLDER_ID_PATTERNS:
        m = pat.search(text)
        if m:
            return m.group(1)
    # Plain folder ID without URL
    if "/" not in text and " " not in text and len(text) >= 10:
        return text
    return ""


def normalize_emails(raw_email_field: str) -> List[str]:
    """Support one or multiple comma/semicolon-separated emails per client."""
    if not raw_email_field:
        return []
    parts = re.split(r"[,;\n]+", str(raw_email_field))
    return [p.strip().lower() for p in parts if "@" in p and p.strip()]


def _style_client_master_sheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, col_name in enumerate(CLIENT_MASTER_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws.row_dimensions[1].height = 28

    col_widths = [12, 30, 20, 34, 18, 50, 30, 12]
    for col_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for row_idx in range(2, ws.max_row + 1):
        row_fill = PatternFill(
            start_color="F6F8FA" if row_idx % 2 == 0 else "FFFFFF",
            end_color="F6F8FA" if row_idx % 2 == 0 else "FFFFFF",
            fill_type="solid",
        )
        for col_idx in range(1, len(CLIENT_MASTER_COLUMNS) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = body_font
            c.fill = row_fill
            c.border = border
            c.alignment = Alignment(
                horizontal="center" if col_idx in (1, 3, 8) else "left",
                vertical="center",
                wrap_text=True,
            )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(CLIENT_MASTER_COLUMNS))}{max(1, ws.max_row)}"


class ClientMasterManager:
    """Manages CLIENT_MASTER.xlsx, keeps SQLite in sync, and prepares client folders."""

    def __init__(self, paths: AppPaths, db: Database, folder_mgr: FolderManager) -> None:
        self.paths = paths
        self.db = db
        self.folder_mgr = folder_mgr

    def ensure_client_master_exists(self, create_initial_folders: bool = True) -> Path:
        """Create CLIENT_MASTER.xlsx with 3 dummy clients if it doesn't exist yet."""
        self.folder_mgr.ensure_base_structure()
        excel_path = self.paths.client_master_file
        if not excel_path.exists():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "CLIENT_MASTER"
            ws.append(CLIENT_MASTER_COLUMNS)
            for row_data in DUMMY_CLIENTS:
                ws.append([row_data[c] for c in CLIENT_MASTER_COLUMNS])
            _style_client_master_sheet(ws)

            # Helpful Instructions tab for non-technical users
            guide = wb.create_sheet(title="INSTRUCTIONS")
            guide_rows = [
                ["CA OFFICE AUTOMATION — CLIENT MASTER GUIDE"],
                [""],
                ["How to add your real 20+ clients:"],
                ["1. Go to the 'CLIENT_MASTER' sheet."],
                ["2. Edit or replace the 3 sample rows (CL001–CL003), or add new rows below them."],
                ["3. Client ID must be unique (e.g., CL001, CL002, ... CL020)."],
                ["4. Email Address: Put the email address(es) the client sends documents from. Separate multiple emails with commas."],
                ["5. Google Drive Folder Link: Paste the full shared folder URL from Google Drive (or leave blank if only Gmail is used)."],
                ["6. GSTIN: Optional but strongly recommended — helps distinguish Sales vs Purchase invoices accurately."],
                ["7. Status: Use 'Active' or 'Inactive'. Inactive clients are skipped during sync."],
                ["8. Save this Excel file, then click 'Refresh Clients' or 'Sync Now' in the desktop app."],
                [""],
                ["Note: This application does NOT modify TallyPrime or file GST returns."],
            ]
            for r in guide_rows:
                guide.append(r)
            guide["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
            guide.column_dimensions["A"].width = 110

            wb.save(excel_path)

        # Sync into SQLite and ensure folders exist
        self.sync_excel_to_db(create_folders=create_initial_folders)
        return excel_path

    def sync_excel_to_db(self, create_folders: bool = True) -> Tuple[int, List[str]]:
        """Read CLIENT_MASTER.xlsx, upsert clients into SQLite, and create client folders.

        Returns (loaded_count, warnings).
        """
        excel_path = self.paths.client_master_file
        if not excel_path.exists():
            return 0, [f"CLIENT_MASTER.xlsx not found at {excel_path}"]

        wb = openpyxl.load_workbook(excel_path, data_only=True)
        ws = wb["CLIENT_MASTER"] if "CLIENT_MASTER" in wb.sheetnames else wb.active

        headers = [str(c.value or "").strip() for c in ws[1]]
        col_map = {h.lower(): idx for idx, h in enumerate(headers)}

        required_lower = ["client id", "client name"]
        for req in required_lower:
            if req not in col_map:
                raise ValueError(
                    f"CLIENT_MASTER.xlsx is missing required column '{req.title()}'. "
                    f"Expected columns: {', '.join(CLIENT_MASTER_COLUMNS)}"
                )

        def get_cell(row_vals: tuple, col_name: str) -> str:
            idx = col_map.get(col_name.lower())
            if idx is None or idx >= len(row_vals):
                return ""
            v = row_vals[idx]
            return str(v).strip() if v is not None else ""

        warnings: List[str] = []
        seen_ids: set[str] = set()
        loaded = 0
        current_month = format_mmmyy(datetime.now())

        for row_idx, row_vals in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not any(v is not None and str(v).strip() for v in row_vals):
                continue
            cid = get_cell(row_vals, "Client ID").upper()
            cname = get_cell(row_vals, "Client Name")
            if not cid or not cname:
                warnings.append(f"Row {row_idx}: skipped because Client ID or Client Name is blank.")
                continue
            if cid in seen_ids:
                warnings.append(f"Row {row_idx}: duplicate Client ID '{cid}' — later row overwrites earlier.")
            seen_ids.add(cid)

            drive_link = get_cell(row_vals, "Google Drive Folder Link")
            drive_folder_id = extract_drive_folder_id(drive_link)
            status = get_cell(row_vals, "Status") or "Active"
            gstin = get_cell(row_vals, "GSTIN").upper()
            emails = get_cell(row_vals, "Email Address")

            folder_path = ""
            if create_folders:
                client_dir = self.folder_mgr.ensure_client_folder(cid, cname)
                # Ensure current month folder scaffold exists for active clients
                if status.lower() == "active":
                    self.folder_mgr.ensure_month_structure(cid, cname, current_month)
                folder_path = str(client_dir)
            else:
                folder_path = str(
                    self.paths.client_documents_dir
                    / self.folder_mgr.get_client_folder_name(cid, cname)
                )

            self.db.upsert_client(
                {
                    "client_id": cid,
                    "client_name": cname,
                    "gstin": gstin,
                    "email_address": emails,
                    "whatsapp_number": get_cell(row_vals, "WhatsApp Number"),
                    "drive_folder_link": drive_link,
                    "drive_folder_id": drive_folder_id,
                    "tally_company_name": get_cell(row_vals, "Tally Company Name"),
                    "status": status,
                    "folder_path": folder_path,
                }
            )
            loaded += 1

        wb.close()
        return loaded, warnings

    def export_db_to_excel(self) -> Path:
        """Write current SQLite clients back to CLIENT_MASTER.xlsx cleanly."""
        self.folder_mgr.ensure_base_structure()
        excel_path = self.paths.client_master_file
        clients = self.db.get_clients(active_only=False)

        # Preserve INSTRUCTIONS sheet if workbook exists
        instructions_rows: List[List[Any]] = []
        if excel_path.exists():
            try:
                old_wb = openpyxl.load_workbook(excel_path, data_only=True)
                if "INSTRUCTIONS" in old_wb.sheetnames:
                    for r in old_wb["INSTRUCTIONS"].iter_rows(values_only=True):
                        instructions_rows.append(list(r))
                old_wb.close()
            except Exception:
                pass

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CLIENT_MASTER"
        ws.append(CLIENT_MASTER_COLUMNS)
        for c in clients:
            ws.append(
                [
                    c.get("client_id", ""),
                    c.get("client_name", ""),
                    c.get("gstin", ""),
                    c.get("email_address", ""),
                    c.get("whatsapp_number", ""),
                    c.get("drive_folder_link", ""),
                    c.get("tally_company_name", ""),
                    c.get("status", "Active"),
                ]
            )
        _style_client_master_sheet(ws)

        if instructions_rows:
            guide = wb.create_sheet(title="INSTRUCTIONS")
            for r in instructions_rows:
                guide.append(r)
            if guide["A1"].value:
                guide["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
            guide.column_dimensions["A"].width = 110

        wb.save(excel_path)
        return excel_path

    def add_or_update_client(self, client_data: Dict[str, str]) -> Path:
        """Add or update a single client in SQLite, create its folder, and update Excel."""
        cid = (client_data.get("client_id") or "").strip().upper()
        cname = (client_data.get("client_name") or "").strip()
        if not cid or not cname:
            raise ValueError("Client ID and Client Name are required.")

        drive_link = (client_data.get("drive_folder_link") or "").strip()
        drive_folder_id = extract_drive_folder_id(drive_link)
        status = (client_data.get("status") or "Active").strip()

        client_dir = self.folder_mgr.ensure_client_folder(cid, cname)
        if status.lower() == "active":
            self.folder_mgr.ensure_month_structure(cid, cname, format_mmmyy(datetime.now()))

        self.db.upsert_client(
            {
                "client_id": cid,
                "client_name": cname,
                "gstin": (client_data.get("gstin") or "").strip().upper(),
                "email_address": (client_data.get("email_address") or "").strip(),
                "whatsapp_number": (client_data.get("whatsapp_number") or "").strip(),
                "drive_folder_link": drive_link,
                "drive_folder_id": drive_folder_id,
                "tally_company_name": (client_data.get("tally_company_name") or "").strip(),
                "status": status,
                "folder_path": str(client_dir),
            }
        )
        self.export_db_to_excel()
        return client_dir

    def remove_client(self, client_id: str) -> None:
        """Remove a client from the master list (NEVER deletes client documents!)."""
        self.db.delete_client(client_id.strip().upper())
        self.export_db_to_excel()
