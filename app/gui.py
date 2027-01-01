"""Modern Windows 11 desktop interface (tkinter/ttk) for CA Office Document Automation."""

from __future__ import annotations

import os
import subprocess
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any, Callable, Dict, Optional

from .bank_processor import BankStatementProcessor
from .bank_reconciler import BankReconciler
from .ca_corrections import CACorrectionWorkflow
from .config import APP_NAME, AppPaths, AppSettings, CATEGORY_LABELS, MONTH_CATEGORY_FOLDERS, save_settings
from .dashboard_overview import DEFAULT_EXPECTED_CHECKLIST, DashboardOverviewService
from .folder_manager import compute_sha256, format_mmmyy
from .gmail_collector import CollectedItem
from .gst_utils import fy_months_mmmyy, get_default_fy_options, mmmyy_to_fy
from .pdf_reports import export_available_gst_pdfs, export_bank_recon_pdf
from .phase2_engine import Phase2Engine
from .scheduler_helper import (
    get_scheduled_task_status,
    install_scheduled_task,
    remove_scheduled_task,
)
from .sync_engine import SyncEngine, SyncSummary
from .tally_manager import LEDGER_MAPPING_KEYS, TallyManager

# Clean executive color palette
BG_APP = "#F4F6F9"
BG_CARD = "#FFFFFF"
PRIMARY = "#1B4F72"
PRIMARY_DARK = "#154360"
ACCENT = "#2E86C1"
SUCCESS = "#1E8449"
SUCCESS_BG = "#E8F6EE"
WARNING = "#B7791F"
WARNING_BG = "#FEF5E7"
DANGER = "#B03A2E"
DANGER_BG = "#FDEDEC"
TEXT_DARK = "#1F2937"
TEXT_MUTED = "#5D6D7E"
BORDER = "#D5DCE4"


def _open_path(path: Path | str) -> None:
    p = Path(path)
    if not p.exists():
        messagebox.showwarning("Not Found", f"Path does not exist yet:\n{p}")
        return
    try:
        os.startfile(str(p))  # Windows native open
    except Exception:
        subprocess.Popen(["explorer", str(p)])


def _friendly_error(exc: Exception | str) -> str:
    """Convert common technical errors into clear, plain-language guidance for CA staff."""
    msg = str(exc)
    low = msg.lower()
    if "permission denied" in low or "being used by another process" in low:
        return "The file is currently open in Excel or another app. Please close it and try again.\n\nDetails: " + msg
    if "no such file" in low or "not found" in low:
        return "A required file or folder could not be found. Check that it has not been moved or deleted.\n\nDetails: " + msg
    if "badzipfile" in low or "not a zip file" in low:
        return "This Excel file appears corrupted or is not a real .xlsx file. Re-save it in Excel and try again.\n\nDetails: " + msg
    return msg


def _fmt_iso(val: str) -> str:
    if not val or val == "Never":
        return "Never"
    try:
        dt = datetime.fromisoformat(val)
        return dt.strftime("%d %b %Y, %I:%M %p")
    except Exception:
        return val


class ClientDialog(tk.Toplevel):
    """Modal dialog for adding or editing a client."""

    def __init__(
        self,
        parent: tk.Widget,
        title: str,
        initial: Optional[Dict[str, Any]] = None,
        on_save: Optional[Callable[[Dict[str, str]], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.title(title)
        self.configure(bg=BG_CARD)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.on_save = on_save
        self.initial = initial or {}

        fields = [
            ("Client ID *", "client_id"),
            ("Client Name *", "client_name"),
            ("GSTIN", "gstin"),
            ("Email Address(es)\n(comma-separated)", "email_address"),
            ("WhatsApp Number", "whatsapp_number"),
            ("Google Drive Folder Link", "drive_folder_link"),
            ("Tally Company Name", "tally_company_name"),
        ]
        self.vars: Dict[str, tk.StringVar] = {}

        body = tk.Frame(self, bg=BG_CARD, padx=22, pady=18)
        body.pack(fill="both", expand=True)

        tk.Label(
            body,
            text=title,
            bg=BG_CARD,
            fg=PRIMARY,
            font=("Segoe UI", 13, "bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))

        for idx, (label, key) in enumerate(fields, start=1):
            tk.Label(
                body,
                text=label,
                bg=BG_CARD,
                fg=TEXT_DARK,
                font=("Segoe UI", 9, "bold"),
                justify="left",
            ).grid(row=idx, column=0, sticky="w", padx=(0, 14), pady=5)
            var = tk.StringVar(value=str(self.initial.get(key, "")))
            self.vars[key] = var
            entry = ttk.Entry(body, textvariable=var, width=46)
            if key == "client_id" and self.initial.get("client_id"):
                entry.configure(state="readonly")
            entry.grid(row=idx, column=1, sticky="ew", pady=5)

        row_status = len(fields) + 1
        tk.Label(
            body,
            text="Status",
            bg=BG_CARD,
            fg=TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
        ).grid(row=row_status, column=0, sticky="w", padx=(0, 14), pady=5)
        self.status_var = tk.StringVar(value=str(self.initial.get("status", "Active") or "Active"))
        ttk.Combobox(
            body,
            textvariable=self.status_var,
            values=["Active", "Inactive"],
            state="readonly",
            width=18,
        ).grid(row=row_status, column=1, sticky="w", pady=5)

        btns = tk.Frame(body, bg=BG_CARD)
        btns.grid(row=row_status + 1, column=0, columnspan=2, sticky="e", pady=(16, 0))
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Save Client", style="Primary.TButton", command=self._save).pack(side="right")

        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (self.winfo_width() // 2)
        y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (self.winfo_height() // 2)
        self.geometry(f"+{max(40, x)}+{max(40, y)}")

    def _save(self) -> None:
        data = {k: v.get().strip() for k, v in self.vars.items()}
        data["status"] = self.status_var.get().strip() or "Active"
        if not data["client_id"] or not data["client_name"]:
            messagebox.showerror("Missing Details", "Client ID and Client Name are required.", parent=self)
            return
        if self.on_save:
            try:
                self.on_save(data)
            except Exception as exc:
                messagebox.showerror("Save Error", str(exc), parent=self)
                return
        self.destroy()


class CAOfficeApp(tk.Tk):
    """Main Desktop Application Window."""

    def __init__(self, engine: SyncEngine) -> None:
        super().__init__()
        self.engine = engine
        self.paths: AppPaths = engine.paths
        self.settings: AppSettings = engine.settings
        self.phase2 = Phase2Engine(engine.paths, engine.db, engine.folder_mgr, engine.audit)
        self.tally_mgr = TallyManager(engine.paths, engine.db, engine.audit)
        self.bank_proc = BankStatementProcessor(engine.paths, engine.db, engine.audit)
        self.bank_recon = BankReconciler(engine.paths, engine.db, engine.audit, self.bank_proc, self.tally_mgr)
        self.ca_corrections = CACorrectionWorkflow(engine.paths, engine.db, engine.audit)
        self.overview_svc = DashboardOverviewService(engine.db)

        self._auto_sync_running = False
        self._auto_sync_after_id: Optional[str] = None
        self._is_syncing = False
        self.selected_client_var = tk.StringVar(value="")
        self.selected_fy_var = tk.StringVar(value=mmmyy_to_fy(format_mmmyy(datetime.now())))
        self.selected_period_var = tk.StringVar(value=format_mmmyy(datetime.now()))

        self.title(f"{APP_NAME} — Document Collection & Organisation")
        self.geometry("1220x780")
        self.minsize(980, 620)
        self.configure(bg=BG_APP)
        try:
            self.state("zoomed")  # Open maximized on Windows so all tabs & cards are clearly visible
        except Exception:
            pass
        self.lift()
        self.attributes("-topmost", True)
        self.after(300, lambda: self.attributes("-topmost", False))

        self._setup_styles()
        self._build_header()
        self._build_tabs()
        self._build_statusbar()

        self.refresh_all()

        if self.settings.auto_sync_enabled_on_startup:
            self.start_auto_sync()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _setup_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=("Segoe UI", 9), background=BG_APP, foreground=TEXT_DARK)
        style.configure("TNotebook", background=BG_APP, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=("Segoe UI", 9, "bold"),
            padding=(14, 8),
            background="#E5E9F0",
            foreground=TEXT_DARK,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", BG_CARD)],
            foreground=[("selected", PRIMARY)],
        )
        style.configure("Primary.TButton", background=PRIMARY, foreground="#FFFFFF", padding=(14, 7), font=("Segoe UI", 9, "bold"))
        style.map("Primary.TButton", background=[("active", PRIMARY_DARK), ("disabled", "#95A5A6")])
        style.configure("Success.TButton", background=SUCCESS, foreground="#FFFFFF", padding=(12, 7), font=("Segoe UI", 9, "bold"))
        style.map("Success.TButton", background=[("active", "#196F3D")])
        style.configure("Danger.TButton", background=DANGER, foreground="#FFFFFF", padding=(12, 7), font=("Segoe UI", 9, "bold"))
        style.map("Danger.TButton", background=[("active", "#922B21")])
        style.configure("Secondary.TButton", background="#EDF2F7", foreground=TEXT_DARK, padding=(11, 6), font=("Segoe UI", 9))
        style.map("Secondary.TButton", background=[("active", "#DCE4EC")])
        style.configure(
            "Treeview",
            background=BG_CARD,
            fieldbackground=BG_CARD,
            rowheight=26,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background="#EAF0F6",
            foreground=PRIMARY,
            font=("Segoe UI", 9, "bold"),
            padding=(6, 6),
        )

    def _build_header(self) -> None:
        hdr = tk.Frame(self, bg=PRIMARY, height=74)
        hdr.pack(fill="x", side="top")
        hdr.pack_propagate(False)

        left = tk.Frame(hdr, bg=PRIMARY)
        left.pack(side="left", padx=20, pady=10)
        tk.Label(
            left,
            text="CA OFFICE DOCUMENT AUTOMATION",
            bg=PRIMARY,
            fg="#FFFFFF",
            font=("Segoe UI", 15, "bold"),
        ).pack(anchor="w")
        tk.Label(
            left,
            text=f"Local Storage: {self.paths.root}   |   Account Target: {self.settings.expected_gmail_account}",
            bg=PRIMARY,
            fg="#D6EAF8",
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(2, 0))

        right = tk.Frame(hdr, bg=PRIMARY)
        right.pack(side="right", padx=20)
        self.header_badge = tk.Label(
            right,
            text="● Read-Only Secure Mode",
            bg="#154360",
            fg="#A9DFBF",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=5,
        )
        self.header_badge.pack()

    def _build_tabs(self) -> None:
        container = tk.Frame(self, bg=BG_APP, padx=14, pady=8)
        container.pack(fill="both", expand=True)

        # Global Client / Financial Year / Return Period Filter Bar (strictly isolates views per client)
        sel_bar = tk.Frame(
            container, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=6
        )
        sel_bar.pack(fill="x", pady=(0, 8))
        tk.Label(sel_bar, text="ACTIVE CLIENT:", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.cb_active_client = ttk.Combobox(sel_bar, textvariable=self.selected_client_var, state="readonly", width=34)
        self.cb_active_client.pack(side="left", padx=(6, 16))
        self.cb_active_client.bind("<<ComboboxSelected>>", lambda _e: self.refresh_all())

        tk.Label(sel_bar, text="FY:", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.cb_active_fy = ttk.Combobox(
            sel_bar, textvariable=self.selected_fy_var, values=get_default_fy_options(), state="readonly", width=12
        )
        self.cb_active_fy.pack(side="left", padx=(6, 16))
        self.cb_active_fy.bind("<<ComboboxSelected>>", self._on_fy_changed)

        tk.Label(sel_bar, text="RETURN PERIOD:", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.cb_active_period = ttk.Combobox(
            sel_bar, textvariable=self.selected_period_var, values=fy_months_mmmyy(self.selected_fy_var.get()), state="readonly", width=10
        )
        self.cb_active_period.pack(side="left", padx=(6, 14))
        self.cb_active_period.bind("<<ComboboxSelected>>", lambda _e: self.refresh_all())

        self.lbl_phase2_bar = tk.Label(sel_bar, text="", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 8))
        self.lbl_phase2_bar.pack(side="left", padx=(6, 0))

        ttk.Button(
            sel_bar,
            text="Run Monthly GST Workflow (Draft Only)",
            style="Primary.TButton",
            command=self._on_run_phase2_workflow,
        ).pack(side="right")

        self.notebook = ttk.Notebook(container)
        self.notebook.pack(fill="both", expand=True)

        self.tab_dashboard = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_clients = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_documents = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_accounting = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_gst = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_tally = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_bank = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_review = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_audit = tk.Frame(self.notebook, bg=BG_APP)
        self.tab_settings = tk.Frame(self.notebook, bg=BG_APP)

        self.notebook.add(self.tab_dashboard, text="  Dashboard  ")
        self.notebook.add(self.tab_clients, text="  Clients  ")
        self.notebook.add(self.tab_documents, text="  Documents  ")
        self.notebook.add(self.tab_accounting, text="  Accounting Data  ")
        self.notebook.add(self.tab_gst, text="  GST Returns & 2B  ")
        self.notebook.add(self.tab_tally, text="  TallyPrime  ")
        self.notebook.add(self.tab_bank, text="  Bank Automation  ")
        self.notebook.add(self.tab_review, text="  Review Required  ")
        self.notebook.add(self.tab_audit, text="  Audit & Logs  ")
        self.notebook.add(self.tab_settings, text="  Settings & Help  ")

        self._build_dashboard_tab()
        self._build_clients_tab()
        self._build_documents_tab()
        self._build_accounting_tab()
        self._build_gst_tab()
        self._build_tally_tab()
        self._build_bank_tab()
        self._build_review_tab()
        self._build_audit_tab()
        self._build_settings_tab()

    def _make_card(self, parent: tk.Widget, **pack_opts) -> tk.Frame:
        card = tk.Frame(
            parent,
            bg=BG_CARD,
            highlightbackground=BORDER,
            highlightthickness=1,
            padx=16,
            pady=14,
        )
        if pack_opts:
            card.pack(**pack_opts)
        return card

    # ---------------- DASHBOARD TAB ----------------
    def _build_dashboard_tab(self) -> None:
        root = self.tab_dashboard

        # Row 1: 4 KPI Cards (Downloaded, Failed, Review Required, Last Successful Sync)
        kpi_frame = tk.Frame(root, bg=BG_APP)
        kpi_frame.pack(fill="x", pady=(10, 10))
        for i in range(4):
            kpi_frame.columnconfigure(i, weight=1, uniform="kpi")

        def build_kpi(col: int, title: str, color: str, value_size: int = 24) -> tk.Label:
            card = tk.Frame(
                kpi_frame,
                bg=BG_CARD,
                highlightbackground=BORDER,
                highlightthickness=1,
                padx=16,
                pady=14,
            )
            card.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
            bar = tk.Frame(card, bg=color, height=4)
            bar.pack(fill="x", pady=(0, 8))
            tk.Label(card, text=title, bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9, "bold")).pack(anchor="w")
            lbl = tk.Label(card, text="0", bg=BG_CARD, fg=color, font=("Segoe UI", value_size, "bold"))
            lbl.pack(anchor="w", pady=(4, 0))
            return lbl

        self.kpi_downloaded = build_kpi(0, "DOWNLOADED DOCUMENTS", SUCCESS)
        self.kpi_failed = build_kpi(1, "FAILED DOWNLOADS", DANGER)
        self.kpi_review = build_kpi(2, "DOCUMENTS REQUIRING REVIEW", WARNING)
        self.kpi_last_sync = build_kpi(3, "LAST SUCCESSFUL SYNC", PRIMARY, value_size=13)

        # Row 2: Connection Controls + Sync Controls
        mid_frame = tk.Frame(root, bg=BG_APP)
        mid_frame.pack(fill="x", pady=(0, 10))
        mid_frame.columnconfigure(0, weight=1)
        mid_frame.columnconfigure(1, weight=1)

        # Card A: Data Sources (Gmail & Google Drive)
        conn_card = tk.Frame(
            mid_frame, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1, padx=18, pady=14
        )
        conn_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        tk.Label(conn_card, text="1. AUTHORISED DATA SOURCES", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 10))

        # Gmail Row
        gm_row = tk.Frame(conn_card, bg=BG_CARD)
        gm_row.pack(fill="x", pady=5)
        gm_info = tk.Frame(gm_row, bg=BG_CARD)
        gm_info.pack(side="left", fill="x", expand=True)
        tk.Label(gm_info, text="Gmail (Source A — Read-Only)", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_gmail_status = tk.Label(gm_info, text="Not connected", bg=BG_CARD, fg=DANGER, font=("Segoe UI", 8))
        self.lbl_gmail_status.pack(anchor="w")
        self.btn_connect_gmail = ttk.Button(gm_row, text="Connect Gmail", style="Primary.TButton", command=self._on_connect_gmail)
        self.btn_connect_gmail.pack(side="right")

        ttk.Separator(conn_card, orient="horizontal").pack(fill="x", pady=8)

        # Drive Row
        gd_row = tk.Frame(conn_card, bg=BG_CARD)
        gd_row.pack(fill="x", pady=5)
        gd_info = tk.Frame(gd_row, bg=BG_CARD)
        gd_info.pack(side="left", fill="x", expand=True)
        tk.Label(gd_info, text="Google Drive (Source B — Read-Only)", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_drive_status = tk.Label(gd_info, text="Not connected", bg=BG_CARD, fg=DANGER, font=("Segoe UI", 8))
        self.lbl_drive_status.pack(anchor="w")
        self.btn_connect_drive = ttk.Button(gd_row, text="Connect Google Drive", style="Primary.TButton", command=self._on_connect_drive)
        self.btn_connect_drive.pack(side="right")

        ttk.Separator(conn_card, orient="horizontal").pack(fill="x", pady=8)
        creds_row = tk.Frame(conn_card, bg=BG_CARD)
        creds_row.pack(fill="x")
        self.lbl_creds_banner = tk.Label(
            creds_row,
            text="",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
            wraplength=310,
            justify="left",
        )
        self.lbl_creds_banner.pack(side="left", fill="x", expand=True)
        self.btn_import_creds_dash = ttk.Button(
            creds_row,
            text="Import JSON...",
            style="Secondary.TButton",
            command=self._import_credentials_json,
        )
        self.btn_import_creds_dash.pack(side="right", padx=(8, 0))

        # Card B: Sync Controls
        sync_card = tk.Frame(
            mid_frame, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1, padx=18, pady=14
        )
        sync_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        tk.Label(sync_card, text="2. SYNCHRONISATION CONTROLS", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 10))

        btn_row = tk.Frame(sync_card, bg=BG_CARD)
        btn_row.pack(fill="x", pady=(0, 10))
        self.btn_sync_now = ttk.Button(btn_row, text="Sync Now", style="Success.TButton", command=lambda: self.trigger_sync("manual"))
        self.btn_sync_now.pack(side="left", padx=(0, 10))
        self.btn_auto_sync = ttk.Button(btn_row, text="Start Automatic Sync", style="Primary.TButton", command=self.toggle_auto_sync)
        self.btn_auto_sync.pack(side="left")

        interval_row = tk.Frame(sync_card, bg=BG_CARD)
        interval_row.pack(fill="x", pady=(2, 8))
        tk.Label(interval_row, text="Check every:", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 9)).pack(side="left")
        self.interval_var = tk.StringVar(value=str(self.settings.sync_interval_minutes))
        cb = ttk.Combobox(interval_row, textvariable=self.interval_var, values=["5", "15", "30", "60"], state="readonly", width=6)
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", self._on_interval_changed)
        tk.Label(interval_row, text="minutes", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 9)).pack(side="left")

        self.lbl_auto_sync_state = tk.Label(sync_card, text="Automatic Sync: STOPPED", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9, "bold"))
        self.lbl_auto_sync_state.pack(anchor="w", pady=(2, 6))

        # Mini stats line
        self.lbl_extra_stats = tk.Label(
            sync_card,
            text="",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 8),
        )
        self.lbl_extra_stats.pack(anchor="w", pady=(2, 8))

        # Quick action folder buttons
        quick_row = tk.Frame(sync_card, bg=BG_CARD)
        quick_row.pack(fill="x", pady=(4, 0))
        ttk.Button(quick_row, text="Open Main Folder", style="Secondary.TButton", command=lambda: _open_path(self.paths.root)).pack(side="left", padx=(0, 6))
        ttk.Button(quick_row, text="Open Review Report", style="Secondary.TButton", command=self._open_review_report).pack(side="left", padx=(0, 6))
        ttk.Button(quick_row, text="Unidentified Docs", style="Secondary.TButton", command=lambda: _open_path(self.paths.unidentified_dir)).pack(side="left")

        # Row 3: Per-Client Monthly Overview (attention needed first)
        ov_card = self._make_card(root, fill="x", pady=(0, 8))
        top_ov = tk.Frame(ov_card, bg=BG_CARD)
        top_ov.pack(fill="x", pady=(0, 6))
        tk.Label(top_ov, text="CLIENT MONTHLY STATUS OVERVIEW (NEEDS ATTENTION FIRST)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Button(top_ov, text="Edit Expected Checklist", style="Secondary.TButton", command=self._on_edit_expected_checklist).pack(side="right", padx=(6, 0))
        ttk.Button(top_ov, text="Refresh", style="Secondary.TButton", command=self.refresh_all).pack(side="right")

        ov_cols = ("client", "received", "missing", "processed", "gst", "r2b", "tally", "bank", "errors", "approvals", "completed")
        self.tree_overview = ttk.Treeview(ov_card, columns=ov_cols, show="headings", height=6)
        for cid, lbl, w in [
            ("client", "Client", 155), ("received", "Docs", 48), ("missing", "Missing Docs", 180),
            ("processed", "Proc.", 48), ("gst", "GST Status", 145), ("r2b", "2B Recon", 110),
            ("tally", "Tally", 95), ("bank", "Bank", 105), ("errors", "Err", 42),
            ("approvals", "Appr.", 48), ("completed", "Done", 120),
        ]:
            self.tree_overview.heading(cid, text=lbl)
            self.tree_overview.column(cid, width=w, anchor="center" if cid in ("received", "processed", "errors", "approvals") else "w")
        self.tree_overview.tag_configure("attn", background=WARNING_BG)
        self.tree_overview.tag_configure("err", background=DANGER_BG)
        self.tree_overview.tag_configure("ok", background=SUCCESS_BG)
        ov_sb = ttk.Scrollbar(ov_card, orient="vertical", command=self.tree_overview.yview)
        self.tree_overview.configure(yscrollcommand=ov_sb.set)
        self.tree_overview.pack(side="left", fill="x", expand=True)
        ov_sb.pack(side="right", fill="y")

        # Row 4: Recent Sync Runs Table
        recent_card = self._make_card(root, fill="both", expand=True)
        top_r = tk.Frame(recent_card, bg=BG_CARD)
        top_r.pack(fill="x", pady=(0, 8))
        tk.Label(top_r, text="RECENT SYNCHRONISATION ACTIVITY", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(side="left")

        cols = ("time", "trigger", "status", "downloaded", "duplicates", "review", "failed", "summary")
        self.tree_runs = ttk.Treeview(recent_card, columns=cols, show="headings", height=8)
        headers = [
            ("time", "Started At", 160),
            ("trigger", "Trigger", 80),
            ("status", "Status", 85),
            ("downloaded", "Saved", 65),
            ("duplicates", "Duplicates", 80),
            ("review", "Review", 65),
            ("failed", "Failed", 65),
            ("summary", "Details", 420),
        ]
        for cid, label, width in headers:
            self.tree_runs.heading(cid, text=label)
            self.tree_runs.column(cid, width=width, anchor="center" if cid not in ("summary", "time") else "w")
        sb = ttk.Scrollbar(recent_card, orient="vertical", command=self.tree_runs.yview)
        self.tree_runs.configure(yscrollcommand=sb.set)
        self.tree_runs.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

    # ---------------- CLIENTS TAB ----------------
    def _build_clients_tab(self) -> None:
        root = self.tab_clients
        toolbar = self._make_card(root, fill="x", pady=(10, 8))
        ttk.Button(toolbar, text="+ Add Client", style="Primary.TButton", command=self._add_client_dialog).pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="Edit Selected", style="Secondary.TButton", command=self._edit_client_dialog).pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="Open Client Folder", style="Secondary.TButton", command=self._open_selected_client_folder).pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="Import WhatsApp Files...", style="Success.TButton", command=self._on_import_whatsapp_files).pack(side="left", padx=(0, 8))
        ttk.Button(toolbar, text="Remove from List", style="Secondary.TButton", command=self._remove_client).pack(side="left", padx=(0, 8))

        ttk.Button(toolbar, text="Open CLIENT_MASTER.xlsx", style="Secondary.TButton", command=lambda: _open_path(self.paths.client_master_file)).pack(side="right")
        ttk.Button(toolbar, text="Sync from Excel", style="Success.TButton", command=self._sync_clients_from_excel).pack(side="right", padx=(0, 8))

        card = self._make_card(root, fill="both", expand=True)
        cols = ("client_id", "client_name", "gstin", "email_address", "whatsapp_number", "drive_folder_link", "tally_company_name", "status")
        self.tree_clients = ttk.Treeview(card, columns=cols, show="headings")
        spec = [
            ("client_id", "Client ID", 80),
            ("client_name", "Client Name", 210),
            ("gstin", "GSTIN", 145),
            ("email_address", "Email Address", 230),
            ("whatsapp_number", "WhatsApp", 125),
            ("drive_folder_link", "Google Drive Folder Link", 220),
            ("tally_company_name", "Tally Company Name", 180),
            ("status", "Status", 75),
        ]
        for cid, label, width in spec:
            self.tree_clients.heading(cid, text=label)
            self.tree_clients.column(cid, width=width, anchor="center" if cid in ("client_id", "status") else "w")
        self.tree_clients.bind("<Double-1>", lambda e: self._edit_client_dialog())

        ysb = ttk.Scrollbar(card, orient="vertical", command=self.tree_clients.yview)
        xsb = ttk.Scrollbar(card, orient="horizontal", command=self.tree_clients.xview)
        self.tree_clients.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree_clients.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        card.rowconfigure(0, weight=1)
        card.columnconfigure(0, weight=1)

    # ---------------- DOCUMENTS TAB ----------------
    def _build_documents_tab(self) -> None:
        root = self.tab_documents
        bar = self._make_card(root, fill="x", pady=(10, 8))
        tk.Label(bar, text="Double-click any row to open the saved document.", bg=BG_CARD, fg=TEXT_MUTED).pack(side="left")
        ttk.Button(bar, text="Open Containing Folder", style="Secondary.TButton", command=self._open_selected_doc_folder).pack(side="right", padx=(8, 0))
        ttk.Button(bar, text="Open File", style="Primary.TButton", command=self._open_selected_doc_file).pack(side="right")

        card = self._make_card(root, fill="both", expand=True)
        cols = ("created_at", "client_name", "original_filename", "source", "detected_month", "detected_category", "invoice_number", "needs_review")
        self.tree_docs = ttk.Treeview(card, columns=cols, show="headings")
        spec = [
            ("created_at", "Collected At", 145),
            ("client_name", "Client", 190),
            ("original_filename", "Original Filename", 240),
            ("source", "Source", 105),
            ("detected_month", "Month", 95),
            ("detected_category", "Category", 145),
            ("invoice_number", "Invoice No", 120),
            ("needs_review", "Review?", 90),
        ]
        for cid, label, width in spec:
            self.tree_docs.heading(cid, text=label)
            self.tree_docs.column(cid, width=width, anchor="center" if cid in ("source", "detected_month", "needs_review") else "w")
        self.tree_docs.bind("<Double-1>", lambda e: self._open_selected_doc_file())

        ysb = ttk.Scrollbar(card, orient="vertical", command=self.tree_docs.yview)
        self.tree_docs.configure(yscrollcommand=ysb.set)
        self.tree_docs.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

    # ---------------- ACCOUNTING DATA TAB (PHASE 2) ----------------
    def _build_accounting_tab(self) -> None:
        root = self.tab_accounting
        bar = self._make_card(root, fill="x", pady=(10, 8))
        ttk.Button(bar, text="Extract Data for Selected Client & Month", style="Primary.TButton", command=self._on_extract_phase2).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Open Processed Data Folder", style="Secondary.TButton", command=lambda: _open_path(self.paths.processed_data_dir)).pack(side="left", padx=(0, 8))
        self.lbl_acct_totals = tk.Label(bar, text="Sales: ₹0 | Purchase: ₹0 | Expenses: ₹0", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold"))
        self.lbl_acct_totals.pack(side="right")

        card = self._make_card(root, fill="both", expand=True)
        cols = ("record_type", "party_name", "party_gstin", "invoice_number", "invoice_date", "pos", "taxable", "cgst", "sgst", "igst", "total", "itc_status")
        self.tree_acct = ttk.Treeview(card, columns=cols, show="headings")
        spec = [
            ("record_type", "Type", 90),
            ("party_name", "Party / Vendor", 170),
            ("party_gstin", "GSTIN", 130),
            ("invoice_number", "Inv No", 105),
            ("invoice_date", "Date", 88),
            ("pos", "POS", 110),
            ("taxable", "Taxable", 90),
            ("cgst", "CGST", 72),
            ("sgst", "SGST", 72),
            ("igst", "IGST", 72),
            ("total", "Total", 92),
            ("itc_status", "ITC Status", 150),
        ]
        for cid, label, width in spec:
            self.tree_acct.heading(cid, text=label)
            self.tree_acct.column(cid, width=width, anchor="e" if cid in ("taxable", "cgst", "sgst", "igst", "total") else "w")
        ysb = ttk.Scrollbar(card, orient="vertical", command=self.tree_acct.yview)
        xsb = ttk.Scrollbar(card, orient="horizontal", command=self.tree_acct.xview)
        self.tree_acct.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree_acct.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        card.rowconfigure(0, weight=1)
        card.columnconfigure(0, weight=1)

    # ---------------- GST RETURNS & GSTR-2B TAB (PHASE 2) ----------------
    def _build_gst_tab(self) -> None:
        root = self.tab_gst

        # Action Toolbar
        bar = self._make_card(root, fill="x", pady=(10, 8))
        ttk.Button(bar, text="Validate Data", style="Secondary.TButton", command=self._on_validate_gst).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Import GSTR-2B & Reconcile...", style="Primary.TButton", command=self._on_import_reconcile_2b).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Draft GSTR-1", style="Success.TButton", command=self._on_draft_gstr1).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Draft GSTR-3B", style="Success.TButton", command=self._on_draft_gstr3b).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Draft GSTR-9 (FY)", style="Secondary.TButton", command=self._on_draft_gstr9).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Export Draft PDFs", style="Primary.TButton", command=self._on_export_gst_pdfs).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Open GST Returns Folder", style="Secondary.TButton", command=lambda: _open_path(self.paths.gst_returns_dir)).pack(side="right")

        # Portal & Human Approval Bar (Level 2 — NO auto-filing!)
        pbar = self._make_card(root, fill="x", pady=(0, 8))
        tk.Label(pbar, text="HUMAN APPROVAL & PORTAL ASSISTANT (No Auto-Filing):", bg=BG_CARD, fg=DANGER, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 10))
        ttk.Button(pbar, text="Approve Selected Draft", style="Success.TButton", command=self._on_approve_return).pack(side="left", padx=(0, 6))
        ttk.Button(pbar, text="Confirm Uploaded (Ref#)", style="Secondary.TButton", command=self._on_confirm_uploaded).pack(side="left", padx=(0, 6))
        ttk.Button(pbar, text="Confirm Filed (ARN#)", style="Secondary.TButton", command=self._on_confirm_filed).pack(side="left", padx=(0, 6))
        ttk.Button(pbar, text="Export CA Corrections", style="Secondary.TButton", command=self._on_export_ca_corrections).pack(side="left", padx=(0, 6))
        ttk.Button(pbar, text="Import CA Corrections...", style="Primary.TButton", command=self._on_import_ca_corrections).pack(side="left", padx=(0, 6))
        ttk.Button(pbar, text="Open gst.gov.in", style="Primary.TButton", command=lambda: self.phase2.portal.open_gst_portal()).pack(side="right", padx=(6, 0))
        ttk.Button(pbar, text="Open GST_REVIEW_REPORT.xlsx", style="Secondary.TButton", command=self._open_gst_review_report).pack(side="right")

        # Top table: Return Prep / Reconciliation / Upload / Filing Status
        st_card = self._make_card(root, fill="x", pady=(0, 8))
        tk.Label(st_card, text="GST RETURN & RECONCILIATION STATUS (SELECTED CLIENT)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        st_cols = ("period", "return_type", "prep_status", "recon_status", "approval_status", "upload_status", "filing_status", "ref_no")
        self.tree_gst_status = ttk.Treeview(st_card, columns=st_cols, show="headings", height=5)
        for cid, label, width in [
            ("period", "Period", 80),
            ("return_type", "Return", 110),
            ("prep_status", "Preparation", 120),
            ("recon_status", "2B Recon", 160),
            ("approval_status", "CA Approval", 125),
            ("upload_status", "Portal Upload", 130),
            ("filing_status", "Filing Status", 120),
            ("ref_no", "ARN / Ref", 150),
        ]:
            self.tree_gst_status.heading(cid, text=label)
            self.tree_gst_status.column(cid, width=width, anchor="center")
        self.tree_gst_status.pack(fill="x")

        # Bottom table: GST Validation Issues
        iss_card = self._make_card(root, fill="both", expand=True)
        top_i = tk.Frame(iss_card, bg=BG_CARD)
        top_i.pack(fill="x", pady=(0, 4))
        tk.Label(top_i, text="GST VALIDATION ISSUES (REQUIRES CA REVIEW)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Button(top_i, text="Mark Issue Approved", style="Secondary.TButton", command=self._on_approve_gst_issue).pack(side="right")

        ic_cols = ("invoice_number", "document_name", "detected_issue", "reason", "suggested_action", "approval_status")
        self.tree_gst_issues = ttk.Treeview(iss_card, columns=ic_cols, show="headings")
        for cid, label, width in [
            ("invoice_number", "Invoice No", 115),
            ("document_name", "Document", 175),
            ("detected_issue", "Detected Issue", 185),
            ("reason", "Reason", 290),
            ("suggested_action", "Suggested Action", 220),
            ("approval_status", "Approval", 120),
        ]:
            self.tree_gst_issues.heading(cid, text=label)
            self.tree_gst_issues.column(cid, width=width, anchor="w")
        self.tree_gst_issues.tag_configure("error", background=DANGER_BG)
        self.tree_gst_issues.tag_configure("warn", background=WARNING_BG)
        self.tree_gst_issues.tag_configure("ok", background=SUCCESS_BG)
        ysb = ttk.Scrollbar(iss_card, orient="vertical", command=self.tree_gst_issues.yview)
        self.tree_gst_issues.configure(yscrollcommand=ysb.set)
        self.tree_gst_issues.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

    # ---------------- TALLYPRIME TAB (PHASE 3) ----------------
    def _build_tally_tab(self) -> None:
        root = self.tab_tally

        # Connection config bar
        conn_card = self._make_card(root, fill="x", pady=(10, 6))
        tk.Label(conn_card, text="TALLYPRIME CONNECTION (CONFIGURABLE — NO HARDCODED PATHS OR PORTS)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 6))
        crow = tk.Frame(conn_card, bg=BG_CARD)
        crow.pack(fill="x")
        tk.Label(crow, text="Host:", bg=BG_CARD).pack(side="left")
        self.var_tally_host = tk.StringVar(value="127.0.0.1")
        ttk.Entry(crow, textvariable=self.var_tally_host, width=14).pack(side="left", padx=(4, 10))
        tk.Label(crow, text="Port:", bg=BG_CARD).pack(side="left")
        self.var_tally_port = tk.StringVar(value="9000")
        ttk.Entry(crow, textvariable=self.var_tally_port, width=7).pack(side="left", padx=(4, 10))
        tk.Label(crow, text="Client Company:", bg=BG_CARD).pack(side="left")
        self.var_tally_co = tk.StringVar(value="")
        ttk.Entry(crow, textvariable=self.var_tally_co, width=28).pack(side="left", padx=(4, 10))
        ttk.Button(crow, text="Save Mapping", style="Secondary.TButton", command=self._on_save_tally_cfg).pack(side="left", padx=(0, 6))
        ttk.Button(crow, text="Detect & Test Tally", style="Primary.TButton", command=self._on_test_tally).pack(side="left", padx=(0, 6))
        ttk.Button(crow, text="Map Ledgers", style="Secondary.TButton", command=self._on_map_ledgers_dialog).pack(side="left")
        self.lbl_tally_conn = tk.Label(conn_card, text="Status: Not tested yet", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 8))
        self.lbl_tally_conn.pack(anchor="w", pady=(5, 0))

        # Action toolbar
        abar = self._make_card(root, fill="x", pady=(0, 6))
        ttk.Button(abar, text="Prepare Invoice Vouchers", style="Secondary.TButton", command=self._on_prepare_tally_vouchers).pack(side="left", padx=(0, 6))
        ttk.Button(abar, text="Preview XML", style="Secondary.TButton", command=self._on_preview_voucher_xml).pack(side="left", padx=(0, 6))
        ttk.Button(abar, text="Approve Selected", style="Success.TButton", command=self._on_approve_tally_voucher).pack(side="left", padx=(0, 6))
        ttk.Button(abar, text="Reject Selected", style="Danger.TButton", command=self._on_reject_tally_voucher).pack(side="left", padx=(0, 6))
        ttk.Button(abar, text="Import Approved to Tally", style="Primary.TButton", command=lambda: self._on_import_tally(False)).pack(side="left", padx=(0, 6))
        ttk.Button(abar, text="Retry Failed", style="Danger.TButton", command=lambda: self._on_import_tally(True)).pack(side="left", padx=(0, 6))
        ttk.Button(abar, text="Open 06_TALLY_ERRORS", style="Secondary.TButton", command=lambda: _open_path(self.paths.tally_errors_dir)).pack(side="right")

        # Vouchers queue table
        vcard = self._make_card(root, fill="both", expand=True, pady=(0, 6))
        tk.Label(vcard, text="PROPOSED VOUCHERS (VALIDATION -> PREVIEW -> HUMAN APPROVAL -> IMPORT)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        vcols = ("src", "vtype", "vnum", "vdate", "party", "amount", "validation", "approval", "import_status", "error")
        self.tree_tally_vch = ttk.Treeview(vcard, columns=vcols, show="headings", height=8)
        for cid, lbl, w in [
            ("src", "Source", 78), ("vtype", "Type", 85), ("vnum", "Voucher No", 110),
            ("vdate", "Date", 88), ("party", "Party Ledger", 160), ("amount", "Amount", 90),
            ("validation", "Validation", 78), ("approval", "Approval", 105),
            ("import_status", "Import", 92), ("error", "Validation / Tally Error", 250),
        ]:
            self.tree_tally_vch.heading(cid, text=lbl)
            self.tree_tally_vch.column(cid, width=w, anchor="e" if cid == "amount" else "w")
        self.tree_tally_vch.tag_configure("ok", background=SUCCESS_BG)
        self.tree_tally_vch.tag_configure("err", background=DANGER_BG)
        self.tree_tally_vch.tag_configure("warn", background=WARNING_BG)
        ysb = ttk.Scrollbar(vcard, orient="vertical", command=self.tree_tally_vch.yview)
        self.tree_tally_vch.configure(yscrollcommand=ysb.set)
        self.tree_tally_vch.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

        # Import history table
        hcard = self._make_card(root, fill="x")
        tk.Label(hcard, text="IMPORT HISTORY (SELECTED CLIENT)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        hcols = ("attempted_at", "company", "vtype", "vnum", "amount", "attempt", "status", "error")
        self.tree_tally_hist = ttk.Treeview(hcard, columns=hcols, show="headings", height=5)
        for cid, lbl, w in [
            ("attempted_at", "Attempted At", 145), ("company", "Tally Company", 180),
            ("vtype", "Type", 85), ("vnum", "Voucher No", 110), ("amount", "Amount", 90),
            ("attempt", "Try #", 55), ("status", "Status", 85), ("error", "Error Details", 280),
        ]:
            self.tree_tally_hist.heading(cid, text=lbl)
            self.tree_tally_hist.column(cid, width=w, anchor="e" if cid == "amount" else "w")
        self.tree_tally_hist.pack(fill="x")

    # ---------------- BANK AUTOMATION TAB (PHASE 4) ----------------
    def _build_bank_tab(self) -> None:
        root = self.tab_bank

        # Top controls: Bank account + Statement Import
        tbar = self._make_card(root, fill="x", pady=(10, 6))
        ttk.Button(tbar, text="+ Add Bank Account", style="Secondary.TButton", command=self._on_add_bank_account).pack(side="left", padx=(0, 6))
        tk.Label(tbar, text="Account:", bg=BG_CARD).pack(side="left", padx=(6, 4))
        self.var_bank_acct = tk.StringVar(value="")
        self.cb_bank_acct = ttk.Combobox(tbar, textvariable=self.var_bank_acct, state="readonly", width=30)
        self.cb_bank_acct.pack(side="left", padx=(0, 10))
        ttk.Button(tbar, text="Import Statement (XLSX/CSV/PDF)...", style="Primary.TButton", command=self._on_import_bank_stmt).pack(side="left", padx=(0, 6))
        ttk.Button(tbar, text="Reconcile Selected", style="Success.TButton", command=self._on_reconcile_bank).pack(side="left", padx=(0, 6))
        ttk.Button(tbar, text="Queue Tally Vouchers", style="Primary.TButton", command=self._on_bank_to_tally).pack(side="left", padx=(0, 6))
        ttk.Button(tbar, text="Export Recon PDF", style="Secondary.TButton", command=self._on_export_bank_pdf).pack(side="left", padx=(0, 6))
        ttk.Button(tbar, text="Open 07_BANK_STATEMENTS", style="Secondary.TButton", command=lambda: _open_path(self.paths.bank_statements_dir)).pack(side="right")

        # Statement summary table
        scard = self._make_card(root, fill="x", pady=(0, 6))
        tk.Label(scard, text="IMPORTED BANK STATEMENTS (BALANCE CHECK: OPENING + CREDITS - DEBITS = CLOSING)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        scols = ("id", "period", "file", "fmt", "opening", "credits", "debits", "closing", "balanced", "recon_status")
        self.tree_bank_stmts = ttk.Treeview(scard, columns=scols, show="headings", height=4)
        for cid, lbl, w in [
            ("id", "ID", 45), ("period", "Period", 80), ("file", "Statement File", 210),
            ("fmt", "Format", 75), ("opening", "Opening", 95), ("credits", "Credits", 95),
            ("debits", "Debits", 95), ("closing", "Closing", 95), ("balanced", "Balanced?", 90),
            ("recon_status", "Recon Status", 170),
        ]:
            self.tree_bank_stmts.heading(cid, text=lbl)
            self.tree_bank_stmts.column(cid, width=w, anchor="e" if cid in ("opening", "credits", "debits", "closing") else "center")
        self.tree_bank_stmts.bind("<<TreeviewSelect>>", lambda _e: self._refresh_bank_entries_table())
        self.tree_bank_stmts.pack(fill="x")

        # Transaction entries table
        ecard = self._make_card(root, fill="both", expand=True)
        ehdr = tk.Frame(ecard, bg=BG_CARD)
        ehdr.pack(fill="x", pady=(0, 4))
        tk.Label(ehdr, text="BANK TRANSACTIONS (VERBATIM DESCRIPTION — CONFIRM UNCERTAIN ITEMS)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Button(ehdr, text="Confirm Category / Ledger", style="Success.TButton", command=self._on_confirm_bank_entry).pack(side="right", padx=(6, 0))
        ttk.Button(ehdr, text="Manual Match", style="Secondary.TButton", command=self._on_manual_match_bank).pack(side="right")

        ecols = ("date", "desc", "ref", "debit", "credit", "bal", "cat", "confirm", "ledger", "recon")
        self.tree_bank_entries = ttk.Treeview(ecard, columns=ecols, show="headings")
        for cid, lbl, w in [
            ("date", "Date", 88), ("desc", "Description (Original)", 280), ("ref", "Ref/Chq", 95),
            ("debit", "Debit", 85), ("credit", "Credit", 85), ("bal", "Balance", 90),
            ("cat", "Category", 145), ("confirm", "Confirm?", 70), ("ledger", "Counterparty Ledger", 140),
            ("recon", "Recon Status", 125),
        ]:
            self.tree_bank_entries.heading(cid, text=lbl)
            self.tree_bank_entries.column(cid, width=w, anchor="e" if cid in ("debit", "credit", "bal") else "w")
        self.tree_bank_entries.tag_configure("ok", background=SUCCESS_BG)
        self.tree_bank_entries.tag_configure("warn", background=WARNING_BG)
        self.tree_bank_entries.tag_configure("err", background=DANGER_BG)
        ysb = ttk.Scrollbar(ecard, orient="vertical", command=self.tree_bank_entries.yview)
        self.tree_bank_entries.configure(yscrollcommand=ysb.set)
        self.tree_bank_entries.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

    # ---------------- REVIEW TAB ----------------
    def _build_review_tab(self) -> None:
        root = self.tab_review
        bar = self._make_card(root, fill="x", pady=(10, 8))
        ttk.Button(bar, text="Mark Selected as Resolved", style="Success.TButton", command=lambda: self._update_review_item("Resolved")).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Mark Pending", style="Secondary.TButton", command=lambda: self._update_review_item("Pending Review")).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Reassign Client...", style="Primary.TButton", command=self._on_reassign_review_doc).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Open Saved File", style="Secondary.TButton", command=self._open_selected_review_file).pack(side="left")
        ttk.Button(bar, text="Export & Open REVIEW_REPORT.xlsx", style="Primary.TButton", command=self._open_review_report).pack(side="right")

        card = self._make_card(root, fill="both", expand=True)
        cols = ("client_name", "original_filename", "source", "detected_category", "detected_month", "issue", "reason", "review_status")
        self.tree_review = ttk.Treeview(card, columns=cols, show="headings")
        spec = [
            ("client_name", "Client Name", 150),
            ("original_filename", "Original Filename", 190),
            ("source", "Source", 95),
            ("detected_category", "Category", 125),
            ("detected_month", "Month", 90),
            ("issue", "Issue", 145),
            ("reason", "Reason", 280),
            ("review_status", "Status", 110),
        ]
        for cid, label, width in spec:
            self.tree_review.heading(cid, text=label)
            self.tree_review.column(cid, width=width, anchor="center" if cid in ("source", "detected_month", "review_status") else "w")
        self.tree_review.tag_configure("pending", background=WARNING_BG)
        self.tree_review.tag_configure("resolved", background=SUCCESS_BG)

        ysb = ttk.Scrollbar(card, orient="vertical", command=self.tree_review.yview)
        self.tree_review.configure(yscrollcommand=ysb.set)
        self.tree_review.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

    # ---------------- AUDIT TAB ----------------
    def _build_audit_tab(self) -> None:
        root = self.tab_audit
        bar = self._make_card(root, fill="x", pady=(10, 8))
        ttk.Button(bar, text="Refresh Logs", style="Secondary.TButton", command=self.refresh_all).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Open audit_log.csv", style="Secondary.TButton", command=lambda: _open_path(self.paths.audit_csv_file)).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Open app.log", style="Secondary.TButton", command=lambda: _open_path(self.paths.app_log_file)).pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Create Backup Now", style="Primary.TButton", command=self._create_backup_now).pack(side="right")

        card = self._make_card(root, fill="both", expand=True)
        cols = ("timestamp", "event_type", "status", "source", "client_id", "filename", "details")
        self.tree_audit = ttk.Treeview(card, columns=cols, show="headings")
        spec = [
            ("timestamp", "Timestamp", 155),
            ("event_type", "Event", 145),
            ("status", "Status", 95),
            ("source", "Source", 95),
            ("client_id", "Client ID", 85),
            ("filename", "Filename", 190),
            ("details", "Details", 380),
        ]
        for cid, label, width in spec:
            self.tree_audit.heading(cid, text=label)
            self.tree_audit.column(cid, width=width, anchor="w")

        ysb = ttk.Scrollbar(card, orient="vertical", command=self.tree_audit.yview)
        self.tree_audit.configure(yscrollcommand=ysb.set)
        self.tree_audit.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

    # ---------------- SETTINGS & HELP TAB ----------------
    def _build_settings_tab(self) -> None:
        root = self.tab_settings

        # Card 1: Google OAuth Credentials Import
        oauth_card = self._make_card(root, fill="x", pady=(10, 8))
        tk.Label(oauth_card, text="GOOGLE CLOUD OAUTH CREDENTIALS SETUP", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(
            oauth_card,
            text=(
                "To authorize Gmail and Google Drive safely (without ever sharing your password), "
                "download your 'Desktop app' OAuth Client ID JSON file from Google Cloud Console and import it below. "
                "The credentials are encrypted securely inside Windows Credential Manager / DPAPI — never stored in plain text."
            ),
            bg=BG_CARD,
            fg=TEXT_MUTED,
            wraplength=980,
            justify="left",
        ).pack(anchor="w", pady=(4, 10))

        row_o = tk.Frame(oauth_card, bg=BG_CARD)
        row_o.pack(fill="x")
        ttk.Button(row_o, text="Import Google Credentials JSON...", style="Primary.TButton", command=self._import_credentials_json).pack(side="left", padx=(0, 10))
        ttk.Button(row_o, text="Open SETUP_GUIDE.md", style="Secondary.TButton", command=lambda: _open_path(self.paths.root / "SETUP_GUIDE.md")).pack(side="left", padx=(0, 10))
        ttk.Button(row_o, text="Disconnect Gmail", style="Secondary.TButton", command=self._disconnect_gmail).pack(side="right")
        ttk.Button(row_o, text="Disconnect Drive", style="Secondary.TButton", command=self._disconnect_drive).pack(side="right", padx=(0, 8))

        self.lbl_vault_status = tk.Label(oauth_card, text="", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 8))
        self.lbl_vault_status.pack(anchor="w", pady=(8, 0))

        # Card 2: Sync Settings
        cfg_card = self._make_card(root, fill="x", pady=(0, 8))
        tk.Label(cfg_card, text="SYNCHRONISATION PREFERENCES", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 8))

        grid = tk.Frame(cfg_card, bg=BG_CARD)
        grid.pack(fill="x")

        tk.Label(grid, text="Expected Gmail Account:", bg=BG_CARD).grid(row=0, column=0, sticky="w", pady=4, padx=(0, 10))
        self.var_expected_email = tk.StringVar(value=self.settings.expected_gmail_account)
        ttk.Entry(grid, textvariable=self.var_expected_email, width=38).grid(row=0, column=1, sticky="w", pady=4)

        tk.Label(grid, text="Gmail Lookback Window (days):", bg=BG_CARD).grid(row=1, column=0, sticky="w", pady=4, padx=(0, 10))
        self.var_lookback = tk.StringVar(value=str(self.settings.gmail_lookback_days))
        ttk.Entry(grid, textvariable=self.var_lookback, width=10).grid(row=1, column=1, sticky="w", pady=4)

        self.var_shared_with_me = tk.BooleanVar(value=self.settings.include_drive_shared_with_me)
        ttk.Checkbutton(grid, text="Also scan Google Drive 'Shared with me' folders", variable=self.var_shared_with_me).grid(row=2, column=0, columnspan=2, sticky="w", pady=4)

        self.var_auto_backup = tk.BooleanVar(value=self.settings.auto_backup_on_sync)
        ttk.Checkbutton(grid, text="Automatically back up database & settings after downloads", variable=self.var_auto_backup).grid(row=3, column=0, columnspan=2, sticky="w", pady=4)

        ttk.Button(cfg_card, text="Save Preferences", style="Success.TButton", command=self._save_preferences).pack(anchor="w", pady=(10, 0))

        # Card 3: Windows Task Scheduler
        sched_card = self._make_card(root, fill="x", pady=(0, 8))
        tk.Label(sched_card, text="WINDOWS TASK SCHEDULER (BACKGROUND SYNC)", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.lbl_sched_status = tk.Label(sched_card, text="Status: checking...", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9))
        self.lbl_sched_status.pack(anchor="w", pady=(4, 8))
        srow = tk.Frame(sched_card, bg=BG_CARD)
        srow.pack(fill="x")
        ttk.Button(srow, text="Enable Scheduled Sync", style="Primary.TButton", command=self._enable_windows_scheduler).pack(side="left", padx=(0, 8))
        ttk.Button(srow, text="Remove Scheduled Sync", style="Danger.TButton", command=self._disable_windows_scheduler).pack(side="left")

        # Card 4: Scope & Security Notice
        sec_card = self._make_card(root, fill="x")
        tk.Label(sec_card, text="SECURITY & SCOPE NOTICE", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(
            sec_card,
            text=(
                "• Official read-only Gmail & Drive OAuth 2.0 scopes (never deletes/edits original emails or Drive files).\n"
                "• Passwords are never requested; tokens are encrypted in Windows Credential Manager / DPAPI.\n"
                "• All document reading & classification happens 100% locally on this laptop (no external AI uploads).\n"
                "• Scope strictly limited to document collection & organisation — no GST filing, reconciliation, or TallyPrime edits."
            ),
            bg=BG_CARD,
            fg=TEXT_MUTED,
            justify="left",
        ).pack(anchor="w", pady=(4, 0))

    def _build_statusbar(self) -> None:
        bar = tk.Frame(self, bg="#E5E9F0", height=28, padx=14)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        self.lbl_status = tk.Label(bar, text="Ready.", bg="#E5E9F0", fg=TEXT_DARK, font=("Segoe UI", 8))
        self.lbl_status.pack(side="left", pady=4)

    def _set_status(self, msg: str) -> None:
        self.after(0, lambda: self.lbl_status.configure(text=msg))

    # ---------------- REFRESH UI ----------------
    def refresh_all(self) -> None:
        stats = self.engine.db.get_dashboard_stats()
        self.kpi_downloaded.configure(text=str(stats["downloaded_count"]))
        self.kpi_failed.configure(text=str(stats["failed_count"]))
        self.kpi_review.configure(text=str(stats["review_count"]))
        self.kpi_last_sync.configure(text=_fmt_iso(stats["last_successful_sync"]))

        self.lbl_extra_stats.configure(
            text=(
                f"Active Clients: {stats['active_clients']}   |   "
                f"Duplicates Prevented: {stats['duplicate_count']}   |   "
                f"Unidentified: {stats['unidentified_count']}"
            )
        )

        # Credentials / OAuth status
        has_creds = self.engine.cred_store.has_google_client_secret()
        if has_creds:
            self.lbl_creds_banner.configure(
                text="✔ Google Cloud OAuth credentials securely imported. Click Connect Gmail / Connect Google Drive to authorize.",
                fg=SUCCESS,
            )
        else:
            self.lbl_creds_banner.configure(
                text="⚠ Step needed before connecting Gmail/Drive: Import your Google Cloud OAuth Desktop JSON in 'Settings & Help'.",
                fg=WARNING,
            )

        if self.engine.gmail.is_connected():
            em = self.engine.gmail.get_connected_email() or "Authorized"
            self.lbl_gmail_status.configure(text=f"✔ Connected: {em}", fg=SUCCESS)
            self.btn_connect_gmail.configure(text="Reconnect Gmail")
        else:
            self.lbl_gmail_status.configure(text="Not connected — click to authorize", fg=DANGER)
            self.btn_connect_gmail.configure(text="Connect Gmail")

        if self.engine.drive.is_connected():
            em = self.engine.drive.get_connected_email() or "Authorized"
            self.lbl_drive_status.configure(text=f"✔ Connected: {em}", fg=SUCCESS)
            self.btn_connect_drive.configure(text="Reconnect Google Drive")
        else:
            self.lbl_drive_status.configure(text="Not connected — click to authorize", fg=DANGER)
            self.btn_connect_drive.configure(text="Connect Google Drive")

        self.lbl_vault_status.configure(
            text=f"Secure Storage Backend: {self.engine.cred_store.get_storage_status()}"
        )
        self.lbl_sched_status.configure(text=f"Task Scheduler Status: {get_scheduled_task_status()}")

        # Recent sync runs
        for r in self.tree_runs.get_children():
            self.tree_runs.delete(r)
        for run in self.engine.db.get_recent_sync_runs(30):
            self.tree_runs.insert(
                "",
                "end",
                values=(
                    _fmt_iso(run["started_at"]),
                    run["trigger_type"],
                    run["status"].upper(),
                    run["downloaded_count"],
                    run["duplicate_count"],
                    run["review_count"],
                    run["failed_count"],
                    run["summary"] or run["error_details"] or "",
                ),
            )

        # Clients
        for r in self.tree_clients.get_children():
            self.tree_clients.delete(r)
        self._clients_cache = self.engine.db.get_clients(active_only=False)
        for c in self._clients_cache:
            self.tree_clients.insert(
                "",
                "end",
                iid=c["client_id"],
                values=(
                    c["client_id"],
                    c["client_name"],
                    c["gstin"],
                    c["email_address"],
                    c["whatsapp_number"],
                    c["drive_folder_link"],
                    c["tally_company_name"],
                    c["status"],
                ),
            )

        # Documents
        for r in self.tree_docs.get_children():
            self.tree_docs.delete(r)
        self._docs_cache: Dict[str, Dict[str, Any]] = {}
        for d in self.engine.db.get_documents(400):
            iid = str(d["id"])
            self._docs_cache[iid] = d
            cat_lbl = CATEGORY_LABELS.get(d["detected_category"], d["detected_category"])
            self.tree_docs.insert(
                "",
                "end",
                iid=iid,
                values=(
                    _fmt_iso(d["created_at"]),
                    d["client_name"],
                    d["original_filename"],
                    d["source"],
                    d["detected_month"],
                    cat_lbl,
                    d["invoice_number"],
                    "YES" if d["needs_review"] else "No",
                ),
            )

        # Review queue
        for r in self.tree_review.get_children():
            self.tree_review.delete(r)
        self._review_cache: Dict[str, Dict[str, Any]] = {}
        for iss in self.engine.db.get_review_issues():
            iid = str(iss["id"])
            self._review_cache[iid] = iss
            tag = "resolved" if iss["review_status"].lower() in ("resolved", "verified") else "pending"
            self.tree_review.insert(
                "",
                "end",
                iid=iid,
                tags=(tag,),
                values=(
                    iss["client_name"],
                    iss["original_filename"],
                    iss["source"],
                    iss["detected_category"],
                    iss["detected_month"],
                    iss["issue"],
                    iss["reason"],
                    iss["review_status"],
                ),
            )

        # Audit events
        for r in self.tree_audit.get_children():
            self.tree_audit.delete(r)
        for ev in self.engine.db.get_audit_events(250):
            self.tree_audit.insert(
                "",
                "end",
                values=(
                    _fmt_iso(ev["timestamp"]),
                    ev["event_type"],
                    ev["status"],
                    ev["source"],
                    ev["client_id"],
                    ev["filename"],
                    ev["details"],
                ),
            )

        # ---- Phase 2 Client/FY/Period Selector & Tabs Refresh ----
        client_labels = [f"{c['client_id']} — {c['client_name']}" for c in self._clients_cache]
        self.cb_active_client.configure(values=client_labels)
        cur_sel = self.selected_client_var.get()
        if client_labels and cur_sel not in client_labels:
            self.selected_client_var.set(client_labels[0])
        self._refresh_phase2_views()

    def _get_selected_client_id(self) -> Optional[str]:
        val = (self.selected_client_var.get() or "").strip()
        if " — " in val:
            return val.split(" — ", 1)[0].strip()
        return None

    def _on_fy_changed(self, _evt=None) -> None:
        months = fy_months_mmmyy(self.selected_fy_var.get())
        self.cb_active_period.configure(values=months)
        if months and self.selected_period_var.get() not in months:
            self.selected_period_var.set(months[0])
        self.refresh_all()

    def _refresh_phase2_views(self) -> None:
        cid = self._get_selected_client_id()
        fy = self.selected_fy_var.get()
        rp = self.selected_period_var.get()

        for tv in (self.tree_acct, self.tree_gst_status, self.tree_gst_issues):
            for r in tv.get_children():
                tv.delete(r)

        # Per-client monthly dashboard overview (sorted attention needed first)
        for r in self.tree_overview.get_children():
            self.tree_overview.delete(r)
        try:
            ov_rows = self.overview_svc.build_monthly_overview(rp)
            for row in ov_rows:
                tag = "err" if row["errors"] > 0 else ("attn" if (row["missing_count"] > 0 or row["pending_approvals"] > 0) else "ok")
                self.tree_overview.insert(
                    "",
                    "end",
                    iid=row["client_id"],
                    tags=(tag,),
                    values=(
                        f"{row['client_id']} — {row['client_name']}",
                        row["docs_received"],
                        row["missing"],
                        row["processed"],
                        row["gst_status"],
                        row["recon_2b_status"],
                        row["tally_status"],
                        row["bank_status"],
                        row["errors"],
                        row["pending_approvals"],
                        row["completed"],
                    ),
                )
        except Exception as exc:
            self._set_status(f"Could not refresh monthly overview: {exc}")

        if not cid or not rp:
            self.lbl_phase2_bar.configure(text="")
            return

        msum = self.engine.db.get_client_month_summary(cid, rp)
        self.lbl_phase2_bar.configure(
            text=(
                f"Docs: {msum['docs_received']} | Sales: ₹{msum['monthly_sales_total']:,.0f} | "
                f"Purchase: ₹{msum['monthly_purchase_total']:,.0f} | GST Issues: {msum['pending_gst_issues']}"
            )
        )
        self.lbl_acct_totals.configure(
            text=(
                f"Sales: ₹{msum['monthly_sales_total']:,.2f}   |   "
                f"Purchase: ₹{msum['monthly_purchase_total']:,.2f}   |   "
                f"Expenses: ₹{msum['monthly_expenses_total']:,.2f}"
            )
        )

        # Extracted accounting records
        for rec in self.engine.db.get_extracted_records(cid, rp):
            self.tree_acct.insert(
                "", "end",
                values=(
                    rec["record_type"], rec["party_name"], rec["party_gstin"],
                    rec["invoice_number"], rec["invoice_date"], rec["place_of_supply"],
                    f"{rec['taxable_value']:,.2f}" if rec["taxable_value"] is not None else "",
                    f"{rec['cgst']:,.2f}" if rec["cgst"] is not None else "",
                    f"{rec['sgst']:,.2f}" if rec["sgst"] is not None else "",
                    f"{rec['igst']:,.2f}" if rec["igst"] is not None else "",
                    f"{rec['invoice_total']:,.2f}" if rec["invoice_total"] is not None else "",
                    rec["itc_status"],
                ),
            )

        # GST return statuses
        self._gst_status_cache: Dict[str, Dict[str, Any]] = {}
        for st in self.engine.db.get_gst_return_statuses(cid, fy):
            iid = f"{st['return_period']}|{st['return_type']}"
            self._gst_status_cache[iid] = st
            self.tree_gst_status.insert(
                "", "end", iid=iid,
                values=(
                    st["return_period"], st["return_type"], st["prep_status"],
                    st["recon_status"], st["approval_status"], st["portal_upload_status"],
                    st["filing_status"], st["reference_no"],
                ),
            )

        # GST validation issues
        for iss in self.engine.db.get_gst_validation_issues(cid, rp):
            ap = (iss.get("approval_status") or "").lower()
            tag = "ok" if ("approved" in ap or "resolved" in ap) else ("error" if iss.get("severity") == "ERROR" else "warn")
            self.tree_gst_issues.insert(
                "", "end", iid=str(iss["id"]), tags=(tag,),
                values=(
                    iss["invoice_number"], iss["document_name"], iss["detected_issue"],
                    iss["reason"], iss["suggested_action"], iss["approval_status"],
                ),
            )

        self._refresh_tally_and_bank_views(cid, fy, rp)

    def _refresh_tally_and_bank_views(self, cid: str, fy: str, rp: str) -> None:
        # Tally config fields
        cfg = self.tally_mgr.get_connection_settings(cid)
        co_name, _guid = self.tally_mgr.get_client_company_name(cid)
        self.var_tally_host.set(cfg.get("host", "127.0.0.1"))
        self.var_tally_port.set(str(cfg.get("port", 9000)))
        self.var_tally_co.set(co_name)

        for tv in (self.tree_tally_vch, self.tree_tally_hist, self.tree_bank_stmts, self.tree_bank_entries):
            for r in tv.get_children():
                tv.delete(r)

        self._tally_vch_cache: Dict[str, Dict[str, Any]] = {}
        for v in self.tally_mgr.get_vouchers(client_id=cid):
            iid = str(v["id"])
            self._tally_vch_cache[iid] = v
            tag = "ok" if v["import_status"] == "Imported" else ("err" if v["validation_status"] == "Failed" or v["import_status"] == "Failed" else "warn")
            self.tree_tally_vch.insert(
                "", "end", iid=iid, tags=(tag,),
                values=(
                    v["source_type"], v["voucher_type"], v["voucher_number"], v["voucher_date"],
                    v["party_ledger"], f"{v['amount']:,.2f}", v["validation_status"],
                    v["approval_status"], v["import_status"],
                    v["error_message"] or v["validation_errors"],
                ),
            )

        for h in self.tally_mgr.get_import_history(client_id=cid):
            self.tree_tally_hist.insert(
                "", "end",
                values=(
                    _fmt_iso(h["attempted_at"]), h["tally_company"], h["voucher_type"],
                    h["voucher_number"], f"{h['amount']:,.2f}", h["attempt_no"],
                    h["import_status"], h["error_details"],
                ),
            )

        # Bank accounts dropdown
        accts = self.bank_proc.get_bank_accounts(cid)
        self._bank_acct_map = {f"{a['bank_name']} ({a['account_number_masked']})": a["id"] for a in accts}
        labels = list(self._bank_acct_map.keys())
        self.cb_bank_acct.configure(values=labels)
        if labels and self.var_bank_acct.get() not in labels:
            self.var_bank_acct.set(labels[0])
        elif not labels:
            self.var_bank_acct.set("")

        # Bank statements
        for s in self.bank_proc.get_statements(cid):
            bal_lbl = "YES" if s["is_balanced"] == 1 else ("MISMATCH" if s["is_balanced"] == 0 else "UNKNOWN")
            self.tree_bank_stmts.insert(
                "", "end", iid=str(s["id"]),
                values=(
                    s["id"], s["statement_period"], s["source_filename"], s["file_format"],
                    f"{s['opening_balance']:,.2f}" if s["opening_balance"] is not None else "",
                    f"{s['total_credits']:,.2f}", f"{s['total_debits']:,.2f}",
                    f"{s['closing_balance']:,.2f}" if s["closing_balance"] is not None else "",
                    bal_lbl, s["recon_status"],
                ),
            )
        kids = self.tree_bank_stmts.get_children()
        if kids:
            self.tree_bank_stmts.selection_set(kids[0])
            self._refresh_bank_entries_table()

    def _refresh_bank_entries_table(self) -> None:
        cid = self._get_selected_client_id()
        for r in self.tree_bank_entries.get_children():
            self.tree_bank_entries.delete(r)
        if not cid:
            return
        sel = self.tree_bank_stmts.selection()
        stmt_id = int(sel[0]) if sel else None
        for e in self.bank_proc.get_entries(cid, statement_id=stmt_id):
            tag = "ok" if "Matched" in e["recon_status"] or "Manual" in e["recon_status"] else ("err" if e["recon_status"] in ("Amount Mismatch", "Possible Duplicate") else "warn")
            self.tree_bank_entries.insert(
                "", "end", iid=str(e["id"]), tags=(tag,),
                values=(
                    e["txn_date"], e["description"], e["reference_no"] or e["cheque_no"],
                    f"{e['debit']:,.2f}" if e["debit"] is not None else "",
                    f"{e['credit']:,.2f}" if e["credit"] is not None else "",
                    f"{e['running_balance']:,.2f}" if e["running_balance"] is not None else "",
                    e["category"], "YES" if e["needs_confirmation"] else "No",
                    e["counterparty_ledger"], e["recon_status"],
                ),
            )

    # ---------------- ACTIONS ----------------
    def _on_connect_gmail(self) -> None:
        if not self.engine.cred_store.has_google_client_secret():
            messagebox.showinfo(
                "Google Credentials Needed",
                "Before connecting Gmail, please import your Google Cloud OAuth 'Desktop app' JSON file.\n\n"
                "Go to: Settings & Help -> Import Google Credentials JSON...\n"
                "See SETUP_GUIDE.md for easy step-by-step instructions.",
            )
            self.notebook.select(self.tab_settings)
            return

        self._set_status("Opening browser for Gmail read-only authorization...")
        self.btn_connect_gmail.configure(state="disabled")

        def worker():
            try:
                res = self.engine.gmail.authorize_interactive()
                self.engine.audit.record(
                    "GMAIL_CONNECTED", "success", source="Gmail", details=f"Authorized {res['email']}"
                )
                msg = f"Gmail connected successfully!\n\nAuthorized account: {res['email']}"
                if res["email_mismatch"]:
                    msg += (
                        f"\n\nNote: Expected '{res['expected_email']}', but you signed in as '{res['email']}'."
                    )
                self.after(0, lambda: messagebox.showinfo("Gmail Connected", msg))
            except Exception as exc:
                self.engine.audit.record("GMAIL_CONNECT_FAILED", "failed", source="Gmail", details=str(exc))
                self.after(0, lambda e=exc: messagebox.showerror("Gmail Connection Failed", str(e)))
            finally:
                self.after(0, lambda: self.btn_connect_gmail.configure(state="normal"))
                self.after(0, self.refresh_all)
                self._set_status("Ready.")

        threading.Thread(target=worker, daemon=True).start()

    def _on_connect_drive(self) -> None:
        if not self.engine.cred_store.has_google_client_secret():
            messagebox.showinfo(
                "Google Credentials Needed",
                "Before connecting Google Drive, please import your Google Cloud OAuth 'Desktop app' JSON file.\n\n"
                "Go to: Settings & Help -> Import Google Credentials JSON...\n"
                "See SETUP_GUIDE.md for easy step-by-step instructions.",
            )
            self.notebook.select(self.tab_settings)
            return

        self._set_status("Opening browser for Google Drive read-only authorization...")
        self.btn_connect_drive.configure(state="disabled")

        def worker():
            try:
                res = self.engine.drive.authorize_interactive()
                self.engine.audit.record(
                    "DRIVE_CONNECTED", "success", source="Google Drive", details=f"Authorized {res['email']}"
                )
                msg = f"Google Drive connected successfully!\n\nAuthorized account: {res['email']}"
                if res["email_mismatch"]:
                    msg += (
                        f"\n\nNote: Expected '{res['expected_email']}', but you signed in as '{res['email']}'."
                    )
                self.after(0, lambda: messagebox.showinfo("Google Drive Connected", msg))
            except Exception as exc:
                self.engine.audit.record("DRIVE_CONNECT_FAILED", "failed", source="Google Drive", details=str(exc))
                self.after(0, lambda e=exc: messagebox.showerror("Google Drive Connection Failed", str(e)))
            finally:
                self.after(0, lambda: self.btn_connect_drive.configure(state="normal"))
                self.after(0, self.refresh_all)
                self._set_status("Ready.")

        threading.Thread(target=worker, daemon=True).start()

    def trigger_sync(self, trigger_type: str = "manual") -> None:
        if self._is_syncing:
            return
        self._is_syncing = True
        self.btn_sync_now.configure(state="disabled")
        self._set_status("Starting synchronisation...")

        def worker():
            try:
                summary: SyncSummary = self.engine.run_sync(
                    trigger_type=trigger_type,
                    progress_cb=self._set_status,
                )

                def done_ui():
                    self.refresh_all()
                    self._set_status(f"Sync finished ({summary.status.upper()}): {summary.summary_text}")
                    if trigger_type == "manual":
                        if summary.status == "failed":
                            messagebox.showwarning(
                                "Sync Could Not Complete",
                                "\n".join(summary.errors[:5]) or summary.summary_text,
                            )
                        elif summary.errors:
                            messagebox.showwarning(
                                "Sync Completed With Warnings",
                                f"{summary.summary_text}\n\nIssues:\n- " + "\n- ".join(summary.errors[:5]),
                            )
                        else:
                            messagebox.showinfo("Sync Completed", summary.summary_text)

                self.after(0, done_ui)
            finally:
                self._is_syncing = False
                self.after(0, lambda: self.btn_sync_now.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def toggle_auto_sync(self) -> None:
        if self._auto_sync_running:
            self.stop_auto_sync()
        else:
            self.start_auto_sync()

    def start_auto_sync(self) -> None:
        self._auto_sync_running = True
        self.btn_auto_sync.configure(text="Stop Automatic Sync", style="Danger.TButton")
        interval = int(self.interval_var.get() or self.settings.sync_interval_minutes)
        self.settings.sync_interval_minutes = interval
        save_settings(self.paths, self.settings)
        self.lbl_auto_sync_state.configure(
            text=f"Automatic Sync: RUNNING (every {interval} min)", fg=SUCCESS
        )
        self._set_status(f"Automatic sync started (every {interval} minutes).")
        self._schedule_next_auto_sync(interval * 60 * 1000)

    def stop_auto_sync(self) -> None:
        self._auto_sync_running = False
        if self._auto_sync_after_id is not None:
            self.after_cancel(self._auto_sync_after_id)
            self._auto_sync_after_id = None
        self.btn_auto_sync.configure(text="Start Automatic Sync", style="Primary.TButton")
        self.lbl_auto_sync_state.configure(text="Automatic Sync: STOPPED", fg=TEXT_MUTED)
        self._set_status("Automatic sync stopped.")

    def _schedule_next_auto_sync(self, delay_ms: int) -> None:
        if not self._auto_sync_running:
            return
        self._auto_sync_after_id = self.after(delay_ms, self._auto_sync_tick)

    def _auto_sync_tick(self) -> None:
        if not self._auto_sync_running:
            return
        self.trigger_sync(trigger_type="auto")
        interval = max(5, int(self.settings.sync_interval_minutes))
        self._schedule_next_auto_sync(interval * 60 * 1000)

    def _on_interval_changed(self, _evt=None) -> None:
        val = int(self.interval_var.get() or 15)
        self.settings.sync_interval_minutes = val
        save_settings(self.paths, self.settings)
        if self._auto_sync_running:
            self.stop_auto_sync()
            self.start_auto_sync()

    # Client management handlers
    def _add_client_dialog(self) -> None:
        next_num = len(self._clients_cache) + 1
        suggested = {"client_id": f"CL{next_num:03d}", "status": "Active"}

        def on_save(data: Dict[str, str]):
            self.engine.client_mgr.add_or_update_client(data)
            self.engine.audit.record("CLIENT_ADDED", "success", client_id=data["client_id"], details=data["client_name"])
            self.refresh_all()

        ClientDialog(self, "Add New Client", initial=suggested, on_save=on_save)

    def _edit_client_dialog(self) -> None:
        sel = self.tree_clients.selection()
        if not sel:
            messagebox.showinfo("Select Client", "Please select a client row to edit.")
            return
        cid = sel[0]
        client = next((c for c in self._clients_cache if c["client_id"] == cid), None)
        if not client:
            return

        def on_save(data: Dict[str, str]):
            self.engine.client_mgr.add_or_update_client(data)
            self.engine.audit.record("CLIENT_UPDATED", "success", client_id=data["client_id"], details=data["client_name"])
            self.refresh_all()

        ClientDialog(self, f"Edit Client — {cid}", initial=client, on_save=on_save)

    def _remove_client(self) -> None:
        sel = self.tree_clients.selection()
        if not sel:
            messagebox.showinfo("Select Client", "Please select a client to remove.")
            return
        cid = sel[0]
        if messagebox.askyesno(
            "Confirm Removal",
            f"Remove '{cid}' from CLIENT_MASTER.xlsx?\n\n"
            "(This will NOT delete any saved documents or folders on your laptop.)",
        ):
            self.engine.client_mgr.remove_client(cid)
            self.engine.audit.record("CLIENT_REMOVED", "success", client_id=cid, details="Removed from master list (files preserved).")
            self.refresh_all()

    def _open_selected_client_folder(self) -> None:
        sel = self.tree_clients.selection()
        if not sel:
            messagebox.showinfo("Select Client", "Please select a client first.")
            return
        cid = sel[0]
        client = next((c for c in self._clients_cache if c["client_id"] == cid), None)
        if client and client.get("folder_path"):
            _open_path(client["folder_path"])

    def _sync_clients_from_excel(self) -> None:
        try:
            loaded, warnings = self.engine.client_mgr.sync_excel_to_db(create_folders=True)
            self.refresh_all()
            msg = f"Loaded {loaded} client(s) from CLIENT_MASTER.xlsx and updated folders."
            if warnings:
                msg += "\n\nWarnings:\n- " + "\n- ".join(warnings[:8])
            messagebox.showinfo("Clients Synced", msg)
        except Exception as exc:
            messagebox.showerror("Excel Sync Error", str(exc))

    # Documents & Review handlers
    def _open_selected_doc_file(self) -> None:
        sel = self.tree_docs.selection()
        if not sel:
            return
        d = self._docs_cache.get(sel[0])
        if d:
            _open_path(d["saved_path"])

    def _open_selected_doc_folder(self) -> None:
        sel = self.tree_docs.selection()
        if not sel:
            return
        d = self._docs_cache.get(sel[0])
        if d:
            _open_path(Path(d["saved_path"]).parent)

    def _update_review_item(self, new_status: str) -> None:
        sel = self.tree_review.selection()
        if not sel:
            messagebox.showinfo("Select Item", "Please select one or more review items first.")
            return
        for iid in sel:
            self.engine.db.update_review_status(int(iid), new_status)
        self.engine.report_gen.generate()
        self.refresh_all()
        self._set_status(f"Updated {len(sel)} review item(s) to '{new_status}'.")

    def _open_selected_review_file(self) -> None:
        sel = self.tree_review.selection()
        if not sel:
            return
        iss = self._review_cache.get(sel[0])
        if iss and iss.get("saved_path"):
            _open_path(iss["saved_path"])

    def _open_review_report(self) -> None:
        out = self.engine.report_gen.generate()
        _open_path(out)

    def _create_backup_now(self) -> None:
        zip_path = self.engine.backup_mgr.create_backup(keep_count=self.settings.backup_keep_count)
        self.refresh_all()
        messagebox.showinfo("Backup Created", f"Backup saved securely to:\n{zip_path}")

    # Settings handlers
    def _import_credentials_json(self) -> None:
        selected = filedialog.askopenfilename(
            title="Select Google Cloud OAuth Desktop Credentials JSON",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
        )
        if not selected:
            return
        try:
            info = self.engine.cred_store.import_google_client_secret_file(selected)
            self.engine.audit.record(
                "OAUTH_CREDS_IMPORTED",
                "success",
                details=f"Imported project={info['project_id']} into {info['backend']}",
            )
            self.refresh_all()
            messagebox.showinfo(
                "Credentials Imported Securely",
                f"Google OAuth credentials imported!\n\n"
                f"Project: {info['project_id'] or '(unnamed)'}\n"
                f"Client ID: {info['client_id_masked']}\n"
                f"Stored in: {info['backend']}\n\n"
                "You can now return to Dashboard and click 'Connect Gmail' and 'Connect Google Drive'.",
            )
        except Exception as exc:
            messagebox.showerror("Invalid Credentials File", str(exc))

    def _disconnect_gmail(self) -> None:
        if messagebox.askyesno("Disconnect Gmail", "Remove saved Gmail authorization from this laptop?"):
            self.engine.gmail.disconnect()
            self.engine.audit.record("GMAIL_DISCONNECTED", "success", source="Gmail")
            self.refresh_all()

    def _disconnect_drive(self) -> None:
        if messagebox.askyesno("Disconnect Google Drive", "Remove saved Google Drive authorization from this laptop?"):
            self.engine.drive.disconnect()
            self.engine.audit.record("DRIVE_DISCONNECTED", "success", source="Google Drive")
            self.refresh_all()

    def _save_preferences(self) -> None:
        try:
            lookback = max(1, min(365, int(self.var_lookback.get())))
        except ValueError:
            messagebox.showerror("Invalid Value", "Lookback days must be a whole number (1–365).")
            return
        self.settings.expected_gmail_account = self.var_expected_email.get().strip()
        self.settings.gmail_lookback_days = lookback
        self.settings.include_drive_shared_with_me = bool(self.var_shared_with_me.get())
        self.settings.auto_backup_on_sync = bool(self.var_auto_backup.get())
        save_settings(self.paths, self.settings)
        self.refresh_all()
        messagebox.showinfo("Saved", "Preferences saved successfully.")

    def _enable_windows_scheduler(self) -> None:
        ok, msg = install_scheduled_task(self.paths.root, self.settings.sync_interval_minutes)
        self.refresh_all()
        if ok:
            messagebox.showinfo("Scheduled Sync Enabled", msg)
        else:
            messagebox.showerror("Task Scheduler Error", msg)

    def _disable_windows_scheduler(self) -> None:
        ok, msg = remove_scheduled_task()
        self.refresh_all()
        if ok:
            messagebox.showinfo("Scheduled Sync Removed", msg)
        else:
            messagebox.showerror("Task Scheduler Error", msg)

    # ---------------- PHASE 2 ACTION HANDLERS ----------------
    def _require_client_period(self) -> Optional[tuple]:
        cid = self._get_selected_client_id()
        rp = self.selected_period_var.get()
        fy = self.selected_fy_var.get()
        if not cid or not rp:
            messagebox.showinfo("Select Client & Period", "Please select an Active Client and Return Period in the top bar.")
            return None
        return cid, fy, rp

    def _on_extract_phase2(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            res = self.phase2.extractor.extract_for_client_period(client, rp)
            self.refresh_all()
            messagebox.showinfo(
                "Extraction Completed",
                f"Client: {client['client_name']} ({rp})\n\n"
                f"Sales: {res['counts']['SALES']}\n"
                f"Purchase: {res['counts']['PURCHASE']}\n"
                f"Expenses: {res['counts']['EXPENSE']}\n"
                f"Fixed Assets: {res['counts']['FIXED_ASSET']}\n"
                f"Bank Txns: {res['counts']['BANK_TXNS']}\n\n"
                f"Excel files exported to 03_PROCESSED_DATA.",
            )
        except Exception as exc:
            messagebox.showerror("Extraction Error", str(exc))

    def _open_gst_review_report(self) -> None:
        from .gst_validator import _write_review_workbook
        out_path = self.paths.reports_dir / "GST_REVIEW_REPORT.xlsx"
        if not out_path.exists():
            all_issues = self.engine.db.get_gst_validation_issues()
            out_path = _write_review_workbook(out_path, all_issues, "All Clients")
        _open_path(out_path)

    def _on_validate_gst(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            res = self.phase2.validator.validate_client_period(client, rp)
            self.refresh_all()
            messagebox.showinfo(
                "Validation Complete",
                f"Total Issues: {res['total_issues']} (Errors: {res['errors']}, Warnings: {res['warnings']})\n\n"
                f"Review Report saved to:\n{res['client_report']}",
            )
        except Exception as exc:
            messagebox.showerror("Validation Error", str(exc))

    def _on_import_reconcile_2b(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        f = filedialog.askopenfilename(
            title=f"Select Official GSTR-2B File (.json or .xlsx) for {cid} ({rp})",
            filetypes=[("GSTR-2B Files", "*.json *.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not f:
            return
        try:
            client = self.phase2._get_client(cid)
            imported = self.phase2.reconciler.import_gstr2b_file(client, rp, f)
            rec = self.phase2.reconciler.reconcile(client, rp)
            self.refresh_all()
            st = rec["stats"]
            messagebox.showinfo(
                "GSTR-2B Reconciliation Complete",
                f"Imported {imported} GSTR-2B invoice(s) for {client['client_name']} ({rp}).\n\n"
                f"Matched: {st['Matched']}\n"
                f"Books Only: {st['Books Only (Not in GSTR-2B)']}\n"
                f"GSTR-2B Only: {st['GSTR-2B Only (Not in Books)']}\n"
                f"GSTIN Mismatch: {st['GSTIN Mismatch']}\n"
                f"Value/Tax Diff: {st['Taxable Value Difference'] + st['Tax Amount Difference']}\n\n"
                f"Report saved:\n{rec['report_path']}",
            )
        except Exception as exc:
            messagebox.showerror("GSTR-2B Reconciliation Error", str(exc))

    def _on_draft_gstr1(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            res = self.phase2.returns.prepare_gstr1(client, rp)
            self.refresh_all()
            messagebox.showinfo(
                "GSTR-1 Draft Ready",
                f"Prepared GSTR-1 draft for {client['client_name']} ({rp}) with {res['record_count']} outward invoice(s).\n\n"
                f"Excel Draft:\n{res['excel_path']}\n\n"
                f"Upload JSON (validate in official GST Offline Tool first!):\n{res['json_path']}\n\n"
                "No upload or filing has been performed.",
            )
        except Exception as exc:
            messagebox.showerror("GSTR-1 Error", str(exc))

    def _on_draft_gstr3b(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            res = self.phase2.returns.prepare_gstr3b(client, rp)
            self.refresh_all()
            messagebox.showinfo(
                "GSTR-3B Draft Ready",
                f"Prepared conservative GSTR-3B draft for {client['client_name']} ({rp}).\n\n"
                f"Uncertain ITC held back for CA review: {res['uncertain_itc_count']} invoice(s).\n\n"
                f"Excel Draft:\n{res['excel_path']}\n\n"
                "No tax payment or filing has been performed.",
            )
        except Exception as exc:
            messagebox.showerror("GSTR-3B Error", str(exc))

    def _on_draft_gstr9(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, fy, _rp = cp
        try:
            client = self.phase2._get_client(cid)
            res = self.phase2.returns.prepare_gstr9(client, fy)
            self.refresh_all()
            messagebox.showinfo(
                "GSTR-9 Annual Draft Ready",
                f"Annual summary created for {client['client_name']} ({fy}).\n\n"
                f"{res['applicability_note']}\n\n"
                f"Excel Draft:\n{res['excel_path']}",
            )
        except Exception as exc:
            messagebox.showerror("GSTR-9 Error", str(exc))

    def _on_run_phase2_workflow(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            res = self.phase2.run_monthly_workflow(cid, rp)
            self.refresh_all()
            self.notebook.select(self.tab_gst)
            messagebox.showinfo(
                "Monthly Workflow Draft Complete (Awaiting Approval)",
                f"Client: {res['client_name']} ({rp})\n"
                f"Extracted: {res['extraction']['counts']}\n"
                f"Validation Issues: {res['validation']['total_issues']} (Errors: {res['validation']['errors']})\n"
                f"GSTR-2B Recon: {res['reconciliation']['recon_status'] if res['reconciliation'] else 'No 2B file found'}\n\n"
                f"Portal Checklist:\n{res['checklist_path']}\n\n"
                "STOPPED AT HUMAN APPROVAL GATE — nothing uploaded or filed.",
            )
        except Exception as exc:
            messagebox.showerror("Workflow Error", str(exc))

    def _on_approve_gst_issue(self) -> None:
        sel = self.tree_gst_issues.selection()
        if not sel:
            return
        for iid in sel:
            self.engine.db.update_gst_issue_approval(int(iid), "Approved by CA")
        self.refresh_all()

    def _on_approve_return(self) -> None:
        sel = self.tree_gst_status.selection()
        if not sel:
            messagebox.showinfo("Select Return", "Select a return row in the GST Status table first.")
            return
        st = self._gst_status_cache.get(sel[0])
        if not st:
            return
        who = simpledialog.askstring("CA Approval", f"Enter approver name to approve {st['return_type']} ({st['return_period']}):", initialvalue="CA Partner")
        if not who:
            return
        self.phase2.portal.record_approval(st["client_id"], st["financial_year"], st["return_period"], st["return_type"], who)
        self.engine.audit.record("GST_APPROVED", "success", client_id=st["client_id"], details=f"{st['return_type']} {st['return_period']} approved by {who}")
        self.refresh_all()

    def _on_confirm_uploaded(self) -> None:
        sel = self.tree_gst_status.selection()
        if not sel:
            messagebox.showinfo("Select Return", "Select a return row first.")
            return
        st = self._gst_status_cache.get(sel[0])
        if not st:
            return
        ref = simpledialog.askstring("Confirm Portal Upload", "Enter GST Portal upload Reference ID / Status note:")
        if ref is None:
            return
        self.phase2.portal.confirm_portal_upload(st["client_id"], st["financial_year"], st["return_period"], st["return_type"], ref)
        self.engine.audit.record("GST_UPLOAD_CONFIRMED", "success", client_id=st["client_id"], details=f"{st['return_type']} {st['return_period']} Ref={ref}")
        self.refresh_all()

    def _on_confirm_filed(self) -> None:
        sel = self.tree_gst_status.selection()
        if not sel:
            messagebox.showinfo("Select Return", "Select a return row first.")
            return
        st = self._gst_status_cache.get(sel[0])
        if not st:
            return
        arn = simpledialog.askstring("Confirm Return Filed", "Enter official ARN from gst.gov.in after DSC/EVC filing:")
        if not arn:
            return
        self.phase2.portal.confirm_return_filed(st["client_id"], st["financial_year"], st["return_period"], st["return_type"], arn)
        self.engine.audit.record("GST_FILED_CONFIRMED", "success", client_id=st["client_id"], details=f"{st['return_type']} {st['return_period']} ARN={arn}")
        self.refresh_all()

    # ---------------- PHASE 3 (TALLY) & PHASE 4 (BANK) HANDLERS ----------------
    def _on_save_tally_cfg(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, fy, _rp = cp
        try:
            port = int(self.var_tally_port.get().strip())
        except ValueError:
            messagebox.showerror("Invalid Port", "Port must be a number (e.g., 9000).")
            return
        self.tally_mgr.save_connection_settings(
            scope_id=cid,
            host=self.var_tally_host.get().strip(),
            port=port,
            tally_company_name=self.var_tally_co.get().strip(),
            financial_year=fy,
        )
        messagebox.showinfo("Saved", f"TallyPrime mapping saved for {cid}.")

    def _on_test_tally(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, _rp = cp
        res = self.tally_mgr.test_connection(cid)
        if res["connected"]:
            names = ", ".join(c["name"] for c in res["open_companies"]) or "(none open)"
            self.lbl_tally_conn.configure(text=f"✔ Connected ({res['host']}:{res['port']}) | Open companies: {names}", fg=SUCCESS)
            messagebox.showinfo("TallyPrime Connected", f"Installed: {res['installed']}\nRunning: {res['process_running']}\nOpen companies:\n{names}")
        else:
            self.lbl_tally_conn.configure(text=f"✖ Not connected | Installed: {res['installed']} | Running: {res['process_running']}", fg=DANGER)
            messagebox.showwarning("TallyPrime Not Reachable", f"Installed: {res['installed']}\nRunning: {res['process_running']}\n\n{res['error']}")

    def _on_map_ledgers_dialog(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, _rp = cp
        win = tk.Toplevel(self)
        win.title(f"Ledger Mappings — {cid}")
        win.configure(bg=BG_CARD)
        win.geometry("560x540")
        win.transient(self)
        win.grab_set()
        existing = self.tally_mgr.get_ledger_mappings(cid)
        tk.Label(win, text=f"Map Exact Tally Ledger Names for {cid} (leave blank if unused):", bg=BG_CARD, fg=PRIMARY, font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=14, pady=(12, 6))
        canvas = tk.Canvas(win, bg=BG_CARD, highlightthickness=0)
        sb = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
        frm = tk.Frame(canvas, bg=BG_CARD)
        frm.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=frm, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        vars_map: Dict[str, tk.StringVar] = {}
        for idx, (k, grp, tax) in enumerate(LEDGER_MAPPING_KEYS):
            tk.Label(frm, text=f"{k} ({grp})", bg=BG_CARD, font=("Segoe UI", 8)).grid(row=idx, column=0, sticky="w", padx=10, pady=3)
            v = tk.StringVar(value=existing.get(k, {}).get("ledger_name", ""))
            vars_map[k] = v
            ttk.Entry(frm, textvariable=v, width=32).grid(row=idx, column=1, sticky="w", padx=6, pady=3)
        canvas.pack(side="left", fill="both", expand=True, padx=(8, 0))
        sb.pack(side="right", fill="y")

        def save_maps():
            for k, grp, tax in LEDGER_MAPPING_KEYS:
                val = vars_map[k].get().strip()
                if val:
                    self.tally_mgr.set_ledger_mapping(cid, k, val, grp, tax)
            win.destroy()
            messagebox.showinfo("Saved", f"Ledger mappings saved for {cid}.")
            self.refresh_all()

        ttk.Button(win, text="Save Mappings", style="Primary.TButton", command=save_maps).pack(pady=10)

    def _on_prepare_tally_vouchers(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            res = self.tally_mgr.prepare_vouchers_from_extracted(cid, rp)
            self.refresh_all()
            messagebox.showinfo("Vouchers Prepared", f"Queued: {res['created']} | Already imported: {res['skipped_existing']}\n\nReview validation status and preview XML before approving.")
        except Exception as exc:
            messagebox.showerror("Prepare Error", str(exc))

    def _on_preview_voucher_xml(self) -> None:
        sel = self.tree_tally_vch.selection()
        if not sel:
            return
        v = self._tally_vch_cache.get(sel[0])
        if not v:
            return
        win = tk.Toplevel(self)
        win.title(f"Voucher Preview — {v['voucher_type']} #{v['voucher_number']}")
        win.geometry("760x520")
        txt = tk.Text(win, wrap="none", font=("Consolas", 9))
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", f"Lines:\n{v['lines_json']}\n\nValidation: {v['validation_status']}\n{v['validation_errors']}\n\nTally XML:\n{v['xml_payload'] or '(XML blocked until validation passes)'}")
        txt.configure(state="disabled")

    def _on_approve_tally_voucher(self) -> None:
        sel = self.tree_tally_vch.selection()
        if not sel:
            messagebox.showinfo("Select Voucher", "Select one or more vouchers to approve.")
            return
        who = simpledialog.askstring("Human Approval Required", "Enter approver name (e.g., CA Partner):", initialvalue="CA Partner")
        if not who:
            return
        ok_cnt = 0
        errs = []
        for iid in sel:
            ok, msg = self.tally_mgr.approve_voucher(int(iid), who)
            if ok:
                ok_cnt += 1
            else:
                errs.append(msg)
        self.refresh_all()
        if errs:
            messagebox.showwarning("Approval Partial", f"Approved: {ok_cnt}\nBlocked:\n- " + "\n- ".join(errs[:5]))
        else:
            messagebox.showinfo("Approved", f"Approved {ok_cnt} voucher(s) for TallyPrime import.")

    def _on_reject_tally_voucher(self) -> None:
        sel = self.tree_tally_vch.selection()
        if not sel:
            messagebox.showinfo("Select Voucher", "Select one or more vouchers to reject.")
            return
        who = simpledialog.askstring("Reject Voucher", "Enter reviewer name (e.g., CA Partner):", initialvalue="CA Partner")
        if not who:
            return
        reason = simpledialog.askstring("Rejection Reason", "Why are you rejecting the selected voucher(s)?")
        if reason is None:
            return
        ok_cnt = 0
        errs = []
        for iid in sel:
            ok, msg = self.tally_mgr.reject_voucher(int(iid), reason=reason, rejected_by=who)
            if ok:
                ok_cnt += 1
            else:
                errs.append(msg)
        self.refresh_all()
        msg = f"Rejected: {ok_cnt} voucher(s).\nLogged to 06_TALLY_ERRORS\\TALLY_CONSOLIDATED_ERRORS.xlsx and client 09_PROCESSED_RECORDS."
        if errs:
            msg += "\n\nSkipped:\n- " + "\n- ".join(errs[:5])
        messagebox.showinfo("Rejection Logged", msg)

    def _on_import_tally(self, retry_only: bool) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            res = self.tally_mgr.import_approved_vouchers(cid, rp, retry_failed_only=retry_only)
            self.refresh_all()
            if res.get("error"):
                messagebox.showerror("Tally Import Blocked", res["error"])
            else:
                messagebox.showinfo(
                    "Tally Import Finished",
                    f"Company: {res.get('company')}\nImported: {res['imported']}\nFailed: {res['failed']}\nBlocked: {res['blocked']}\n\nReports updated in 09_PROCESSED_RECORDS and 06_TALLY_ERRORS.",
                )
        except Exception as exc:
            messagebox.showerror("Import Error", str(exc))

    def _on_add_bank_account(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, _rp = cp
        bank = simpledialog.askstring("Bank Name", "Bank Name (e.g., HDFC Bank):")
        if not bank:
            return
        acct_no = simpledialog.askstring("Account Number", "Account Number (stored MASKED as XXXX1234):")
        if not acct_no:
            return
        ifsc = simpledialog.askstring("IFSC", "IFSC Code (optional):", initialvalue="")
        ledger = simpledialog.askstring("Tally Bank Ledger", "Exact Tally Bank Ledger Name (optional):")
        self.bank_proc.add_bank_account(cid, f"{bank} Account", bank, acct_no, ifsc or "", ledger or "")
        self.refresh_all()

    def _on_import_bank_stmt(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        f = filedialog.askopenfilename(
            title=f"Select Bank Statement for {cid} ({rp})",
            filetypes=[("Bank Statements", "*.xlsx *.xlsm *.csv *.pdf"), ("All files", "*.*")],
        )
        if not f:
            return
        acct_id = self._bank_acct_map.get(self.var_bank_acct.get())
        try:
            res = self.bank_proc.import_statement(cid, f, rp, bank_account_id=acct_id)
            self.refresh_all()
            if res["status"] == "duplicate":
                messagebox.showinfo("Duplicate Statement", res["message"])
            else:
                bal_txt = "BALANCED" if res["is_balanced"] == 1 else ("BALANCE MISMATCH!" if res["is_balanced"] == 0 else "Opening/Closing Missing")
                messagebox.showinfo(
                    "Statement Imported",
                    f"Extracted Rows: {res['rows_extracted']}\nDuplicates Flagged: {res['duplicates_flagged']}\n"
                    f"Balance Check: {bal_txt}\nUnreadable Pages: {res['unreadable_pages'] or 'None'}\n\nSaved to:\n{res['saved_path']}",
                )
        except Exception as exc:
            messagebox.showerror("Bank Import Error", str(exc))

    def _on_reconcile_bank(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, _rp = cp
        sel = self.tree_bank_stmts.selection()
        if not sel:
            messagebox.showinfo("Select Statement", "Select a bank statement row first.")
            return
        res = self.bank_recon.reconcile_statement(cid, int(sel[0]))
        self.refresh_all()
        if res.get("error"):
            messagebox.showerror("Reconciliation Error", res["error"])
        else:
            messagebox.showinfo("Reconciliation Complete", f"Status: {res['overall_status']}\n{res['stats']}\n\nReports saved to 09_PROCESSED_RECORDS and 07_BANK_STATEMENTS.")

    def _on_bank_to_tally(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, _rp = cp
        sel = self.tree_bank_stmts.selection()
        if not sel:
            return
        res = self.bank_recon.prepare_tally_vouchers_from_bank(cid, int(sel[0]))
        self.refresh_all()
        messagebox.showinfo("Bank Vouchers Queued", f"Queued: {res['created']}\nSkipped (unconfirmed): {res['skipped_unconfirmed']}\n\nGo to TallyPrime tab to preview and approve.")

    def _on_confirm_bank_entry(self) -> None:
        sel = self.tree_bank_entries.selection()
        if not sel:
            return
        cat = simpledialog.askstring("Confirm Category", "Category (e.g., Customer Receipts, Supplier Payments, Bank Charges, Rent):")
        if not cat:
            return
        ledger = simpledialog.askstring("Counterparty Ledger", "Exact Tally Ledger Name (optional):")
        self.bank_proc.confirm_classification(int(sel[0]), cat, ledger or "")
        self._refresh_bank_entries_table()

    def _on_manual_match_bank(self) -> None:
        sel = self.tree_bank_entries.selection()
        if not sel:
            return
        ref = simpledialog.askstring("Manual Match", "Enter reference / invoice / Tally voucher ID:")
        if not ref:
            return
        self.bank_recon.manual_match(int(sel[0]), "MANUAL", ref, f"Manually matched to {ref}")
        self._refresh_bank_entries_table()

    def _on_edit_expected_checklist(self) -> None:
        sel = self.tree_overview.selection()
        cid = sel[0] if sel else self._get_selected_client_id()
        if not cid:
            messagebox.showinfo("Select Client", "Please select a client row in the overview table (or the Active Client dropdown).")
            return
        client = next((c for c in self._clients_cache if c["client_id"] == cid), None)
        cname = client["client_name"] if client else cid
        current = {it["category_code"]: bool(it["expected_monthly"]) for it in self.overview_svc.get_expected_checklist(cid)}

        win = tk.Toplevel(self)
        win.title(f"Expected Monthly Documents — {cid} ({cname})")
        win.configure(bg=BG_CARD)
        win.geometry("400x310")
        win.transient(self)
        win.grab_set()
        tk.Label(
            win,
            text=f"Tick which documents {cname} must provide every month.\nUnticked categories will not be counted as 'Missing'.",
            bg=BG_CARD,
            fg=PRIMARY,
            font=("Segoe UI", 9, "bold"),
            justify="left",
        ).pack(anchor="w", padx=16, pady=(14, 10))

        chk_vars: Dict[str, tk.BooleanVar] = {}
        for code, label in DEFAULT_EXPECTED_CHECKLIST:
            v = tk.BooleanVar(value=current.get(code, False))
            chk_vars[code] = v
            ttk.Checkbutton(win, text=f"{label} ({code})", variable=v).pack(anchor="w", padx=22, pady=3)

        def save_checklist() -> None:
            required = {code for code, var in chk_vars.items() if var.get()}
            self.overview_svc.save_expected_checklist(cid, required)
            self.engine.audit.record("EXPECTED_CHECKLIST_UPDATED", "success", client_id=cid, details=f"Required: {sorted(required)}")
            win.destroy()
            self.refresh_all()
            messagebox.showinfo("Saved", f"Expected monthly documents updated for {cname}.")

        btn_f = tk.Frame(win, bg=BG_CARD)
        btn_f.pack(fill="x", padx=16, pady=14)
        ttk.Button(btn_f, text="Save Checklist", style="Primary.TButton", command=save_checklist).pack(side="right", padx=(8, 0))
        ttk.Button(btn_f, text="Cancel", style="Secondary.TButton", command=win.destroy).pack(side="right")

    def _on_export_ca_corrections(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            out_path = self.ca_corrections.export_corrections_sheet(client, rp, include_all=False)
            self.engine.audit.record("CA_CORRECTIONS_EXPORTED", "success", client_id=cid, details=str(out_path))
            if messagebox.askyesno(
                "Correction Sheet Ready",
                f"Exported records needing CA review for {client['client_name']} ({rp}):\n{out_path}\n\n"
                "Do not edit Record ID or Client ID columns.\nOpen the Excel file now?",
            ):
                _open_path(out_path)
        except Exception as exc:
            messagebox.showerror("Could Not Export Corrections", _friendly_error(exc))

    def _on_import_ca_corrections(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        f = filedialog.askopenfilename(
            title=f"Select Filled CA Corrections Excel for {cid} ({rp})",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not f:
            return
        who = simpledialog.askstring("Who Made These Corrections?", "Enter your name for the audit trail:", initialvalue="CA Partner")
        if not who:
            return
        try:
            client = self.phase2._get_client(cid)
            res = self.ca_corrections.import_corrections_sheet(client, f, who.strip())
            self.refresh_all()
            msg = (
                f"Updated records: {res['updated_records']}\n"
                f"Fields changed: {res['fields_changed']}\n\n"
                "Original source documents were NOT changed. All edits are logged in the audit trail."
            )
            if res["errors"]:
                msg += "\n\nItems skipped because of problems:\n- " + "\n- ".join(res["errors"][:8])
                messagebox.showwarning("Imported With Some Skipped Rows", msg)
            else:
                messagebox.showinfo("Corrections Imported", msg)
        except Exception as exc:
            messagebox.showerror("Could Not Import Corrections", _friendly_error(exc))

    def _on_reassign_review_doc(self) -> None:
        sel = self.tree_review.selection()
        if not sel:
            messagebox.showinfo("Select Document", "Select a row in the Review Required table first.")
            return
        iss = self._review_cache.get(sel[0])
        if not iss:
            return
        src_path = Path(iss.get("saved_path") or "")
        if not src_path.exists():
            messagebox.showwarning(
                "Original File Missing",
                "The saved file could not be found on disk, so it cannot be copied to another client.\n"
                f"Expected location:\n{src_path}",
            )
            return
        active_clients = self.engine.db.get_clients(active_only=True)
        if not active_clients:
            messagebox.showinfo("No Clients", "Please add an active client first in the Clients tab.")
            return

        win = tk.Toplevel(self)
        win.title("Reassign Document to Client (Safe Copy)")
        win.configure(bg=BG_CARD)
        win.geometry("470x290")
        win.transient(self)
        win.grab_set()
        tk.Label(
            win,
            text=(
                f"Document: {iss['original_filename']}\n"
                f"Currently under: {iss['client_name']}\n\n"
                "The original file will be KEPT safely where it is.\n"
                "A copy will be placed inside the chosen client's folder and logged."
            ),
            bg=BG_CARD,
            fg=TEXT_DARK,
            justify="left",
            wraplength=430,
        ).pack(anchor="w", padx=16, pady=(12, 10))

        frm = tk.Frame(win, bg=BG_CARD)
        frm.pack(fill="x", padx=16)
        tk.Label(frm, text="Target Client:", bg=BG_CARD).grid(row=0, column=0, sticky="w", pady=4)
        cl_labels = [f"{c['client_id']} — {c['client_name']}" for c in active_clients]
        v_cl = tk.StringVar(value=cl_labels[0])
        ttk.Combobox(frm, textvariable=v_cl, values=cl_labels, state="readonly", width=34).grid(row=0, column=1, padx=8, pady=4)

        tk.Label(frm, text="Month (MMMYY):", bg=BG_CARD).grid(row=1, column=0, sticky="w", pady=4)
        default_m = iss["detected_month"] if iss.get("detected_month") and len(iss["detected_month"]) == 5 else self.selected_period_var.get()
        v_mo = tk.StringVar(value=default_m)
        ttk.Entry(frm, textvariable=v_mo, width=14).grid(row=1, column=1, sticky="w", padx=8, pady=4)

        tk.Label(frm, text="Category Folder:", bg=BG_CARD).grid(row=2, column=0, sticky="w", pady=4)
        default_cat = iss.get("detected_category") if iss.get("detected_category") in MONTH_CATEGORY_FOLDERS else "08_REVIEW_REQUIRED"
        v_cat = tk.StringVar(value=default_cat)
        ttk.Combobox(frm, textvariable=v_cat, values=list(MONTH_CATEGORY_FOLDERS), state="readonly", width=26).grid(row=2, column=1, sticky="w", padx=8, pady=4)

        def do_reassign() -> None:
            try:
                target_cid = v_cl.get().split(" — ", 1)[0].strip()
                target_c = next(c for c in active_clients if c["client_id"] == target_cid)
                month_code = (v_mo.get() or "").strip().upper() or "UNKNOWN_MONTH"
                cat_code = v_cat.get().strip() or "08_REVIEW_REQUIRED"
                target_dir = self.engine.folder_mgr.get_target_directory(
                    target_c["client_id"], target_c["client_name"], month_code, cat_code
                )
                saved_path, saved_name = self.engine.folder_mgr.save_file_safely(
                    src_path, target_dir, iss["original_filename"]
                )
                fhash = compute_sha256(saved_path)
                ts = datetime.now().strftime("%Y%m%d%H%M%S")
                self.engine.db.insert_document({
                    "client_id": target_c["client_id"],
                    "client_name": target_c["client_name"],
                    "original_filename": iss["original_filename"],
                    "saved_filename": saved_name,
                    "saved_path": str(saved_path),
                    "source": f"{iss.get('source', 'Manual')} (Reassigned)",
                    "source_unique_id": f"{iss.get('source_id') or iss['id']}:reassign:{target_cid}:{ts}",
                    "source_location": f"Copied from {iss['client_name']} ({src_path})",
                    "file_hash": fhash,
                    "file_size": saved_path.stat().st_size,
                    "detected_category": cat_code,
                    "detected_month": month_code,
                    "invoice_number": iss.get("invoice_number", ""),
                    "needs_review": False,
                    "review_reason": f"Reassigned from {iss['client_name']} (original kept)",
                })
                self.engine.db.update_review_status(int(sel[0]), "Resolved")
                self.engine.audit.record(
                    "DOCUMENT_REASSIGNED",
                    "success",
                    source=iss.get("source", ""),
                    client_id=target_cid,
                    filename=iss["original_filename"],
                    details=f"Copied from '{iss['client_name']}' ({src_path}) to {saved_path}. Original kept untouched.",
                )
                self.engine.report_gen.generate()
                win.destroy()
                self.refresh_all()
                messagebox.showinfo(
                    "Document Reassigned Safely",
                    f"A copy was saved to:\n{saved_path}\n\n"
                    f"Original file was kept untouched at:\n{src_path}",
                )
            except Exception as exc:
                messagebox.showerror("Could Not Reassign Document", _friendly_error(exc))

        bfr = tk.Frame(win, bg=BG_CARD)
        bfr.pack(fill="x", padx=16, pady=14)
        ttk.Button(bfr, text="Copy & Reassign", style="Primary.TButton", command=do_reassign).pack(side="right", padx=(8, 0))
        ttk.Button(bfr, text="Cancel", style="Secondary.TButton", command=win.destroy).pack(side="right")

    def _on_export_gst_pdfs(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            pdfs = export_available_gst_pdfs(
                self.paths.gst_returns_dir, self.paths.reports_dir, cid, client["client_name"], fy, rp
            )
            if not pdfs:
                messagebox.showinfo(
                    "No Excel Drafts Found",
                    f"No generated Excel drafts were found yet for {client['client_name']} ({rp}).\n"
                    "Click Validate Data, Draft GSTR-1, Draft GSTR-3B, Draft GSTR-9, or Import GSTR-2B first.",
                )
                return
            self.engine.audit.record("GST_PDFS_EXPORTED", "success", client_id=cid, details=f"Exported {len(pdfs)} draft PDFs ({rp})")
            names = "\n".join(f"- {p.name}" for p in pdfs)
            if messagebox.askyesno(
                "Draft PDFs Created",
                f"Exported {len(pdfs)} PDF report(s) stamped 'Draft - not filed':\n{names}\n\n"
                "Excel files remain the editable versions.\nOpen the folder of the first PDF?",
            ):
                _open_path(pdfs[0].parent)
        except Exception as exc:
            messagebox.showerror("Could Not Export PDFs", _friendly_error(exc))

    def _on_export_bank_pdf(self) -> None:
        cp = self._require_client_period()
        if not cp:
            return
        cid, _fy, rp = cp
        try:
            client = self.phase2._get_client(cid)
            matches = [
                p for p in self.paths.bank_statements_dir.rglob(f"*{cid.upper()}*{rp.upper()}*RECON*.xlsx")
                if not p.name.startswith("~$")
            ]
            if not matches:
                matches = [
                    p for p in self.paths.reports_dir.rglob(f"*{cid.upper()}*{rp.upper()}*BANK*.xlsx")
                    if not p.name.startswith("~$")
                ]
            if not matches:
                messagebox.showinfo("No Bank Recon Excel", f"No bank reconciliation Excel report found yet for {client['client_name']} ({rp}). Run 'Reconcile Selected' first.")
                return
            latest = max(matches, key=lambda p: p.stat().st_mtime)
            pdf = export_bank_recon_pdf(latest, client["client_name"], rp)
            self.engine.audit.record("BANK_PDF_EXPORTED", "success", client_id=cid, details=str(pdf))
            if messagebox.askyesno("Bank Recon PDF Ready", f"Saved (stamped 'Draft - not filed'):\n{pdf}\n\nOpen it now?"):
                _open_path(pdf)
        except Exception as exc:
            messagebox.showerror("Could Not Export Bank PDF", _friendly_error(exc))

    def _on_import_whatsapp_files(self) -> None:
        sel = self.tree_clients.selection()
        cid = sel[0] if sel else self._get_selected_client_id()
        if not cid:
            messagebox.showinfo("Select Client", "Please select a client row first to import saved WhatsApp files.")
            return
        client = next((c for c in self._clients_cache if c["client_id"] == cid), None)
        if not client:
            messagebox.showwarning("Client Not Found", f"Client '{cid}' was not found in the active client list.")
            return

        files = filedialog.askopenfilenames(
            title=f"Select Saved WhatsApp Files for {client['client_name']} ({cid})",
            filetypes=[
                ("Supported Documents", "*.pdf *.xlsx *.xlsm *.xls *.csv *.docx *.doc *.png *.jpg *.jpeg *.tif *.tiff *.bmp *.webp *.txt"),
                ("All files", "*.*"),
            ],
        )
        if not files:
            return

        summary = SyncSummary()
        first_email = (client.get("email_address") or "").split(",")[0].strip()
        for fpath in files:
            p = Path(fpath)
            try:
                fhash = compute_sha256(p)
                mtime = datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds")
                item = CollectedItem(
                    source="WhatsApp manual",
                    source_unique_id=f"whatsapp_manual:{cid}:{fhash}",
                    source_message_id=fhash[:24],
                    source_attachment_id="",
                    source_location=f"WhatsApp manual import for {cid} ({client['client_name']})",
                    source_date=mtime,
                    original_filename=p.name,
                    temp_file_path=p,
                    sender_email=first_email,
                    email_subject=f"{cid} {client['client_name']}",
                    file_size=p.stat().st_size,
                )
                self.engine.process_collected_item(item, [client], summary)
            except Exception as exc:
                summary.failed += 1
                summary.errors.append(f"{p.name}: {_friendly_error(exc)}")

        self.engine.report_gen.generate()
        self.engine.audit.record(
            "WHATSAPP_MANUAL_IMPORT",
            "success" if summary.failed == 0 else "partial",
            source="WhatsApp manual",
            client_id=cid,
            details=f"Files={len(files)} | Saved={summary.downloaded} | Duplicates={summary.duplicates} | Review={summary.review_flagged} | Failed={summary.failed}",
        )
        self.refresh_all()
        msg = (
            f"Client: {client['client_name']} ({cid})\n"
            f"Source recorded as: WhatsApp manual\n\n"
            f"Saved: {summary.downloaded}\n"
            f"Duplicates skipped: {summary.duplicates}\n"
            f"Sent to Review Required: {summary.review_flagged}\n"
            f"Failed: {summary.failed}"
        )
        if summary.errors:
            msg += "\n\nIssues:\n- " + "\n- ".join(summary.errors[:6])
            messagebox.showwarning("WhatsApp Import Finished With Warnings", msg)
        else:
            messagebox.showinfo("WhatsApp Files Imported", msg)

    def _on_close(self) -> None:
        if self._auto_sync_after_id is not None:
            self.after_cancel(self._auto_sync_after_id)
        self.destroy()


def launch_gui(engine: SyncEngine) -> None:
    engine.initialize_environment()
    app = CAOfficeApp(engine)
    app.mainloop()
