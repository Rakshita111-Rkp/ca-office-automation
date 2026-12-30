"""Excel Review Report generator (08_REPORTS/REVIEW_REPORT.xlsx)."""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import AppPaths, CATEGORY_LABELS, REVIEW_REPORT_COLUMNS
from .database import Database


class ReviewReportGenerator:
    """Generates a clean, formatted Excel review report from SQLite review_issues."""

    def __init__(self, paths: AppPaths, db: Database) -> None:
        self.paths = paths
        self.db = db

    def generate(self) -> Path:
        self.paths.reports_dir.mkdir(parents=True, exist_ok=True)
        out_path = self.paths.review_report_file

        issues: List[Dict] = self.db.get_review_issues()
        stats = self.db.get_dashboard_stats()

        wb = openpyxl.Workbook()

        # Summary Sheet
        summary = wb.active
        summary.title = "SUMMARY"
        summary["A1"] = "CA OFFICE DOCUMENT AUTOMATION — REVIEW SUMMARY"
        summary["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
        summary_rows = [
            ("Last Successful Sync", stats["last_successful_sync"]),
            ("Active Clients", stats["active_clients"]),
            ("Total Downloaded Documents", stats["downloaded_count"]),
            ("Duplicates Prevented", stats["duplicate_count"]),
            ("Failed Downloads", stats["failed_count"]),
            ("Documents Requiring Review (Pending)", stats["review_count"]),
            ("Unidentified Documents", stats["unidentified_count"]),
        ]
        summary.append([])
        summary.append(["Metric", "Value"])
        summary["A3"].font = Font(bold=True, color="FFFFFF")
        summary["B3"].font = Font(bold=True, color="FFFFFF")
        for cell_ref in ("A3", "B3"):
            summary[cell_ref].fill = PatternFill("solid", fgColor="1F4E78")
            summary[cell_ref].alignment = Alignment(horizontal="left", vertical="center")
        for label, val in summary_rows:
            summary.append([label, val])
        summary.column_dimensions["A"].width = 42
        summary.column_dimensions["B"].width = 30

        # Review Items Sheet (exact requested columns first)
        ws = wb.create_sheet(title="REVIEW_REPORT")
        ws.append(REVIEW_REPORT_COLUMNS)

        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Calibri", size=10)
        thin = Side(border_style="thin", color="D0D7DE")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for col_idx in range(1, len(REVIEW_REPORT_COLUMNS) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        ws.row_dimensions[1].height = 30

        pending_fill = PatternFill("solid", fgColor="FFF3CD")
        resolved_fill = PatternFill("solid", fgColor="D1E7DD")
        error_fill = PatternFill("solid", fgColor="F8D7DA")

        for row_idx, item in enumerate(issues, start=2):
            cat_raw = item.get("detected_category", "") or ""
            cat_display = CATEGORY_LABELS.get(cat_raw, cat_raw)
            row_values = [
                item.get("client_name", "UNIDENTIFIED"),
                item.get("original_filename", ""),
                item.get("source", ""),
                cat_display,
                item.get("detected_month", ""),
                item.get("issue", ""),
                item.get("reason", ""),
                item.get("review_status", "Pending Review"),
                item.get("invoice_number", ""),
                item.get("saved_path", ""),
                item.get("source_id", ""),
                item.get("created_at", ""),
            ]
            ws.append(row_values)

            status_val = str(row_values[7]).lower()
            for col_idx in range(1, len(REVIEW_REPORT_COLUMNS) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.font = body_font
                c.border = border
                c.alignment = Alignment(vertical="center", wrap_text=True)
                if col_idx == 8:
                    if "resolved" in status_val or "verified" in status_val:
                        c.fill = resolved_fill
                    elif "fail" in status_val or "error" in status_val:
                        c.fill = error_fill
                    else:
                        c.fill = pending_fill

        widths = [26, 32, 22, 20, 15, 26, 48, 16, 18, 52, 28, 22]
        for col_idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = w

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(REVIEW_REPORT_COLUMNS))}{max(1, ws.max_row)}"

        # Make REVIEW_REPORT the active sheet when opened
        wb.active = wb.sheetnames.index("REVIEW_REPORT")
        try:
            wb.save(out_path)
        except PermissionError:
            # Excel may have REVIEW_REPORT.xlsx open; save a timestamped copy without crashing
            alt_path = self.paths.reports_dir / "REVIEW_REPORT_LATEST.xlsx"
            wb.save(alt_path)
            return alt_path
        return out_path
