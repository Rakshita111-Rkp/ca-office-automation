"""Block 3: Read-only PDF draft reports generated from existing Excel workbooks.

Excel files remain the editable master versions.
Every PDF page carries a visible "Draft - not filed" stamp in both header and footer.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any, List, Optional

import openpyxl
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

DRAFT_STAMP = "Draft - not filed"
_PRIMARY = colors.HexColor("#1B4F72")
_DANGER = colors.HexColor("#B03A2E")
_LIGHT = colors.HexColor("#F4F6F9")
_BORDER = colors.HexColor("#CBD5E1")
_TEXT = colors.HexColor("#1F2937")


def _esc(val: Any) -> str:
    s = "" if val is None else str(val)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _draw_chrome(canvas, doc, title: str, subtitle: str) -> None:
    canvas.saveState()
    w, h = landscape(A4)

    # Top bar
    canvas.setFillColor(_PRIMARY)
    canvas.rect(0, h - 18 * mm, w, 18 * mm, stroke=0, fill=1)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 11)
    canvas.drawString(12 * mm, h - 8.5 * mm, title[:95])
    canvas.setFont("Helvetica", 8)
    canvas.drawString(12 * mm, h - 13.8 * mm, subtitle[:120])

    # Prominent "Draft - not filed" pill top-right
    pill_w, pill_h = 44 * mm, 8.5 * mm
    canvas.setFillColor(_DANGER)
    canvas.roundRect(w - 12 * mm - pill_w, h - 13.2 * mm, pill_w, pill_h, 2 * mm, stroke=0, fill=1)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawCentredString(w - 12 * mm - pill_w / 2, h - 10.2 * mm, DRAFT_STAMP)

    # Footer
    canvas.setStrokeColor(_BORDER)
    canvas.line(12 * mm, 11 * mm, w - 12 * mm, 11 * mm)
    canvas.setFillColor(_DANGER)
    canvas.setFont("Helvetica-Bold", 8)
    canvas.drawString(12 * mm, 6.5 * mm, DRAFT_STAMP)
    canvas.setFillColor(colors.HexColor("#5D6D7E"))
    canvas.setFont("Helvetica", 7.5)
    ts = datetime.now().strftime("%d-%b-%Y %H:%M")
    canvas.drawString(48 * mm, 6.5 * mm, f"Generated {ts} | For CA review only — Excel file is the editable version.")
    canvas.drawRightString(w - 12 * mm, 6.5 * mm, f"Page {doc.page}")
    canvas.restoreState()


def export_excel_to_draft_pdf(
    xlsx_path: Path | str,
    pdf_path: Optional[Path | str] = None,
    title: str = "CA Office Draft Report",
    subtitle: str = "",
    max_cols_per_table: int = 12,
    max_rows_per_sheet: int = 400,
) -> Path:
    """Render an existing .xlsx workbook into a read-only landscape PDF stamped 'Draft - not filed'."""
    src = Path(xlsx_path)
    if not src.exists():
        raise FileNotFoundError(f"Source Excel workbook not found: {src}")

    out = Path(pdf_path) if pdf_path else src.with_suffix(".pdf")
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.load_workbook(str(src), data_only=True, read_only=True)
    styles = getSampleStyleSheet()
    sheet_hdr_style = ParagraphStyle(
        "SheetHdr", parent=styles["Heading2"], fontSize=11, textColor=_PRIMARY, spaceBefore=4, spaceAfter=6
    )
    cell_style = ParagraphStyle("Cell", parent=styles["Normal"], fontSize=6.8, leading=8.2, textColor=_TEXT)
    hdr_cell_style = ParagraphStyle("HdrCell", parent=styles["Normal"], fontSize=7, leading=8.4, textColor=colors.white)
    note_style = ParagraphStyle("Note", parent=styles["Normal"], fontSize=7.5, textColor=_DANGER, spaceBefore=4)

    story: List[Any] = []
    usable_w = landscape(A4)[0] - 24 * mm

    try:
        non_empty_sheets = 0
        for sname in wb.sheetnames:
            ws = wb[sname]
            raw_rows: List[List[Any]] = []
            truncated = False
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if r_idx > max_rows_per_sheet + 1:
                    truncated = True
                    break
                if any(v is not None and str(v).strip() != "" for v in row):
                    raw_rows.append(list(row[:max_cols_per_table]))

            if not raw_rows:
                continue
            if non_empty_sheets > 0:
                story.append(PageBreak())
            non_empty_sheets += 1

            story.append(Paragraph(f"Sheet: {_esc(sname)} &nbsp;&nbsp;<font color='#B03A2E'>[{DRAFT_STAMP}]</font>", sheet_hdr_style))

            ncols = max(len(r) for r in raw_rows)
            if ncols == 0:
                continue
            col_w = usable_w / ncols

            data: List[List[Any]] = []
            for r_i, r in enumerate(raw_rows):
                padded = list(r) + [""] * (ncols - len(r))
                st = hdr_cell_style if r_i == 0 else cell_style
                data.append([Paragraph(_esc(v)[:180], st) for v in padded])

            tbl = Table(data, colWidths=[col_w] * ncols, repeatRows=1)
            tbl.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), _PRIMARY),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, _LIGHT]),
                        ("GRID", (0, 0), (-1, -1), 0.35, _BORDER),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 3),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                        ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                    ]
                )
            )
            story.append(tbl)
            if truncated:
                story.append(Paragraph(f"Note: Showing first {max_rows_per_sheet} rows. Open the Excel file for all rows.", note_style))

        if not story:
            story.append(Paragraph(f"No data rows found in {_esc(src.name)}. [{DRAFT_STAMP}]", note_style))
    finally:
        wb.close()

    doc = SimpleDocTemplate(
        str(out),
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=22 * mm,
        bottomMargin=15 * mm,
        title=f"{title} ({DRAFT_STAMP})",
    )
    sub = subtitle or f"Source Excel: {src.name}"
    doc.build(
        story,
        onFirstPage=lambda c, d: _draw_chrome(c, d, title, sub),
        onLaterPages=lambda c, d: _draw_chrome(c, d, title, sub),
    )
    return out


def export_gst_review_pdf(xlsx_path: Path | str, client_name: str, period: str) -> Path:
    return export_excel_to_draft_pdf(
        xlsx_path,
        title=f"GST Review Report — {client_name}",
        subtitle=f"Period: {period} | {DRAFT_STAMP} | Source: {Path(xlsx_path).name}",
    )


def export_gstr1_summary_pdf(xlsx_path: Path | str, client_name: str, period: str) -> Path:
    return export_excel_to_draft_pdf(
        xlsx_path,
        title=f"GSTR-1 Summary Draft — {client_name}",
        subtitle=f"Period: {period} | {DRAFT_STAMP} | Source: {Path(xlsx_path).name}",
    )


def export_gstr3b_working_pdf(xlsx_path: Path | str, client_name: str, period: str) -> Path:
    return export_excel_to_draft_pdf(
        xlsx_path,
        title=f"GSTR-3B Working Draft — {client_name}",
        subtitle=f"Period: {period} | {DRAFT_STAMP} | Source: {Path(xlsx_path).name}",
    )


def export_gstr9_draft_pdf(xlsx_path: Path | str, client_name: str, fy: str) -> Path:
    return export_excel_to_draft_pdf(
        xlsx_path,
        title=f"GSTR-9 Annual Draft — {client_name}",
        subtitle=f"Financial Year: {fy} | {DRAFT_STAMP} | Source: {Path(xlsx_path).name}",
    )


def export_gstr2b_recon_pdf(xlsx_path: Path | str, client_name: str, period: str) -> Path:
    return export_excel_to_draft_pdf(
        xlsx_path,
        title=f"GSTR-2B Reconciliation — {client_name}",
        subtitle=f"Period: {period} | {DRAFT_STAMP} | Source: {Path(xlsx_path).name}",
    )


def export_bank_recon_pdf(xlsx_path: Path | str, client_name: str, period: str) -> Path:
    return export_excel_to_draft_pdf(
        xlsx_path,
        title=f"Bank Reconciliation Report — {client_name}",
        subtitle=f"Period: {period} | {DRAFT_STAMP} | Source: {Path(xlsx_path).name}",
    )


def export_available_gst_pdfs(gst_returns_dir: Path, reports_dir: Path, client_id: str, client_name: str, fy: str, period: str) -> List[Path]:
    """Find existing Excel drafts for a client/period (and FY GSTR-9) and export matching draft PDFs."""
    rp = period.upper()
    cid_u = client_id.upper()
    exported: List[Path] = []

    candidates = [
        (f"*{cid_u}*{rp}*REVIEW_REPORT*.xlsx", export_gst_review_pdf, rp),
        (f"*{cid_u}*{rp}*GSTR1*DRAFT*.xlsx", export_gstr1_summary_pdf, rp),
        (f"*{cid_u}*{rp}*GSTR3B*DRAFT*.xlsx", export_gstr3b_working_pdf, rp),
        (f"*{cid_u}*{rp}*2B*RECON*.xlsx", export_gstr2b_recon_pdf, rp),
        (f"*{cid_u}*{fy}*GSTR9*.xlsx", export_gstr9_draft_pdf, fy),
    ]
    search_roots = [gst_returns_dir, reports_dir]
    seen: set[Path] = set()
    for pattern, fn, label in candidates:
        for root in search_roots:
            if not root.exists():
                continue
            for match in root.rglob(pattern):
                if match in seen or match.name.startswith("~$"):
                    continue
                seen.add(match)
                exported.append(fn(match, client_name, label))
                break
    return exported
