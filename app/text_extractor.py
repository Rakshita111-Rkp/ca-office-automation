"""Document text and metadata extraction for PDF, Excel, Word, CSV, and Image files.

Runs 100% locally. Never uploads client documents to any external service.
"""

from __future__ import annotations

import csv
import shutil
import subprocess
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional

from pypdf import PdfReader
from PIL import Image, ExifTags
import openpyxl
from docx import Document as DocxDocument


@dataclass
class ExtractionResult:
    """Result of reading text and metadata from a local document."""

    text: str = ""
    readable: bool = True
    is_scanned_or_image: bool = False
    error_reason: str = ""
    metadata: Dict[str, str] = field(default_factory=dict)
    page_count: int = 0
    ocr_used: bool = False


def _find_tesseract_exe() -> Optional[str]:
    found = shutil.which("tesseract")
    if found:
        return found
    for candidate in (
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def _try_tesseract_ocr(image_path: Path) -> str:
    exe = _find_tesseract_exe()
    if not exe:
        return ""
    try:
        proc = subprocess.run(
            [exe, str(image_path), "stdout", "--psm", "6"],
            capture_output=True,
            text=True,
            timeout=25,
            check=False,
        )
        if proc.returncode == 0:
            return proc.stdout.strip()
    except Exception:
        pass
    return ""


def _extract_pdf(file_path: Path) -> ExtractionResult:
    result = ExtractionResult()
    try:
        reader = PdfReader(str(file_path))
        if reader.is_encrypted:
            try:
                dec = reader.decrypt("")
                if dec == 0:
                    return ExtractionResult(
                        readable=False,
                        error_reason="PDF is password-protected / encrypted.",
                    )
            except Exception:
                return ExtractionResult(
                    readable=False,
                    error_reason="PDF is password-protected / encrypted.",
                )

        result.page_count = len(reader.pages)
        chunks: List[str] = []
        for idx, page in enumerate(reader.pages):
            if idx >= 15:  # Cap text scan for very large PDFs (statements, books)
                break
            try:
                txt = page.extract_text() or ""
                if txt.strip():
                    chunks.append(txt)
            except Exception:
                continue

        # Also inspect PDF metadata for hints
        if reader.metadata:
            for k in ("/Title", "/Subject", "/Author", "/CreationDate"):
                v = reader.metadata.get(k)
                if v:
                    result.metadata[k.lstrip("/").lower()] = str(v)

        result.text = "\n".join(chunks).strip()
        if not result.text:
            result.is_scanned_or_image = True
            result.error_reason = (
                "PDF contains no selectable text (likely a scanned image PDF). Manual review required."
            )
        return result
    except Exception as exc:
        return ExtractionResult(
            readable=False,
            error_reason=f"Unreadable or corrupted PDF: {exc}",
        )


def _extract_excel(file_path: Path) -> ExtractionResult:
    result = ExtractionResult()
    try:
        wb = openpyxl.load_workbook(str(file_path), data_only=True, read_only=True)
        chunks: List[str] = []
        for sheet_name in wb.sheetnames[:10]:
            ws = wb[sheet_name]
            chunks.append(f"[SHEET: {sheet_name}]")
            row_count = 0
            for row in ws.iter_rows(values_only=True):
                row_vals = [str(v).strip() for v in row if v is not None and str(v).strip() != ""]
                if row_vals:
                    chunks.append(" | ".join(row_vals))
                row_count += 1
                if row_count >= 150:  # Enough for header, period, GSTIN, invoice numbers, totals
                    break
        wb.close()
        result.text = "\n".join(chunks).strip()
        if not result.text:
            result.readable = True
            result.error_reason = "Excel workbook appears empty."
        return result
    except Exception as exc:
        return ExtractionResult(
            readable=False,
            error_reason=f"Unreadable or corrupted Excel file: {exc}",
        )


def _extract_csv(file_path: Path) -> ExtractionResult:
    result = ExtractionResult()
    try:
        text = file_path.read_text(encoding="utf-8-sig", errors="replace")
        lines = text.splitlines()[:200]
        parsed: List[str] = []
        for row in csv.reader(lines):
            vals = [c.strip() for c in row if c.strip()]
            if vals:
                parsed.append(" | ".join(vals))
        result.text = "\n".join(parsed).strip()
        if not result.text:
            result.error_reason = "CSV file appears empty."
        return result
    except Exception as exc:
        return ExtractionResult(
            readable=False,
            error_reason=f"Unreadable CSV file: {exc}",
        )


def _extract_docx(file_path: Path) -> ExtractionResult:
    result = ExtractionResult()
    try:
        doc = DocxDocument(str(file_path))
        chunks: List[str] = []
        for para in doc.paragraphs:
            if para.text and para.text.strip():
                chunks.append(para.text.strip())
        for table in doc.tables[:15]:
            for row in table.rows[:80]:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells if c.text.strip()]
                if cells:
                    chunks.append(" | ".join(cells))
        if doc.core_properties:
            if doc.core_properties.title:
                result.metadata["title"] = str(doc.core_properties.title)
            if doc.core_properties.subject:
                result.metadata["subject"] = str(doc.core_properties.subject)
        result.text = "\n".join(chunks).strip()
        if not result.text:
            result.error_reason = "Word document contains no readable text."
        return result
    except Exception as exc:
        return ExtractionResult(
            readable=False,
            error_reason=f"Unreadable or corrupted Word document: {exc}",
        )


def _extract_image(file_path: Path) -> ExtractionResult:
    result = ExtractionResult(is_scanned_or_image=True)
    try:
        with Image.open(str(file_path)) as img:
            result.metadata["dimensions"] = f"{img.width}x{img.height}"
            result.metadata["format"] = str(img.format or "")
            img.verify()  # Verify integrity

        # Re-open briefly to extract EXIF metadata if present
        with Image.open(str(file_path)) as img:
            exif = img.getexif()
            if exif:
                for tag_id, val in exif.items():
                    tag_name = ExifTags.TAGS.get(tag_id, str(tag_id))
                    if tag_name in ("DateTime", "DateTimeOriginal", "DateTimeDigitized"):
                        result.metadata[tag_name] = str(val)

        # Optional local OCR if Tesseract is installed on laptop
        ocr_text = _try_tesseract_ocr(file_path)
        if ocr_text:
            result.text = ocr_text
            result.ocr_used = True
        else:
            result.error_reason = (
                "Image document: local OCR (Tesseract) is not installed, so contents cannot be auto-read."
            )
        return result
    except Exception as exc:
        return ExtractionResult(
            readable=False,
            is_scanned_or_image=True,
            error_reason=f"Unreadable or corrupted image file: {exc}",
        )


def extract_document_content(file_path: Path | str) -> ExtractionResult:
    """Dispatch document extraction based on file extension."""
    p = Path(file_path)
    if not p.exists():
        return ExtractionResult(readable=False, error_reason="File not found on disk.")
    if p.stat().st_size == 0:
        return ExtractionResult(readable=False, error_reason="File is empty (0 bytes).")

    ext = p.suffix.lower()
    if ext == ".pdf":
        return _extract_pdf(p)
    if ext in (".xlsx", ".xlsm"):
        return _extract_excel(p)
    if ext == ".csv":
        return _extract_csv(p)
    if ext == ".txt":
        try:
            txt = p.read_text(encoding="utf-8-sig", errors="replace").strip()
            return ExtractionResult(
                text=txt,
                readable=True,
                error_reason="" if txt else "Text file appears empty.",
            )
        except Exception as exc:
            return ExtractionResult(readable=False, error_reason=f"Unreadable text file: {exc}")
    if ext == ".docx":
        return _extract_docx(p)
    if ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"):
        return _extract_image(p)
    if ext in (".xls", ".doc"):
        return ExtractionResult(
            readable=True,
            error_reason=(
                f"Legacy format ({ext}) cannot be fully text-parsed without Microsoft Office. "
                "Please review manually or convert to .xlsx/.docx/.pdf."
            ),
        )
    return ExtractionResult(
        readable=False,
        error_reason=f"Unsupported file format: {ext}",
    )
