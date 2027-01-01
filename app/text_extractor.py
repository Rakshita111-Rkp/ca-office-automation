"""Document text and metadata extraction for PDF, Excel, Word, CSV, and Image files.

Runs 100% locally. Never uploads client documents to any external service.
"""

from __future__ import annotations

import csv
import io
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from pypdf import PdfReader
from PIL import Image, ExifTags
import openpyxl
from docx import Document as DocxDocument

OCR_LOW_CONFIDENCE_THRESHOLD = 70.0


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
    ocr_confidence: Optional[float] = None
    low_confidence: bool = False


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


def _find_pdftoppm_exe() -> Optional[str]:
    found = shutil.which("pdftoppm")
    if found:
        return found
    for candidate in (
        r"C:\Program Files\poppler\Library\bin\pdftoppm.exe",
        r"C:\poppler\Library\bin\pdftoppm.exe",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def _try_tesseract_ocr_with_confidence(image_path: Path) -> Tuple[str, Optional[float]]:
    """Run 100% local Tesseract OCR using TSV output to capture word confidence scores."""
    exe = _find_tesseract_exe()
    if not exe:
        return "", None
    try:
        proc = subprocess.run(
            [exe, str(image_path), "stdout", "--psm", "6", "tsv"],
            capture_output=True,
            text=True,
            timeout=35,
            check=False,
        )
        if proc.returncode != 0 or not proc.stdout:
            return "", None

        lines_by_key: Dict[Tuple[str, str, str, str], List[str]] = {}
        confs: List[float] = []
        reader = csv.DictReader(io.StringIO(proc.stdout), delimiter="\t")
        for row in reader:
            txt = (row.get("text") or "").strip()
            if not txt:
                continue
            key = (
                row.get("page_num", "0"),
                row.get("block_num", "0"),
                row.get("par_num", "0"),
                row.get("line_num", "0"),
            )
            lines_by_key.setdefault(key, []).append(txt)
            try:
                c = float(row.get("conf", "-1"))
                if c >= 0:
                    confs.append(c)
            except ValueError:
                pass

        text = "\n".join(" ".join(words) for words in lines_by_key.values()).strip()
        avg_conf = round(sum(confs) / len(confs), 1) if confs else None
        return text, avg_conf
    except Exception:
        return "", None


def _try_tesseract_ocr(image_path: Path) -> str:
    txt, _conf = _try_tesseract_ocr_with_confidence(image_path)
    return txt


def _try_scanned_pdf_ocr(file_path: Path, reader: PdfReader, max_pages: int = 8) -> Tuple[str, Optional[float], str]:
    """Attempt local OCR on a scanned PDF using Tesseract (+ Poppler pdftoppm or embedded page images)."""
    if not _find_tesseract_exe():
        return (
            "",
            None,
            "PDF contains no selectable text (likely a scanned PDF), and local Tesseract OCR is not installed. See OCR_SETUP.md. Manual review required.",
        )

    chunks: List[str] = []
    confs: List[float] = []
    pdftoppm = _find_pdftoppm_exe()

    with tempfile.TemporaryDirectory(prefix="ca_ocr_") as tmp:
        tmp_dir = Path(tmp)
        img_paths: List[Path] = []
        if pdftoppm:
            try:
                prefix = tmp_dir / "page"
                subprocess.run(
                    [pdftoppm, "-png", "-r", "220", "-f", "1", "-l", str(max_pages), str(file_path), str(prefix)],
                    capture_output=True,
                    timeout=60,
                    check=False,
                )
                img_paths = sorted(tmp_dir.glob("page-*.png"))
            except Exception:
                img_paths = []

        # Fallback: extract embedded raster images directly from PDF pages via pypdf
        if not img_paths:
            for p_idx, page in enumerate(reader.pages[:max_pages]):
                try:
                    for im_idx, im_file in enumerate(page.images):
                        out_im = tmp_dir / f"emb_{p_idx}_{im_idx}_{Path(im_file.name).name}"
                        out_im.write_bytes(im_file.data)
                        img_paths.append(out_im)
                except Exception:
                    continue

        if not img_paths:
            return (
                "",
                None,
                "Scanned PDF could not be converted to images for local OCR. Install Poppler (pdftoppm) — see OCR_SETUP.md. Manual review required.",
            )

        for im_path in img_paths[:max_pages]:
            txt, conf = _try_tesseract_ocr_with_confidence(im_path)
            if txt:
                chunks.append(txt)
            if conf is not None:
                confs.append(conf)

    combined = "\n".join(chunks).strip()
    avg_conf = round(sum(confs) / len(confs), 1) if confs else None
    if not combined:
        return (
            "",
            None,
            "Local OCR ran on the scanned PDF but could not read usable text. Manual review required.",
        )
    return combined, avg_conf, ""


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
            ocr_txt, ocr_conf, ocr_err = _try_scanned_pdf_ocr(file_path, reader)
            if ocr_txt:
                result.text = ocr_txt
                result.ocr_used = True
                result.ocr_confidence = ocr_conf
                if ocr_conf is None or ocr_conf < OCR_LOW_CONFIDENCE_THRESHOLD:
                    result.low_confidence = True
                    conf_lbl = f"{ocr_conf:.1f}%" if ocr_conf is not None else "unknown"
                    result.error_reason = (
                        f"Scanned PDF read by local OCR with low confidence ({conf_lbl} < {OCR_LOW_CONFIDENCE_THRESHOLD:.0f}%). "
                        "Manual review required before accounting/GST use."
                    )
            else:
                result.error_reason = ocr_err or (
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

        # Optional local OCR if Tesseract is installed on laptop (never sends files externally)
        ocr_text, ocr_conf = _try_tesseract_ocr_with_confidence(file_path)
        if ocr_text:
            result.text = ocr_text
            result.ocr_used = True
            result.ocr_confidence = ocr_conf
            if ocr_conf is None or ocr_conf < OCR_LOW_CONFIDENCE_THRESHOLD:
                result.low_confidence = True
                conf_lbl = f"{ocr_conf:.1f}%" if ocr_conf is not None else "unknown"
                result.error_reason = (
                    f"Image read by local OCR with low confidence ({conf_lbl} < {OCR_LOW_CONFIDENCE_THRESHOLD:.0f}%). "
                    "Manual review required before accounting/GST use."
                )
        else:
            result.error_reason = (
                "Image document: local OCR (Tesseract) is not installed, so contents cannot be auto-read. See OCR_SETUP.md."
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
