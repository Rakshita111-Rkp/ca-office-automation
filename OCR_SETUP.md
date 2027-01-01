# Local OCR Setup Guide (Windows 11)

All OCR in CA Office Automation runs **100% locally on your laptop** using Tesseract OCR.  
Client invoices, bank statements, and images are **never** uploaded to any external AI or cloud OCR service.

## 1. Install Tesseract OCR (Required for Images & Scanned PDFs)

1. Download the official Windows installer (UB Mannheim build):
   `https://github.com/UB-Mannheim/tesseract/wiki`
2. Run the installer (`tesseract-ocr-w64-setup-*.exe`).
3. Keep the default install folder:
   `C:\Program Files\Tesseract-OCR`
4. During setup, make sure **English** language data is checked.
5. Finish installation and restart CA Office Automation.

## 2. Optional: Install Poppler (`pdftoppm`) for Complex Scanned PDFs

For most scanned PDFs, the app can extract embedded page images automatically using `pypdf`.  
If a scanned PDF cannot be converted directly, install Poppler:

1. Download Poppler for Windows from:
   `https://github.com/oschwartz10612/poppler-windows/releases`
2. Extract it to `C:\poppler` (so `C:\poppler\Library\bin\pdftoppm.exe` exists).
3. Restart CA Office Automation.

## 3. Low-Confidence Safety Rule

- Every OCR read calculates an average word confidence score.
- If confidence is **below 70%** (or cannot be measured), the document is flagged with `low_confidence = True` and routed to **manual review** (`08_REVIEW_REQUIRED`).
- Always verify OCR-extracted invoice numbers, GSTINs, dates, and tax amounts before preparing GST returns or Tally vouchers.
