"""Duplicate detection using source IDs, SHA-256 file hashes, and invoice numbers."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

from .database import Database


@dataclass
class DuplicateCheckResult:
    is_exact_duplicate: bool = False
    is_possible_duplicate_invoice: bool = False
    reason: str = ""
    matched_path: str = ""


class DuplicateDetector:
    """Prevents re-downloading identical files and flags possible duplicate invoices."""

    def __init__(self, db: Database) -> None:
        self.db = db

    def check_source_already_processed(self, source_unique_id: str) -> bool:
        """Fast pre-download check using Gmail message+attachment ID or Drive file ID+revision."""
        return self.db.has_source_unique_id(source_unique_id)

    def check_file_hash_duplicate(self, file_hash: str) -> DuplicateCheckResult:
        """Check if exact same file bytes (SHA-256) already exist anywhere in the archive."""
        existing = self.db.find_document_by_hash(file_hash)
        if existing:
            return DuplicateCheckResult(
                is_exact_duplicate=True,
                reason=(
                    f"Exact file content duplicate (SHA-256 match) of already-saved file "
                    f"'{existing['saved_filename']}' ({existing['source']})."
                ),
                matched_path=existing.get("saved_path", ""),
            )
        return DuplicateCheckResult()

    def check_possible_duplicate_invoice(
        self,
        client_id: Optional[str],
        invoice_number: str,
        file_hash: str,
    ) -> DuplicateCheckResult:
        """Flag when same client + same invoice number appears in a DIFFERENT file."""
        if not client_id or not invoice_number:
            return DuplicateCheckResult()
        matches = self.db.find_documents_by_invoice(client_id, invoice_number)
        diff_hash = [m for m in matches if m.get("file_hash") != file_hash]
        if diff_hash:
            prev = diff_hash[0]
            return DuplicateCheckResult(
                is_possible_duplicate_invoice=True,
                reason=(
                    f"Possible duplicate invoice '{invoice_number}': already recorded in "
                    f"'{prev['saved_filename']}' on {prev['created_at'][:10]} with different file content."
                ),
                matched_path=prev.get("saved_path", ""),
            )
        return DuplicateCheckResult()
