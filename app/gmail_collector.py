"""Official Gmail API collector using read-only OAuth 2.0 and secure OS token storage."""

from __future__ import annotations

import base64
import html
import json
import re
import socket
import uuid
from dataclasses import dataclass
from datetime import datetime, timedelta
from email.utils import parseaddr
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

from .client_master import normalize_emails
from .config import AppPaths, AppSettings, GMAIL_SCOPES, SUPPORTED_EXTENSIONS
from .security import (
    KEY_GMAIL_ACCOUNT,
    KEY_GMAIL_TOKEN,
    SecureCredentialStore,
)


@dataclass
class CollectedItem:
    """Unified payload passed from Gmail, Drive, or Test source into SyncEngine."""

    source: str                      # 'Gmail' or 'Google Drive' or 'Local Test'
    source_unique_id: str            # Stable dedupe key
    source_message_id: str           # Gmail message ID or Drive file ID
    source_attachment_id: str        # Gmail attachment ID (if applicable)
    source_location: str             # Sender/subject or Drive folder path
    source_date: str                 # Email/upload date (metadata only — NOT used for month!)
    original_filename: str
    temp_file_path: Path
    sender_email: str = ""
    email_subject: str = ""
    drive_folder_id: str = ""
    drive_folder_path: str = ""
    file_size: int = 0


def _friendly_network_error(exc: Exception) -> str:
    msg = str(exc).lower()
    if any(k in msg for k in ("getaddrinfo", "connectionerror", "timed out", "timeout", "network", "unable to find the server")):
        return (
            "Internet connection error: Unable to reach Gmail servers. "
            "Please check your Wi-Fi/internet connection and try again."
        )
    if isinstance(exc, HttpError):
        status = getattr(exc.resp, "status", None)
        if status == 401:
            return "Gmail authorization expired. Please click 'Connect Gmail' to re-authorize."
        if status == 403:
            return (
                "Gmail API access denied. Please ensure Gmail API is enabled in your Google Cloud project "
                "and your email is added as a Test User."
            )
        if status == 429:
            return "Gmail rate limit reached. Please wait a few minutes and try syncing again."
        return f"Gmail API error (HTTP {status}): {exc._get_reason() if hasattr(exc, '_get_reason') else exc}"
    return f"Gmail error: {exc}"


class GmailCollector:
    """Connects to Gmail via official read-only OAuth 2.0 and collects client attachments."""

    def __init__(
        self,
        paths: AppPaths,
        settings: AppSettings,
        cred_store: SecureCredentialStore,
    ) -> None:
        self.paths = paths
        self.settings = settings
        self.cred_store = cred_store

    def _load_credentials(self) -> Optional[Credentials]:
        token_dict = self.cred_store.get_json(KEY_GMAIL_TOKEN)
        if not token_dict:
            return None
        try:
            creds = Credentials.from_authorized_user_info(token_dict, GMAIL_SCOPES)
            return creds
        except Exception:
            return None

    def _save_credentials(self, creds: Credentials) -> None:
        token_dict = json.loads(creds.to_json())
        self.cred_store.set_json(KEY_GMAIL_TOKEN, token_dict)

    def get_connected_email(self) -> str:
        return self.cred_store.get_secret(KEY_GMAIL_ACCOUNT) or ""

    def is_connected(self) -> bool:
        creds = self._load_credentials()
        if not creds:
            return False
        if creds.valid:
            return True
        return bool(creds.refresh_token)

    def disconnect(self) -> None:
        self.cred_store.delete_secret(KEY_GMAIL_TOKEN)
        self.cred_store.delete_secret(KEY_GMAIL_ACCOUNT)

    def authorize_interactive(self) -> Dict[str, Any]:
        """Launch official Google OAuth browser consent flow for Gmail (read-only)."""
        client_config = self.cred_store.get_google_client_secret()
        if not client_config:
            raise RuntimeError(
                "Google Cloud OAuth credentials file has not been imported yet.\n\n"
                "Please go to 'Settings & Help' -> 'Import Google Credentials JSON' first "
                "(see SETUP_GUIDE.md for the 5-minute setup)."
            )

        try:
            flow = InstalledAppFlow.from_client_config(client_config, GMAIL_SCOPES)
            creds = flow.run_local_server(
                port=0,
                access_type="offline",
                prompt="consent",
                login_hint=self.settings.expected_gmail_account or None,
                success_message=(
                    "Gmail connected successfully! You may close this browser tab "
                    "and return to CA Office Document Automation."
                ),
            )
            self._save_credentials(creds)

            service = build("gmail", "v1", credentials=creds, cache_discovery=False)
            profile = service.users().getProfile(userId="me").execute()
            connected_email = profile.get("emailAddress", "")
            if connected_email:
                self.cred_store.set_secret(KEY_GMAIL_ACCOUNT, connected_email)

            expected = (self.settings.expected_gmail_account or "").strip().lower()
            email_mismatch = bool(expected and connected_email.lower() != expected)
            return {
                "email": connected_email,
                "expected_email": expected,
                "email_mismatch": email_mismatch,
            }
        except Exception as exc:
            raise RuntimeError(_friendly_network_error(exc)) from exc

    def _get_service(self):
        creds = self._load_credentials()
        if not creds:
            raise RuntimeError("Gmail is not connected. Please click 'Connect Gmail' first.")
        if not creds.valid:
            if creds.expired and creds.refresh_token:
                try:
                    creds.refresh(Request())
                    self._save_credentials(creds)
                except RefreshError as exc:
                    raise RuntimeError(
                        "Gmail authorization has expired or been revoked. "
                        "Please click 'Connect Gmail' to sign in again."
                    ) from exc
                except Exception as exc:
                    raise RuntimeError(_friendly_network_error(exc)) from exc
            else:
                raise RuntimeError("Gmail authorization is incomplete. Please click 'Connect Gmail' again.")
        return build("gmail", "v1", credentials=creds, cache_discovery=False)

    def _iter_attachment_parts(self, payload: Dict[str, Any]) -> List[Dict[str, Any]]:
        found: List[Dict[str, Any]] = []
        filename = (payload.get("filename") or "").strip()
        body = payload.get("body") or {}
        if filename and (body.get("attachmentId") or body.get("data")):
            found.append(payload)
        for part in payload.get("parts") or []:
            found.extend(self._iter_attachment_parts(part))
        return found

    def _header_map(self, headers: List[Dict[str, str]]) -> Dict[str, str]:
        return {h.get("name", "").lower(): h.get("value", "") for h in headers or []}

    def _extract_email_body_text(self, payload: Dict[str, Any]) -> str:
        """Recursively extract plain-text body from Gmail payload (falls back to stripped HTML)."""
        plain_parts: List[str] = []
        html_parts: List[str] = []

        def walk(node: Dict[str, Any]) -> None:
            mime = (node.get("mimeType") or "").lower()
            filename = (node.get("filename") or "").strip()
            body_data = (node.get("body") or {}).get("data", "")
            if not filename and body_data:
                try:
                    decoded = base64.urlsafe_b64decode(body_data.encode("utf-8")).decode("utf-8", errors="replace")
                except Exception:
                    decoded = ""
                if mime == "text/plain":
                    plain_parts.append(decoded)
                elif mime == "text/html":
                    html_parts.append(decoded)
            for child in node.get("parts") or []:
                walk(child)

        walk(payload)
        if plain_parts:
            return "\n".join(plain_parts).strip()
        if html_parts:
            raw_html = "\n".join(html_parts)
            # Strip script/style blocks and tags cleanly
            cleaned = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", raw_html, flags=re.IGNORECASE | re.DOTALL)
            cleaned = re.sub(r"<br\s*/?>", "\n", cleaned, flags=re.IGNORECASE)
            cleaned = re.sub(r"</(p|div|li|tr)>", "\n", cleaned, flags=re.IGNORECASE)
            cleaned = re.sub(r"<[^>]+>", " ", cleaned)
            cleaned = html.unescape(cleaned)
            lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in cleaned.splitlines()]
            return "\n".join(ln for ln in lines if ln).strip()
        return ""

    def _split_email_body_items(self, body_text: str, subject: str) -> List[Tuple[str, str]]:
        """Split a plain-text client email into individual document entries ONLY when clearly labeled.

        Returns list of (filename_label, text_content). Preserves exact verbatim text — never invents values.
        """
        doc_cue_re = re.compile(
            r"(sales\s*invoice|sale\s*invoice|purchase\s*invoice|purchase\s*bill|vendor\s*invoice|"
            r"supplier\s*invoice|electricity\s*bill|electric\s*bill|water\s*bill|internet\s*bill|"
            r"rent\s*invoice|bank\s*statement|account\s*statement|gstr[\-\s]?1|gstr[\-\s]?2b|"
            r"gstr[\-\s]?3b|gstr[\-\s]?9|fixed\s*asset|laptop\s*invoice|machinery\s*invoice)",
            re.IGNORECASE,
        )
        # Check numbered lines like "1. Sales Invoice — ..." or "2) Purchase Invoice..."
        numbered_blocks: List[str] = []
        current_lines: List[str] = []
        for raw_ln in body_text.splitlines():
            ln = raw_ln.strip()
            if re.match(r"^\d+[\.\)]\s+\S+", ln):
                if current_lines:
                    numbered_blocks.append("\n".join(current_lines).strip())
                current_lines = [ln]
            elif current_lines:
                # Stop current numbered block on sign-offs / client metadata footer
                if re.match(r"^(regards|thanks|thank\s+you|client\s+name|client\s+id|gstin\s*:|sincerely)\b", ln, re.IGNORECASE):
                    numbered_blocks.append("\n".join(current_lines).strip())
                    current_lines = []
                elif ln:
                    current_lines.append(ln)
        if current_lines:
            numbered_blocks.append("\n".join(current_lines).strip())

        matched_blocks = [b for b in numbered_blocks if doc_cue_re.search(b)]
        # Only split when >= 2 clearly distinct document lines/blocks exist
        if len(matched_blocks) >= 2:
            # Extract shared context (like month/year & GSTIN from body/subject)
            footer_lines = [
                ln.strip() for ln in body_text.splitlines()
                if re.search(r"\b(gstin|client\s*name|client\s*id|period|month)\s*:", ln, re.IGNORECASE)
            ]
            footer = "\n".join(footer_lines)
            out: List[Tuple[str, str]] = []
            for idx, blk in enumerate(matched_blocks, start=1):
                m_cue = doc_cue_re.search(blk)
                cue_slug = re.sub(r"[^A-Za-z0-9]+", "_", m_cue.group(1)).strip("_") if m_cue else f"Item_{idx}"
                # Preserve exact verbatim block + optional client header footer
                item_text = f"Subject: {subject}\n{blk}\n" + (f"\n{footer}\n" if footer else "")
                out.append((f"Email_{cue_slug}_{idx}.txt", item_text))
            return out

        safe_subj = re.sub(r"[^A-Za-z0-9]+", "_", subject or "Email_Details").strip("_")[:45] or "Email_Details"
        return [(f"{safe_subj}.txt", f"Subject: {subject}\n\n{body_text}")]

    def collect_attachments(
        self,
        clients: List[Dict[str, Any]],
        is_already_processed: Callable[[str], bool],
        progress_cb: Optional[Callable[[str], None]] = None,
    ) -> Tuple[List[CollectedItem], List[Dict[str, str]]]:
        """Fetch new supported attachments from Gmail without deleting or modifying any email.

        Returns (collected_items, errors).
        """
        items: List[CollectedItem] = []
        errors: List[Dict[str, str]] = []

        try:
            service = self._get_service()
        except Exception as exc:
            return [], [{"source": "Gmail", "filename": "", "source_id": "", "error": str(exc)}]

        self.paths.staging_dir.mkdir(parents=True, exist_ok=True)

        # Build queries:
        # 1) All emails with attachments (known or unknown senders)
        # 2) Plain-text emails from REGISTERED active clients (even without attachments!)
        lookback = max(1, int(self.settings.gmail_lookback_days))
        after_date = (datetime.now() - timedelta(days=lookback)).strftime("%Y/%m/%d")
        query_att = f"has:attachment after:{after_date}"

        # Known client sender set
        client_emails = set()
        for c in clients:
            if str(c.get("status", "Active")).lower() == "active":
                client_emails.update(normalize_emails(c.get("email_address", "")))
        ignored_senders = {s.strip().lower() for s in self.settings.ignored_email_senders if s.strip()}

        if progress_cb:
            progress_cb("Scanning Gmail for incoming attachments and client emails...")

        try:
            messages_by_id: Dict[str, Dict[str, Any]] = {}
            max_msgs = max(10, int(self.settings.gmail_max_messages_per_sync))

            def fetch_query(q_str: str) -> None:
                page_token = None
                while len(messages_by_id) < max_msgs:
                    resp = service.users().messages().list(
                        userId="me",
                        q=q_str,
                        maxResults=min(100, max_msgs - len(messages_by_id)),
                        pageToken=page_token,
                    ).execute()
                    for m in resp.get("messages") or []:
                        if m.get("id"):
                            messages_by_id[m["id"]] = m
                    page_token = resp.get("nextPageToken")
                    if not page_token:
                        break

            fetch_query(query_att)
            # Also fetch emails from registered clients (even if they typed details inside email body)
            if client_emails:
                sender_list = sorted(client_emails)
                for i in range(0, len(sender_list), 10):
                    chunk = sender_list[i:i + 10]
                    from_expr = " OR ".join(f"from:{em}" for em in chunk)
                    fetch_query(f"({from_expr}) after:{after_date}")

            messages: List[Dict[str, Any]] = list(messages_by_id.values())
        except (HttpError, socket.error, OSError, Exception) as exc:
            return [], [{"source": "Gmail", "filename": "", "source_id": "", "error": _friendly_network_error(exc)}]

        if progress_cb:
            progress_cb(f"Gmail: inspecting {len(messages)} email(s)...")

        for msg_ref in messages:
            msg_id = msg_ref.get("id", "")
            if not msg_id:
                continue
            try:
                msg = service.users().messages().get(userId="me", id=msg_id, format="full").execute()
            except Exception as exc:
                errors.append({
                    "source": "Gmail",
                    "filename": "",
                    "source_id": f"gmail:{msg_id}",
                    "error": _friendly_network_error(exc),
                })
                continue

            payload = msg.get("payload") or {}
            headers = self._header_map(payload.get("headers") or [])
            _, sender_email = parseaddr(headers.get("from", ""))
            sender_email = (sender_email or "").strip().lower()
            subject = headers.get("subject", "").strip()
            email_date = headers.get("date", "").strip()

            if sender_email in ignored_senders:
                continue
            if self.settings.extra_supported_senders_only and sender_email not in client_emails:
                continue

            parts = self._iter_attachment_parts(payload)
            supported_att_found = False
            for idx, part in enumerate(parts):
                orig_name = (part.get("filename") or "").strip()
                if not orig_name:
                    continue
                ext = Path(orig_name).suffix.lower()
                if ext not in SUPPORTED_EXTENSIONS:
                    continue
                supported_att_found = True

                body = part.get("body") or {}
                att_id = body.get("attachmentId", "")
                est_size = int(body.get("size") or 0)
                part_headers = self._header_map(part.get("headers") or [])

                # Skip tiny inline signature images (e.g., company logos)
                disposition = part_headers.get("content-disposition", "").lower()
                if (
                    ext in (".png", ".jpg", ".jpeg", ".bmp", ".webp")
                    and ("inline" in disposition or part_headers.get("content-id"))
                    and 0 < est_size < (self.settings.skip_small_inline_images_kb * 1024)
                ):
                    continue

                # Stable dedupe key per message + filename + part index
                stable_att_key = f"gmail:{msg_id}:{idx}:{orig_name.lower()}"
                if is_already_processed(stable_att_key):
                    continue

                try:
                    if att_id:
                        att = service.users().messages().attachments().get(
                            userId="me", messageId=msg_id, id=att_id
                        ).execute()
                        raw_b64 = att.get("data", "")
                    else:
                        raw_b64 = body.get("data", "")

                    if not raw_b64:
                        raise ValueError("Attachment returned empty data from Gmail.")

                    file_bytes = base64.urlsafe_b64decode(raw_b64.encode("utf-8"))
                    temp_path = self.paths.staging_dir / f"gm_{uuid.uuid4().hex}{ext}"
                    temp_path.write_bytes(file_bytes)

                    items.append(
                        CollectedItem(
                            source="Gmail",
                            source_unique_id=stable_att_key,
                            source_message_id=msg_id,
                            source_attachment_id=att_id or f"inline_{idx}",
                            source_location=f"From: {sender_email} | Subject: {subject}",
                            source_date=email_date,
                            original_filename=orig_name,
                            temp_file_path=temp_path,
                            sender_email=sender_email,
                            email_subject=subject,
                            file_size=len(file_bytes),
                        )
                    )
                except Exception as exc:
                    errors.append({
                        "source": "Gmail",
                        "filename": orig_name,
                        "source_id": stable_att_key,
                        "error": _friendly_network_error(exc),
                    })

            # If registered client sent an email WITHOUT supported attachments, read the email body text!
            if not supported_att_found and sender_email in client_emails:
                body_text = self._extract_email_body_text(payload)
                if len(body_text) >= 25:
                    body_items = self._split_email_body_items(body_text, subject)
                    for b_idx, (b_filename, b_content) in enumerate(body_items):
                        stable_body_key = f"gmail_body:{msg_id}:{b_idx}:{b_filename.lower()}"
                        if is_already_processed(stable_body_key):
                            continue
                        try:
                            temp_path = self.paths.staging_dir / f"gmb_{uuid.uuid4().hex}.txt"
                            temp_path.write_text(b_content, encoding="utf-8")
                            items.append(
                                CollectedItem(
                                    source="Gmail",
                                    source_unique_id=stable_body_key,
                                    source_message_id=msg_id,
                                    source_attachment_id=f"email_body_{b_idx}",
                                    source_location=f"Email Body | From: {sender_email} | Subject: {subject}",
                                    source_date=email_date,
                                    original_filename=b_filename,
                                    temp_file_path=temp_path,
                                    sender_email=sender_email,
                                    email_subject=subject,
                                    file_size=temp_path.stat().st_size,
                                )
                            )
                        except Exception as exc:
                            errors.append({
                                "source": "Gmail",
                                "filename": b_filename,
                                "source_id": stable_body_key,
                                "error": _friendly_network_error(exc),
                            })

        return items, errors
