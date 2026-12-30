"""Official Google Drive API collector using read-only OAuth 2.0 and secure OS token storage."""

from __future__ import annotations

import io
import json
import socket
import uuid
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload

from .config import (
    AppPaths,
    AppSettings,
    DRIVE_SCOPES,
    GOOGLE_EXPORT_MIME_TYPES,
    SUPPORTED_EXTENSIONS,
)
from .gmail_collector import CollectedItem
from .security import (
    KEY_DRIVE_ACCOUNT,
    KEY_DRIVE_TOKEN,
    SecureCredentialStore,
)

FOLDER_MIME = "application/vnd.google-apps.folder"
_SUPPORTED_BINARY_MIMES = {
    "application/pdf",
    "application/vnd.ms-excel",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "application/vnd.ms-excel.sheet.macroEnabled.12",
    "text/csv",
    "application/msword",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "image/png",
    "image/jpeg",
    "image/tiff",
    "image/bmp",
    "image/webp",
}


def _friendly_drive_error(exc: Exception) -> str:
    msg = str(exc).lower()
    if any(k in msg for k in ("getaddrinfo", "connectionerror", "timed out", "timeout", "network", "unable to find the server")):
        return (
            "Internet connection error: Unable to reach Google Drive servers. "
            "Please check your Wi-Fi/internet connection and try again."
        )
    if isinstance(exc, HttpError):
        status = getattr(exc.resp, "status", None)
        if status == 401:
            return "Google Drive authorization expired. Please click 'Connect Google Drive' to re-authorize."
        if status == 403:
            return (
                "Google Drive API access denied. Please ensure Google Drive API is enabled in your "
                "Google Cloud project and your account has access to the folder."
            )
        if status == 404:
            return "Google Drive folder or file not found (it may not be shared with this account)."
        if status == 429:
            return "Google Drive rate limit reached. Please wait a few minutes and try again."
        return f"Google Drive API error (HTTP {status}): {exc._get_reason() if hasattr(exc, '_get_reason') else exc}"
    return f"Google Drive error: {exc}"


class DriveCollector:
    """Connects to Google Drive via official read-only OAuth 2.0 and collects client files."""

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
        token_dict = self.cred_store.get_json(KEY_DRIVE_TOKEN)
        if not token_dict:
            return None
        try:
            return Credentials.from_authorized_user_info(token_dict, DRIVE_SCOPES)
        except Exception:
            return None

    def _save_credentials(self, creds: Credentials) -> None:
        self.cred_store.set_json(KEY_DRIVE_TOKEN, json.loads(creds.to_json()))

    def get_connected_email(self) -> str:
        return self.cred_store.get_secret(KEY_DRIVE_ACCOUNT) or ""

    def is_connected(self) -> bool:
        creds = self._load_credentials()
        if not creds:
            return False
        if creds.valid:
            return True
        return bool(creds.refresh_token)

    def disconnect(self) -> None:
        self.cred_store.delete_secret(KEY_DRIVE_TOKEN)
        self.cred_store.delete_secret(KEY_DRIVE_ACCOUNT)

    def authorize_interactive(self) -> Dict[str, Any]:
        """Launch official Google OAuth browser consent flow for Google Drive (read-only)."""
        client_config = self.cred_store.get_google_client_secret()
        if not client_config:
            raise RuntimeError(
                "Google Cloud OAuth credentials file has not been imported yet.\n\n"
                "Please go to 'Settings & Help' -> 'Import Google Credentials JSON' first "
                "(see SETUP_GUIDE.md for the 5-minute setup)."
            )
        try:
            flow = InstalledAppFlow.from_client_config(client_config, DRIVE_SCOPES)
            creds = flow.run_local_server(
                port=0,
                access_type="offline",
                prompt="consent",
                login_hint=self.settings.expected_gmail_account or None,
                success_message=(
                    "Google Drive connected successfully! You may close this browser tab "
                    "and return to CA Office Document Automation."
                ),
            )
            self._save_credentials(creds)

            service = build("drive", "v3", credentials=creds, cache_discovery=False)
            about = service.about().get(fields="user(emailAddress,displayName)").execute()
            connected_email = (about.get("user") or {}).get("emailAddress", "")
            if connected_email:
                self.cred_store.set_secret(KEY_DRIVE_ACCOUNT, connected_email)

            expected = (self.settings.expected_gmail_account or "").strip().lower()
            return {
                "email": connected_email,
                "expected_email": expected,
                "email_mismatch": bool(expected and connected_email and connected_email.lower() != expected),
            }
        except Exception as exc:
            raise RuntimeError(_friendly_drive_error(exc)) from exc

    def _get_service(self):
        creds = self._load_credentials()
        if not creds:
            raise RuntimeError("Google Drive is not connected. Please click 'Connect Google Drive' first.")
        if not creds.valid:
            if creds.expired and creds.refresh_token:
                try:
                    creds.refresh(Request())
                    self._save_credentials(creds)
                except RefreshError as exc:
                    raise RuntimeError(
                        "Google Drive authorization has expired or been revoked. "
                        "Please click 'Connect Google Drive' to sign in again."
                    ) from exc
                except Exception as exc:
                    raise RuntimeError(_friendly_drive_error(exc)) from exc
            else:
                raise RuntimeError("Google Drive authorization is incomplete. Please reconnect.")
        return build("drive", "v3", credentials=creds, cache_discovery=False)

    def _is_supported_drive_file(self, f: Dict[str, Any]) -> bool:
        mime = f.get("mimeType", "")
        name = f.get("name", "")
        if mime == FOLDER_MIME:
            return False
        if mime in GOOGLE_EXPORT_MIME_TYPES:
            return True
        if mime in _SUPPORTED_BINARY_MIMES:
            return True
        return Path(name).suffix.lower() in SUPPORTED_EXTENSIONS

    def _list_folder_recursive(
        self,
        service,
        folder_id: str,
        folder_label: str,
        root_client_folder_id: str,
        visited_folders: Set[str],
        max_depth: int = 5,
    ) -> List[Tuple[Dict[str, Any], str, str]]:
        """Walk a Drive folder recursively (read-only).

        Returns list of (file_meta, root_client_folder_id, human_folder_path).
        """
        if max_depth < 0 or folder_id in visited_folders:
            return []
        visited_folders.add(folder_id)

        results: List[Tuple[Dict[str, Any], str, str]] = []
        page_token = None
        q = f"'{folder_id}' in parents and trashed = false"
        while True:
            resp = service.files().list(
                q=q,
                fields="nextPageToken, files(id, name, mimeType, modifiedTime, md5Checksum, size, parents)",
                pageSize=100,
                includeItemsFromAllDrives=True,
                supportsAllDrives=True,
                pageToken=page_token,
            ).execute()
            for entry in resp.get("files") or []:
                if entry.get("mimeType") == FOLDER_MIME:
                    sub_label = f"{folder_label}/{entry.get('name', 'Subfolder')}"
                    results.extend(
                        self._list_folder_recursive(
                            service,
                            entry["id"],
                            sub_label,
                            root_client_folder_id,
                            visited_folders,
                            max_depth - 1,
                        )
                    )
                elif self._is_supported_drive_file(entry):
                    results.append((entry, root_client_folder_id, folder_label))
            page_token = resp.get("nextPageToken")
            if not page_token:
                break
        return results

    def _download_drive_file(self, service, file_meta: Dict[str, Any]) -> Tuple[Path, str, int]:
        """Download binary file or export Google Docs/Sheets/Slides to temp staging path."""
        file_id = file_meta["id"]
        mime = file_meta.get("mimeType", "")
        orig_name = file_meta.get("name", f"drive_file_{file_id}")

        if mime in GOOGLE_EXPORT_MIME_TYPES:
            export_mime, export_ext = GOOGLE_EXPORT_MIME_TYPES[mime]
            if not orig_name.lower().endswith(export_ext):
                orig_name = f"{orig_name}{export_ext}"
            request = service.files().export_media(fileId=file_id, mimeType=export_mime)
            ext = export_ext
        else:
            request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
            ext = Path(orig_name).suffix.lower() or ".bin"

        temp_path = self.paths.staging_dir / f"gd_{uuid.uuid4().hex}{ext}"
        with io.FileIO(str(temp_path), "wb") as fh:
            downloader = MediaIoBaseDownload(fh, request, chunksize=1024 * 1024)
            done = False
            while not done:
                _, done = downloader.next_chunk()

        return temp_path, orig_name, temp_path.stat().st_size

    def collect_files(
        self,
        clients: List[Dict[str, Any]],
        is_already_processed: Callable[[str], bool],
        progress_cb: Optional[Callable[[str], None]] = None,
    ) -> Tuple[List[CollectedItem], List[Dict[str, str]]]:
        """Collect new files from mapped client Drive folders (and optionally Shared with me).

        Never modifies or deletes any Google Drive file or folder.
        """
        items: List[CollectedItem] = []
        errors: List[Dict[str, str]] = []

        try:
            service = self._get_service()
        except Exception as exc:
            return [], [{"source": "Google Drive", "filename": "", "source_id": "", "error": str(exc)}]

        self.paths.staging_dir.mkdir(parents=True, exist_ok=True)
        discovered: List[Tuple[Dict[str, Any], str, str]] = []
        seen_file_ids: Set[str] = set()
        visited_folders: Set[str] = set()

        # 1. Scan every active client's mapped Drive Folder Link
        active_clients = [c for c in clients if str(c.get("status", "Active")).lower() == "active"]
        for c in active_clients:
            fid = (c.get("drive_folder_id") or "").strip()
            if not fid or "DUMMY" in fid.upper():
                continue
            if progress_cb:
                progress_cb(f"Google Drive: scanning folder for {c['client_name']}...")
            try:
                folder_meta = service.files().get(
                    fileId=fid, fields="id,name,mimeType", supportsAllDrives=True
                ).execute()
                if folder_meta.get("mimeType") != FOLDER_MIME:
                    continue
                folder_label = f"Drive/{folder_meta.get('name', c['client_name'])}"
                entries = self._list_folder_recursive(
                    service, fid, folder_label, fid, visited_folders
                )
                for entry, root_fid, path_lbl in entries:
                    if entry["id"] not in seen_file_ids:
                        seen_file_ids.add(entry["id"])
                        discovered.append((entry, root_fid, path_lbl))
            except Exception as exc:
                errors.append({
                    "source": "Google Drive",
                    "filename": c["client_name"],
                    "source_id": f"drive_folder:{fid}",
                    "error": _friendly_drive_error(exc),
                })

        # 2. Optionally discover newly shared folders/files under "Shared with me"
        if self.settings.include_drive_shared_with_me:
            if progress_cb:
                progress_cb("Google Drive: checking 'Shared with me' items...")
            try:
                page_token = None
                shared_count = 0
                while shared_count < max(20, int(self.settings.drive_max_files_per_sync)):
                    resp = service.files().list(
                        q="sharedWithMe = true and trashed = false",
                        fields="nextPageToken, files(id, name, mimeType, modifiedTime, md5Checksum, size)",
                        pageSize=100,
                        pageToken=page_token,
                    ).execute()
                    for entry in resp.get("files") or []:
                        shared_count += 1
                        if entry.get("mimeType") == FOLDER_MIME:
                            sub_label = f"Shared with me/{entry.get('name', 'Folder')}"
                            if entry["id"] not in visited_folders:
                                sub_entries = self._list_folder_recursive(
                                    service, entry["id"], sub_label, entry["id"], visited_folders, max_depth=3
                                )
                                for se, rfid, plbl in sub_entries:
                                    if se["id"] not in seen_file_ids:
                                        seen_file_ids.add(se["id"])
                                        discovered.append((se, rfid, plbl))
                        elif self._is_supported_drive_file(entry) and entry["id"] not in seen_file_ids:
                            seen_file_ids.add(entry["id"])
                            discovered.append((entry, "", "Shared with me"))
                    page_token = resp.get("nextPageToken")
                    if not page_token:
                        break
            except (HttpError, socket.error, OSError, Exception) as exc:
                errors.append({
                    "source": "Google Drive",
                    "filename": "Shared with me",
                    "source_id": "drive:sharedWithMe",
                    "error": _friendly_drive_error(exc),
                })

        # Cap total per sync
        max_files = max(10, int(self.settings.drive_max_files_per_sync))
        discovered = discovered[:max_files]

        if progress_cb:
            progress_cb(f"Google Drive: checking {len(discovered)} file(s)...")

        for file_meta, root_fid, folder_path in discovered:
            file_id = file_meta["id"]
            rev_token = file_meta.get("md5Checksum") or file_meta.get("modifiedTime") or "v1"
            source_unique_id = f"drive:{file_id}:{rev_token}"
            if is_already_processed(source_unique_id):
                continue

            orig_name = file_meta.get("name", file_id)
            try:
                temp_path, final_name, fsize = self._download_drive_file(service, file_meta)
                items.append(
                    CollectedItem(
                        source="Google Drive",
                        source_unique_id=source_unique_id,
                        source_message_id=file_id,
                        source_attachment_id="",
                        source_location=f"{folder_path} (Drive ID: {file_id})",
                        source_date=file_meta.get("modifiedTime", ""),
                        original_filename=final_name,
                        temp_file_path=temp_path,
                        drive_folder_id=root_fid,
                        drive_folder_path=folder_path,
                        file_size=fsize,
                    )
                )
            except Exception as exc:
                errors.append({
                    "source": "Google Drive",
                    "filename": orig_name,
                    "source_id": source_unique_id,
                    "error": _friendly_drive_error(exc),
                })

        return items, errors
