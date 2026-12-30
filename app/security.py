"""Secure credential storage using Windows Credential Manager + DPAPI fallback.

Never writes OAuth tokens, client secrets, or passwords in plain text.
"""

from __future__ import annotations

import base64
import ctypes
import ctypes.wintypes
import json
import logging
import os
import sys
from pathlib import Path
from typing import Any, Dict, Optional

logger = logging.getLogger(__name__)

SERVICE_NAME = "CA_OFFICE_AUTOMATION_V1"
KEY_GMAIL_TOKEN = "gmail_oauth_token"
KEY_DRIVE_TOKEN = "drive_oauth_token"
KEY_GOOGLE_CLIENT_SECRET = "google_oauth_client_secret"
KEY_GMAIL_ACCOUNT = "gmail_connected_email"
KEY_DRIVE_ACCOUNT = "drive_connected_email"

# Windows Credential Manager has a ~2560-byte limit per secret blob
KEYRING_MAX_CHARS = 1800

try:
    import keyring  # type: ignore
    from keyring.errors import PasswordDeleteError  # type: ignore

    _KEYRING_AVAILABLE = True
except Exception:
    keyring = None
    PasswordDeleteError = Exception
    _KEYRING_AVAILABLE = False


# --- Windows DPAPI helpers (zero extra packages, bound to current Windows user) ---
class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", ctypes.wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def _dpapi_protect(data: bytes) -> bytes:
    """Encrypt bytes using Windows DPAPI (CurrentUser scope)."""
    if sys.platform != "win32":
        raise RuntimeError("DPAPI is only supported on Windows.")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    in_blob = _DATA_BLOB(len(data), ctypes.create_string_buffer(data, len(data)))
    out_blob = _DATA_BLOB()
    if not crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        "CA_OFFICE_AUTOMATION",
        None,
        None,
        None,
        0,
        ctypes.byref(out_blob),
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def _dpapi_unprotect(data: bytes) -> bytes:
    """Decrypt bytes encrypted by Windows DPAPI (CurrentUser scope)."""
    if sys.platform != "win32":
        raise RuntimeError("DPAPI is only supported on Windows.")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    in_blob = _DATA_BLOB(len(data), ctypes.create_string_buffer(data, len(data)))
    out_blob = _DATA_BLOB()
    if not crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        None,
        None,
        None,
        None,
        0,
        ctypes.byref(out_blob),
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


class SecureCredentialStore:
    """Stores OAuth tokens and client secrets securely (Windows Credential Manager + DPAPI).

    Nothing sensitive is ever written to disk in plain text.
    """

    def __init__(self, vault_dir: Path, service_name: str = SERVICE_NAME) -> None:
        self.vault_dir = Path(vault_dir)
        self.vault_dir.mkdir(parents=True, exist_ok=True)
        self.service_name = service_name

    def _dpapi_path(self, key: str) -> Path:
        safe_key = "".join(c if c.isalnum() or c in ("_", "-") else "_" for c in key)
        return self.vault_dir / f"{safe_key}.dpapi"

    def set_secret(self, key: str, value: str) -> str:
        """Store secret string securely. Returns backend name used."""
        # Prefer Windows Credential Manager when secret fits safely
        if _KEYRING_AVAILABLE and len(value) <= KEYRING_MAX_CHARS:
            try:
                keyring.set_password(self.service_name, key, value)
                # Remove any stale DPAPI fallback file for this key
                dp = self._dpapi_path(key)
                if dp.exists():
                    dp.unlink(missing_ok=True)
                return "windows_credential_manager"
            except Exception as exc:
                logger.warning("Keyring store failed for %s (%s); using DPAPI vault.", key, exc)

        # Fallback: Windows DPAPI encrypted binary file (only readable by current Windows user)
        if sys.platform == "win32":
            encrypted = _dpapi_protect(value.encode("utf-8"))
            target = self._dpapi_path(key)
            target.write_bytes(base64.b64encode(encrypted))
            # Clear any stale keyring entry
            self._delete_keyring_quietly(key)
            return "windows_dpapi"

        raise RuntimeError(
            "No OS-level secure credential storage backend is available. "
            "Refusing to save credentials in plain text."
        )

    def get_secret(self, key: str) -> Optional[str]:
        """Retrieve secret string, or None if not stored."""
        # Try keyring first
        if _KEYRING_AVAILABLE:
            try:
                val = keyring.get_password(self.service_name, key)
                if val is not None:
                    return val
            except Exception as exc:
                logger.warning("Keyring read failed for %s: %s", key, exc)

        # Try DPAPI vault
        dp = self._dpapi_path(key)
        if dp.exists() and sys.platform == "win32":
            try:
                raw_enc = base64.b64decode(dp.read_bytes())
                return _dpapi_unprotect(raw_enc).decode("utf-8")
            except Exception as exc:
                logger.error("DPAPI decrypt failed for %s: %s", key, exc)
                return None
        return None

    def _delete_keyring_quietly(self, key: str) -> None:
        if _KEYRING_AVAILABLE:
            try:
                keyring.delete_password(self.service_name, key)
            except PasswordDeleteError:
                pass
            except Exception:
                pass

    def delete_secret(self, key: str) -> None:
        self._delete_keyring_quietly(key)
        dp = self._dpapi_path(key)
        if dp.exists():
            dp.unlink(missing_ok=True)

    def set_json(self, key: str, data: Dict[str, Any]) -> str:
        return self.set_secret(key, json.dumps(data))

    def get_json(self, key: str) -> Optional[Dict[str, Any]]:
        raw = self.get_secret(key)
        if not raw:
            return None
        try:
            return json.loads(raw)
        except json.JSONDecodeError:
            return None

    def has_secret(self, key: str) -> bool:
        return self.get_secret(key) is not None

    def import_google_client_secret_file(self, json_path: Path | str) -> Dict[str, Any]:
        """Validate and securely import a Google Cloud OAuth Desktop Client JSON file."""
        p = Path(json_path)
        if not p.exists():
            raise FileNotFoundError(f"Credentials file not found: {p}")
        data = json.loads(p.read_text(encoding="utf-8"))
        if "installed" not in data and "web" not in data:
            raise ValueError(
                "Invalid Google OAuth credentials file. Please download a "
                "'Desktop app' OAuth Client ID JSON from Google Cloud Console."
            )
        if "installed" not in data:
            raise ValueError(
                "This appears to be a 'Web application' credential. "
                "Please create and download a 'Desktop app' OAuth Client ID JSON instead."
            )
        info = data["installed"]
        required = ("client_id", "auth_uri", "token_uri")
        missing = [k for k in required if not info.get(k)]
        if missing:
            raise ValueError(f"Credentials JSON is missing required fields: {', '.join(missing)}")

        backend = self.set_json(KEY_GOOGLE_CLIENT_SECRET, data)
        return {
            "client_id_masked": info["client_id"][:12] + "..." + info["client_id"][-16:],
            "project_id": info.get("project_id", ""),
            "backend": backend,
        }

    def get_google_client_secret(self) -> Optional[Dict[str, Any]]:
        return self.get_json(KEY_GOOGLE_CLIENT_SECRET)

    def has_google_client_secret(self) -> bool:
        return self.has_secret(KEY_GOOGLE_CLIENT_SECRET)

    def get_storage_status(self) -> str:
        if _KEYRING_AVAILABLE:
            try:
                backend = keyring.get_keyring()
                return f"OS Keyring ({backend.__class__.__name__}) + Windows DPAPI fallback"
            except Exception:
                pass
        return "Windows DPAPI Encrypted Vault (CurrentUser scope)"


def mask_account_number(raw: str) -> str:
    """Mask bank account number keeping only last 4 digits (e.g., XXXXXXXX1234)."""
    digits = "".join(ch for ch in str(raw or "") if ch.isalnum())
    if not digits:
        return ""
    if len(digits) <= 4:
        return "X" * len(digits)
    return ("X" * max(4, len(digits) - 4)) + digits[-4:]


def redact_sensitive_text(text: str) -> str:
    """Strip token/secret/password patterns from log or error messages."""
    import re
    out = str(text or "")
    out = re.sub(
        r"(client_secret|access_token|refresh_token|password|otp|api_key)\s*[:=]\s*['\"]?[^'\"\s,;]+",
        r"\1=[REDACTED]",
        out,
        flags=re.IGNORECASE,
    )
    out = re.sub(r"ya29\.[A-Za-z0-9\-_]+", "[REDACTED_TOKEN]", out)
    out = re.sub(r"gh[pousr]_[A-Za-z0-9]{20,}", "[REDACTED_GH_TOKEN]", out)
    return out


def ensure_safe_path_within(base_dir: Path, target_path: Path) -> Path:
    """Guard against path traversal — raises ValueError if target escapes base_dir."""
    base_res = Path(base_dir).resolve()
    target_res = Path(target_path).resolve()
    try:
        target_res.relative_to(base_res)
    except ValueError as exc:
        raise ValueError(f"Unsafe path rejected (outside allowed directory): {target_path}") from exc
    return target_res
