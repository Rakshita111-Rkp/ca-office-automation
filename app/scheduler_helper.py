"""Windows Task Scheduler integration for reliable periodic background sync."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path
from typing import Tuple

TASK_NAME = "CA_Office_Document_Automation_Sync"


def _build_command(root_dir: Path) -> str:
    python_exe = sys.executable
    # Use pythonw.exe if available so scheduled sync doesn't flash a black console window
    pythonw = Path(python_exe).with_name("pythonw.exe")
    exe = str(pythonw if pythonw.exists() else Path(python_exe))
    main_script = str(root_dir / "main.py")
    return f'"{exe}" "{main_script}" --sync-now'


def install_scheduled_task(root_dir: Path, interval_minutes: int = 15) -> Tuple[bool, str]:
    """Create or update a Windows Task Scheduler job to run sync periodically."""
    if sys.platform != "win32":
        return False, "Windows Task Scheduler is only available on Windows."
    interval = max(5, min(1440, int(interval_minutes)))
    cmd_str = _build_command(root_dir)
    args = [
        "schtasks", "/Create",
        "/SC", "MINUTE",
        "/MO", str(interval),
        "/TN", TASK_NAME,
        "/TR", cmd_str,
        "/F",
    ]
    try:
        proc = subprocess.run(args, capture_output=True, text=True, check=False)
        if proc.returncode == 0:
            return True, f"Scheduled task '{TASK_NAME}' enabled (runs every {interval} minutes)."
        err = (proc.stderr or proc.stdout).strip()
        return False, f"Could not create scheduled task: {err}"
    except Exception as exc:
        return False, f"Task Scheduler error: {exc}"


def remove_scheduled_task() -> Tuple[bool, str]:
    if sys.platform != "win32":
        return False, "Windows Task Scheduler is only available on Windows."
    try:
        proc = subprocess.run(
            ["schtasks", "/Delete", "/TN", TASK_NAME, "/F"],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode == 0:
            return True, f"Scheduled task '{TASK_NAME}' removed."
        msg = (proc.stderr or proc.stdout).strip()
        if "cannot find" in msg.lower():
            return True, "No scheduled task was active."
        return False, msg
    except Exception as exc:
        return False, str(exc)


def get_scheduled_task_status() -> str:
    if sys.platform != "win32":
        return "Not supported"
    try:
        proc = subprocess.run(
            ["schtasks", "/Query", "/TN", TASK_NAME, "/FO", "LIST"],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode != 0:
            return "Not scheduled"
        for line in proc.stdout.splitlines():
            if line.lower().startswith("next run time:"):
                return f"Active ({line.strip()})"
        return "Active"
    except Exception:
        return "Unknown"
