"""OS-native scheduler registration (macOS launchd & Windows Task Scheduler)."""

from __future__ import annotations

import plistlib
import subprocess
import sys
from pathlib import Path
from typing import Tuple

LAUNCHD_LABEL = "com.msme.businesstracker.morningcheck"
WIN_TASK_NAME = "MSMEBusinessTrackerMorningCheck"


def _parse_hhmm(time_str: str) -> Tuple[int, int]:
    parts = time_str.strip().split(":")
    if len(parts) != 2:
        raise ValueError("Time must be in HH:MM format (e.g. 09:00)")
    hour = int(parts[0])
    minute = int(parts[1])
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        raise ValueError("Hour must be 00-23 and minute 00-59")
    return hour, minute


def macos_plist_path() -> Path:
    return Path.home() / "Library" / "LaunchAgents" / f"{LAUNCHD_LABEL}.plist"


def _program_arguments() -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable, "--morning-check"]
    project_root = str(Path(__file__).resolve().parent.parent)
    return [sys.executable, "-m", "app.main", "--morning-check", "--root", project_root]


def generate_launchd_plist(time_str: str = "09:00") -> dict:
    hour, minute = _parse_hhmm(time_str)
    project_root = str(Path(__file__).resolve().parent.parent)
    log_dir = Path.home() / "Library" / "Logs" / "MSMEBusinessTracker"
    return {
        "Label": LAUNCHD_LABEL,
        "ProgramArguments": _program_arguments(),
        "WorkingDirectory": project_root,
        "StartCalendarInterval": {"Hour": hour, "Minute": minute},
        "RunAtLoad": False,
        "StandardOutPath": str(log_dir / "morning_check.out.log"),
        "StandardErrorPath": str(log_dir / "morning_check.err.log"),
    }


def install_schedule(time_str: str = "09:00") -> Tuple[bool, str]:
    """Register the daily --morning-check task with the OS scheduler."""
    hour, minute = _parse_hhmm(time_str)
    formatted_time = f"{hour:02d}:{minute:02d}"

    if sys.platform == "darwin":
        plist_path = macos_plist_path()
        plist_path.parent.mkdir(parents=True, exist_ok=True)
        log_dir = Path.home() / "Library" / "Logs" / "MSMEBusinessTracker"
        log_dir.mkdir(parents=True, exist_ok=True)

        data = generate_launchd_plist(formatted_time)
        with plist_path.open("wb") as fh:
            plistlib.dump(data, fh)

        # Unload if previously loaded, then load
        subprocess.run(["launchctl", "unload", str(plist_path)], capture_output=True, check=False)
        proc = subprocess.run(
            ["launchctl", "load", str(plist_path)],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode == 0:
            return True, f"Scheduled daily morning check at {formatted_time} via launchd ({plist_path})."
        return True, (
            f"Wrote launchd plist at {plist_path} for {formatted_time}. "
            f"(launchctl load returned: {proc.stderr.strip() or 'ok'})"
        )

    if sys.platform == "win32":
        if getattr(sys, "frozen", False):
            cmd_str = f'"{sys.executable}" --morning-check'
        else:
            project_root = str(Path(__file__).resolve().parent.parent)
            cmd_str = f'"{sys.executable}" -m app.main --morning-check --root "{project_root}"'
        proc = subprocess.run(
            [
                "schtasks",
                "/Create",
                "/SC",
                "DAILY",
                "/TN",
                WIN_TASK_NAME,
                "/TR",
                cmd_str,
                "/ST",
                formatted_time,
                "/F",
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode == 0:
            return True, f"Scheduled daily morning check at {formatted_time} via Windows Task Scheduler."
        return False, f"Windows Task Scheduler error: {proc.stderr.strip() or proc.stdout.strip()}"

    return False, f"Unsupported platform for OS scheduler: {sys.platform}"


def uninstall_schedule() -> Tuple[bool, str]:
    """Remove the scheduled daily morning check."""
    if sys.platform == "darwin":
        plist_path = macos_plist_path()
        if plist_path.exists():
            subprocess.run(["launchctl", "unload", str(plist_path)], capture_output=True, check=False)
            plist_path.unlink(missing_ok=True)
            return True, "Removed launchd morning check schedule."
        return True, "No launchd schedule was installed."

    if sys.platform == "win32":
        proc = subprocess.run(
            ["schtasks", "/Delete", "/TN", WIN_TASK_NAME, "/F"],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode == 0:
            return True, "Removed Windows Task Scheduler morning check."
        return False, proc.stderr.strip() or "Failed to remove scheduled task."

    return False, f"Unsupported platform: {sys.platform}"


def is_schedule_installed() -> bool:
    if sys.platform == "darwin":
        return macos_plist_path().exists()
    if sys.platform == "win32":
        proc = subprocess.run(
            ["schtasks", "/Query", "/TN", WIN_TASK_NAME],
            capture_output=True,
            check=False,
        )
        return proc.returncode == 0
    return False
