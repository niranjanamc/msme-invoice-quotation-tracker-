"""Cross-platform native OS desktop notifications (macOS osascript & Windows winotify)."""

from __future__ import annotations

import subprocess
import sys

from app.config import format_inr
from app.reminder_engine import MorningCheckResult


def format_notification_message(result: MorningCheckResult) -> tuple[str, str]:
    """Build concise title and body for the morning check notification."""
    title = "MSME Business & Tax Tracker"
    parts = []
    if result.invoice_alerts:
        inv_count = len(result.invoice_alerts)
        inv_total = format_inr(result.total_invoice_balance)
        parts.append(
            f"{inv_count} Invoice{'s' if inv_count != 1 else ''} Due ({inv_total})"
        )
    if result.quotation_alerts:
        q_count = len(result.quotation_alerts)
        parts.append(
            f"{q_count} Quotation Follow-up{'s' if q_count != 1 else ''} Today"
        )
    if not parts:
        return title, "All invoices and quotations are up to date."
    return title, " | ".join(parts)


def send_notification(title: str, message: str) -> bool:
    """Send a native OS desktop notification without any background daemon."""
    if sys.platform == "darwin":
        safe_title = title.replace('"', '\\"')
        safe_msg = message.replace('"', '\\"')
        script = f'display notification "{safe_msg}" with title "{safe_title}"'
        try:
            proc = subprocess.run(
                ["osascript", "-e", script],
                capture_output=True,
                text=True,
                timeout=5,
                check=False,
            )
            return proc.returncode == 0
        except (OSError, subprocess.SubprocessError):
            return False

    if sys.platform == "win32":
        try:
            from winotify import Notification  # type: ignore

            toast = Notification(
                app_id="MSME Business & Tax Tracker",
                title=title,
                msg=message,
                duration="short",
            )
            toast.show()
            return True
        except Exception:
            return False

    print(f"[NOTIFICATION] {title}: {message}")
    return True
