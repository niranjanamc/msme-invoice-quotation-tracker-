"""Entrypoint for MSME Business & Tax Tracker (GUI mode or --morning-check headless CLI)."""

from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

from app.config import load_config, save_config
from app.excel_store import ExcelStore
from app.notifier import format_notification_message, send_notification
from app.reminder_engine import evaluate_reminders
from app.scheduler import install_schedule, uninstall_schedule


def run_morning_check(quiet: bool = False) -> int:
    """Execute headless daily morning check, send native notification, and exit."""
    cfg = load_config()
    store = ExcelStore(cfg.excel_file)
    result = evaluate_reminders(store, apply_status_updates=True, log_alerts=True)

    cfg.last_check_timestamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    save_config(cfg)

    title, body = format_notification_message(result)
    if result.has_alerts:
        send_notification(title, body)
    if not quiet:
        print(f"[{cfg.last_check_timestamp}] {title}: {body}")
    return 0


def launch_gui() -> int:
    """Launch the PySide6 desktop GUI on demand."""
    from PySide6.QtWidgets import QApplication
    from app.ui.main_window import MainWindow

    app = QApplication(sys.argv)
    app.setApplicationName("MSME Business & Tax Tracker")
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    return app.exec()


def main() -> int:
    parser = argparse.ArgumentParser(description="MSME Business & Tax Tracker")
    parser.add_argument(
        "--morning-check",
        action="store_true",
        help="Run headless morning check on the master Excel workbook and exit.",
    )
    parser.add_argument(
        "--install-schedule",
        metavar="HH:MM",
        help="Install daily OS morning check schedule (e.g. 09:00).",
    )
    parser.add_argument(
        "--uninstall-schedule",
        action="store_true",
        help="Remove daily OS morning check schedule.",
    )
    parser.add_argument(
        "--root",
        help="Optional project root directory (used by OS scheduler).",
    )
    args = parser.parse_args()

    if args.root:
        root_path = str(Path(args.root).resolve())
        if root_path not in sys.path:
            sys.path.insert(0, root_path)

    if args.morning_check:
        return run_morning_check()
    if args.install_schedule:
        ok, msg = install_schedule(args.install_schedule)
        print(msg)
        return 0 if ok else 1
    if args.uninstall_schedule:
        ok, msg = uninstall_schedule()
        print(msg)
        return 0 if ok else 1

    return launch_gui()


if __name__ == "__main__":
    raise SystemExit(main())
