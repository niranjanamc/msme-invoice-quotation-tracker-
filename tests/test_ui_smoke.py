"""Headless Qt smoke tests for MainWindow, AboutDialog, SettingsDialog, and all 6 tabs."""

from __future__ import annotations

import datetime as dt
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication, QLabel

from app.config import AppConfig, save_config
from app.excel_store import ExcelStore
from app.ui.main_window import AboutDialog, MainWindow, SettingsDialog


def test_mainwindow_and_all_tabs(tmp_path: Path, monkeypatch) -> None:
    cfg_dir = tmp_path / "cfg"
    monkeypatch.setenv("MSME_TRACKER_CONFIG_DIR", str(cfg_dir))
    xl_path = tmp_path / "ui_test_master.xlsx"
    save_config(AppConfig(excel_path=str(xl_path), business_name="Test MSME"))

    store = ExcelStore(xl_path)
    store.add_customer({"Customer Name": "Test Client", "GSTIN": "29ABCDE1234F1Z5"})
    store.add_quotation({
        "Quotation Date": dt.date.today() - dt.timedelta(days=10),
        "Customer Name": "Test Client",
        "Quotation Value (INR)": 50000.0,
        "Reminder Period (Days)": 5,
        "Current Status": "Sent",
    })
    store.add_invoice({
        "Invoice Generated Date": dt.date.today() - dt.timedelta(days=20),
        "Customer Name": "Test Client",
        "Base Amount (INR)": 25000.0,
        "GST %": 0.18,
        "Reminder Period (Days)": 15,
    })
    store.add_expense({
        "Expense Date": dt.date.today(),
        "Vendor Name": "ISP",
        "Expense Category": "Rent & Utilities",
        "Base Amount (INR)": 2000.0,
        "Input GST (INR)": 360.0,
    })

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    assert win.tabs.count() == 6
    assert win.queue_table.rowCount() >= 2
    assert win.invoices_tab.table.rowCount() == 1
    assert win.quotations_tab.table.rowCount() == 1
    assert win.expenses_tab.table.rowCount() == 1
    assert win.customers_tab.table.rowCount() == 1

    win.reports_tab.generate_reports()
    assert "Invoiced Base Revenue" in win.reports_tab.ca_preview.toPlainText()
    assert "Total Quotations: 1" in win.reports_tab.q_preview.toPlainText()

    about = AboutDialog(win.cfg, win)
    assert "Niranjana Murthy C" in about.findChildren(QLabel)[0].text()
    settings = SettingsDialog(win.cfg, win)
    settings.biz_name_edit.setText("Customer Co Pvt Ltd")
    settings.biz_addr_edit.setText("Indiranagar, Bengaluru 560038")
    updated = settings.apply_to(win.cfg)
    assert updated.business_name == "Customer Co Pvt Ltd"
    assert updated.business_address == "Indiranagar, Bengaluru 560038"

    win.close()
    app.processEvents()
