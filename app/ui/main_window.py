"""Main window shell, Dashboard Action Queue, Business Profile Settings, and About/Credits."""

from __future__ import annotations

import datetime as dt

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app import __version__
from app.config import AppConfig, format_inr, load_config, save_config
from app.excel_store import ExcelStore, SchemaValidationError, WorkbookLockedError
from app.notifier import format_notification_message, send_notification
from app.reminder_engine import evaluate_reminders
from app.scheduler import install_schedule, is_schedule_installed, uninstall_schedule
from app.ui.customers_tab import CustomersTab
from app.ui.expenses_tab import ExpensesTab
from app.ui.invoices_tab import InvoicesTab
from app.ui.quotations_tab import QuotationsTab
from app.ui.reports_tab import ReportsTab


class AboutDialog(QDialog):
    def __init__(self, cfg: AppConfig, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("About — MSME Business & Tax Tracker")
        self.setMinimumWidth(440)
        layout = QVBoxLayout(self)
        info = QLabel(
            f"<h2>MSME Business &amp; Tax Tracker</h2>"
            f"<p><b>Version:</b> {__version__}</p>"
            f"<p><b>Developed by:</b> Niranjana Murthy C</p>"
            f"<p>Local-first desktop application for Indian startups &amp; MSMEs to track "
            f"Quotations, Invoices, Expenses, Customer Masters, and CA-ready Income Tax / GST Reports.</p>"
            f"<hr>"
            f"<p><b>Configured Business:</b> {cfg.business_name}<br>"
            f"<b>Address:</b> {cfg.business_address or 'Not set (configure in Business &amp; Settings)'}<br>"
            f"<b>Phone:</b> {cfg.business_phone or 'Not set'} | "
            f"<b>Email:</b> {cfg.business_email or 'Not set'}<br>"
            f"<b>GSTIN:</b> {cfg.business_gstin or 'Not set'}</p>"
            f"<p style='color:#555;font-size:12px;'>All financial records stay 100% local in your master Excel workbook.</p>"
        )
        info.setWordWrap(True)
        layout.addWidget(info)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok)
        buttons.accepted.connect(self.accept)
        layout.addWidget(buttons)


class SettingsDialog(QDialog):
    def __init__(self, cfg: AppConfig, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Business Profile & Tracker Settings")
        self.setMinimumWidth(520)
        layout = QFormLayout(self)

        self.biz_name_edit = QLineEdit(cfg.business_name)
        self.biz_addr_edit = QLineEdit(cfg.business_address)
        self.biz_addr_edit.setPlaceholderText("Street, City, State, PIN")
        self.biz_phone_edit = QLineEdit(cfg.business_phone)
        self.biz_email_edit = QLineEdit(cfg.business_email)
        self.biz_gstin_edit = QLineEdit(cfg.business_gstin)
        self.biz_gstin_edit.setPlaceholderText("15-char GSTIN (optional)")
        self.excel_edit = QLineEdit(cfg.excel_path)
        browse_btn = QPushButton("Browse...")
        browse_btn.clicked.connect(self._browse_excel)
        excel_row = QHBoxLayout()
        excel_row.addWidget(self.excel_edit)
        excel_row.addWidget(browse_btn)

        self.time_edit = QLineEdit(cfg.morning_check_time)
        self.inv_rem_spin = QSpinBox()
        self.inv_rem_spin.setRange(1, 365)
        self.inv_rem_spin.setValue(cfg.default_invoice_reminder_days)
        self.qtn_rem_spin = QSpinBox()
        self.qtn_rem_spin.setRange(1, 365)
        self.qtn_rem_spin.setValue(cfg.default_quote_reminder_days)

        sched_row = QHBoxLayout()
        self.sched_status = QLabel("Installed" if is_schedule_installed() else "Not Installed")
        inst_btn = QPushButton("Install Daily Schedule")
        inst_btn.clicked.connect(self._install_sched)
        uninst_btn = QPushButton("Remove Schedule")
        uninst_btn.clicked.connect(self._uninstall_sched)
        sched_row.addWidget(self.sched_status)
        sched_row.addWidget(inst_btn)
        sched_row.addWidget(uninst_btn)

        layout.addRow("Company / Business Name *:", self.biz_name_edit)
        layout.addRow("Business Address:", self.biz_addr_edit)
        layout.addRow("Business Phone:", self.biz_phone_edit)
        layout.addRow("Business Email:", self.biz_email_edit)
        layout.addRow("Business GSTIN:", self.biz_gstin_edit)
        layout.addRow("Master Excel Path:", excel_row)
        layout.addRow("Morning Check Time (HH:MM):", self.time_edit)
        layout.addRow("Default Invoice Reminder (Days):", self.inv_rem_spin)
        layout.addRow("Default Quote Cadence (Days):", self.qtn_rem_spin)
        layout.addRow("OS Daily Scheduler:", sched_row)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def _browse_excel(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Select or Create Master Excel Workbook", self.excel_edit.text(), "Excel Files (*.xlsx)"
        )
        if path:
            self.excel_edit.setText(path)

    def _install_sched(self) -> None:
        try:
            ok, msg = install_schedule(self.time_edit.text().strip())
            self.sched_status.setText("Installed" if ok else "Error")
            QMessageBox.information(self, "Scheduler", msg)
        except ValueError as exc:
            QMessageBox.warning(self, "Invalid Time", str(exc))

    def _uninstall_sched(self) -> None:
        ok, msg = uninstall_schedule()
        self.sched_status.setText("Not Installed" if ok else "Error")
        QMessageBox.information(self, "Scheduler", msg)

    def apply_to(self, cfg: AppConfig) -> AppConfig:
        cfg.business_name = self.biz_name_edit.text().strip() or "My MSME Business"
        cfg.business_address = self.biz_addr_edit.text().strip()
        cfg.business_phone = self.biz_phone_edit.text().strip()
        cfg.business_email = self.biz_email_edit.text().strip()
        cfg.business_gstin = self.biz_gstin_edit.text().strip().upper()
        cfg.excel_path = self.excel_edit.text().strip()
        cfg.morning_check_time = self.time_edit.text().strip() or "09:00"
        cfg.default_invoice_reminder_days = self.inv_rem_spin.value()
        cfg.default_quote_reminder_days = self.qtn_rem_spin.value()
        return cfg


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.cfg = load_config()
        self.store = ExcelStore(self.cfg.excel_file)
        self.store.ensure_workbook()

        self.setWindowTitle(f"{self.cfg.business_name} — MSME Business & Tax Tracker")
        self.resize(1140, 740)

        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)

        # Header bar
        header = QHBoxLayout()
        self.title_label = QLabel(self._header_text())
        run_check_btn = QPushButton("Run Check Now")
        run_check_btn.clicked.connect(self._run_morning_check_now)
        reload_xl_btn = QPushButton("Reload Excel")
        reload_xl_btn.clicked.connect(self._reload_from_excel)
        open_xl_btn = QPushButton("Open Master Excel")
        open_xl_btn.clicked.connect(self._open_master_excel)
        settings_btn = QPushButton("Business & Settings")
        settings_btn.clicked.connect(self._open_settings)
        about_btn = QPushButton("About / Credits")
        about_btn.clicked.connect(self._open_about)

        header.addWidget(self.title_label)
        header.addStretch()
        header.addWidget(run_check_btn)
        header.addWidget(reload_xl_btn)
        header.addWidget(open_xl_btn)
        header.addWidget(settings_btn)
        header.addWidget(about_btn)
        root_layout.addLayout(header)

        # Tabs
        self.tabs = QTabWidget()
        self.dashboard_tab = self._build_dashboard_tab()
        self.invoices_tab = InvoicesTab(self._get_store, self.reload_all)
        self.quotations_tab = QuotationsTab(self._get_store, self.reload_all)
        self.expenses_tab = ExpensesTab(self._get_store, self.reload_all)
        self.customers_tab = CustomersTab(self._get_store, self.reload_all)
        self.reports_tab = ReportsTab(self._get_store, self._get_config)

        self.tabs.addTab(self.dashboard_tab, "Dashboard Action Queue")
        self.tabs.addTab(self.invoices_tab, "Invoices")
        self.tabs.addTab(self.quotations_tab, "Quotations")
        self.tabs.addTab(self.expenses_tab, "Expenses")
        self.tabs.addTab(self.customers_tab, "Customers")
        self.tabs.addTab(self.reports_tab, "Reports")
        root_layout.addWidget(self.tabs)

        self.reload_all()

    def _get_store(self) -> ExcelStore:
        return self.store

    def _get_config(self) -> AppConfig:
        return self.cfg

    def _header_text(self) -> str:
        addr = f" | {self.cfg.business_address}" if self.cfg.business_address else ""
        return f"<b>{self.cfg.business_name}</b>{addr} — Master: {self.cfg.excel_file.name}"

    def _build_dashboard_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)

        kpi_box = QGroupBox("Business & Tax Snapshot")
        kpi_layout = QHBoxLayout(kpi_box)
        self.kpi_receivables = QLabel("Receivables: ₹0.00")
        self.kpi_due_alerts = QLabel("Due Reminders: 0")
        self.kpi_active_quotes = QLabel("Active Quotations: 0")
        self.kpi_month_surplus = QLabel("This Month Net Surplus: ₹0.00")
        for lbl in (
            self.kpi_receivables,
            self.kpi_due_alerts,
            self.kpi_active_quotes,
            self.kpi_month_surplus,
        ):
            lbl.setStyleSheet("font-size: 14px; font-weight: bold; padding: 8px;")
            kpi_layout.addWidget(lbl)
        layout.addWidget(kpi_box)

        self.queue_table = QTableWidget(0, 6)
        self.queue_table.setHorizontalHeaderLabels([
            "Type", "Record No.", "Customer", "Amount / Balance", "Status", "Action Reason",
        ])
        self.queue_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.queue_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.queue_table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(QLabel("<b>Today's Action Queue (Due/Overdue Invoices & Quotation Follow-ups)</b>"))
        layout.addWidget(self.queue_table)
        return w

    def reload_all(self) -> None:
        try:
            data = self.store.read_all()
            check = evaluate_reminders(self.store, apply_status_updates=False, log_alerts=False)
        except (SchemaValidationError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Workbook Error", str(exc))
            return

        total_rec = sum(max(0.0, i["Payment Balance"]) for i in data["invoices"])
        active_q = sum(
            1 for q in data["quotations"] if q["Current Status"] in ("Sent", "Follow-up Due", "Negotiation")
        )
        today = dt.date.today()
        month_inv = sum(
            i["Base Amount (INR)"]
            for i in data["invoices"]
            if i["Invoice Generated Date"]
            and i["Invoice Generated Date"].year == today.year
            and i["Invoice Generated Date"].month == today.month
        )
        month_exp = sum(
            e["Base Amount (INR)"]
            for e in data["expenses"]
            if e["Expense Date"]
            and e["Expense Date"].year == today.year
            and e["Expense Date"].month == today.month
            and e["Claimable for Tax"].lower() == "yes"
        )

        self.kpi_receivables.setText(f"Receivables: {format_inr(total_rec)}")
        self.kpi_due_alerts.setText(
            f"Due Reminders: {len(check.invoice_alerts)} Inv / {len(check.quotation_alerts)} Qtn"
        )
        self.kpi_active_quotes.setText(f"Active Quotations: {active_q}")
        self.kpi_month_surplus.setText(f"This Month Surplus: {format_inr(month_inv - month_exp)}")

        all_alerts = check.invoice_alerts + check.quotation_alerts
        self.queue_table.setRowCount(len(all_alerts))
        for r, item in enumerate(all_alerts):
            vals = [
                item.record_type,
                item.record_no,
                item.customer_name,
                format_inr(item.amount),
                item.status,
                item.reason,
            ]
            for col, val in enumerate(vals):
                self.queue_table.setItem(r, col, QTableWidgetItem(val))

        self.invoices_tab.refresh(data["invoices"], data["customers"])
        self.quotations_tab.refresh(data["quotations"], data["customers"])
        self.expenses_tab.refresh(data["expenses"])
        self.customers_tab.refresh(data["customers"])

    def _run_morning_check_now(self) -> None:
        try:
            res = evaluate_reminders(self.store, apply_status_updates=True, log_alerts=True)
            title, body = format_notification_message(res)
            if res.has_alerts:
                send_notification(title, body)
            self.reload_all()
            QMessageBox.information(self, "Morning Check Complete", body)
        except WorkbookLockedError as exc:
            QMessageBox.warning(self, "Excel Locked", str(exc))

    def _reload_from_excel(self) -> None:
        self.reload_all()
        try:
            issues = self.store.validate_workbook_integrity()
        except (SchemaValidationError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Excel Reload Error", str(exc))
            return
        if issues:
            preview = "\n".join(f"• {i}" for i in issues[:12])
            if len(issues) > 12:
                preview += f"\n... and {len(issues) - 12} more."
            QMessageBox.warning(
                self,
                "Manual Excel Edit Issues Detected",
                f"Reloaded {self.cfg.excel_file.name}, but found {len(issues)} issue(s) to fix in Excel:\n\n{preview}",
            )
        else:
            QMessageBox.information(
                self,
                "Excel Reloaded",
                f"Successfully reloaded {self.cfg.excel_file.name}. All sheets and formulas look good.",
            )

    def _open_master_excel(self) -> None:
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.cfg.excel_file)))

    def _open_about(self) -> None:
        AboutDialog(self.cfg, self).exec()

    def _open_settings(self) -> None:
        dlg = SettingsDialog(self.cfg, self)
        if dlg.exec() == QDialog.Accepted:
            self.cfg = dlg.apply_to(self.cfg)
            save_config(self.cfg)
            self.store = ExcelStore(self.cfg.excel_file)
            self.store.ensure_workbook()
            self.setWindowTitle(f"{self.cfg.business_name} — MSME Business & Tax Tracker")
            self.title_label.setText(self._header_text())
            self.reload_all()
