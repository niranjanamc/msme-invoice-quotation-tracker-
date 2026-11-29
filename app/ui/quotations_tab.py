"""Quotations tab: list, create with customer auto-fill, log follow-up, and Convert to Invoice."""

from __future__ import annotations

import datetime as dt
from typing import Callable

from PySide6.QtCore import QDate
from PySide6.QtWidgets import (
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.config import format_inr
from app.excel_store import QUOTATION_STATUSES, ExcelStore, WorkbookLockedError
from app.reminder_engine import convert_quotation_to_invoice, log_quotation_followup


class NewQuotationDialog(QDialog):
    def __init__(self, customers: list[dict], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Create New Quotation")
        self.setMinimumWidth(460)
        self._customers = {c["Customer Name"]: c for c in customers}

        layout = QFormLayout(self)
        self.cust_combo = QComboBox()
        self.cust_combo.setEditable(True)
        self.cust_combo.addItems(sorted(self._customers.keys()))
        self.cust_combo.currentTextChanged.connect(self._on_customer_changed)

        self.q_date = QDateEdit(QDate.currentDate())
        self.q_date.setCalendarPopup(True)
        self.q_date.setDisplayFormat("yyyy-MM-dd")

        self.valid_until = QDateEdit(QDate.currentDate().addDays(30))
        self.valid_until.setCalendarPopup(True)
        self.valid_until.setDisplayFormat("yyyy-MM-dd")

        self.scope_edit = QLineEdit()
        self.val_spin = QDoubleSpinBox()
        self.val_spin.setRange(0.0, 1e10)
        self.val_spin.setDecimals(2)

        self.rem_spin = QSpinBox()
        self.rem_spin.setRange(1, 365)
        self.rem_spin.setValue(5)

        self.status_combo = QComboBox()
        self.status_combo.addItems(QUOTATION_STATUSES)
        self.status_combo.setCurrentText("Sent")

        self.notes_edit = QLineEdit()

        layout.addRow("Customer Name *:", self.cust_combo)
        layout.addRow("Quotation Date *:", self.q_date)
        layout.addRow("Valid Until Date *:", self.valid_until)
        layout.addRow("Project / Scope Summary:", self.scope_edit)
        layout.addRow("Quotation Value (INR) *:", self.val_spin)
        layout.addRow("Reminder Period (Days) *:", self.rem_spin)
        layout.addRow("Status:", self.status_combo)
        layout.addRow("Notes:", self.notes_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)
        self._on_customer_changed(self.cust_combo.currentText())

    def _on_customer_changed(self, name: str) -> None:
        cust = self._customers.get(name.strip())
        if cust:
            self.rem_spin.setValue(cust["Default Quote Cadence (Days)"])

    def get_data(self) -> dict:
        qd = self.q_date.date()
        vd = self.valid_until.date()
        return {
            "Customer Name": self.cust_combo.currentText().strip(),
            "Quotation Date": dt.date(qd.year(), qd.month(), qd.day()),
            "Valid Until Date": dt.date(vd.year(), vd.month(), vd.day()),
            "Project / Scope Summary": self.scope_edit.text().strip(),
            "Quotation Value (INR)": self.val_spin.value(),
            "Reminder Period (Days)": self.rem_spin.value(),
            "Current Status": self.status_combo.currentText(),
            "Notes": self.notes_edit.text().strip(),
        }


class QuotationFollowupDialog(QDialog):
    def __init__(self, quotation: dict, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Log Quotation Follow-up — {quotation['Quotation No.']}")
        self.setMinimumWidth(400)
        layout = QFormLayout(self)

        self.fu_date = QDateEdit(QDate.currentDate())
        self.fu_date.setCalendarPopup(True)
        self.fu_date.setDisplayFormat("yyyy-MM-dd")

        self.rem_spin = QSpinBox()
        self.rem_spin.setRange(1, 365)
        self.rem_spin.setValue(quotation["Reminder Period (Days)"])

        self.status_combo = QComboBox()
        self.status_combo.addItems(QUOTATION_STATUSES)
        self.status_combo.setCurrentText(quotation["Current Status"])

        self.action_combo = QComboBox()
        self.action_combo.addItems(["Call", "Email", "WhatsApp", "Snooze"])
        self.notes_edit = QLineEdit(quotation["Notes"])

        layout.addRow("Follow-up Date:", self.fu_date)
        layout.addRow("Reminder Period (Days):", self.rem_spin)
        layout.addRow("New Status:", self.status_combo)
        layout.addRow("Action Taken:", self.action_combo)
        layout.addRow("Notes:", self.notes_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)


class ConvertToInvoiceDialog(QDialog):
    def __init__(self, quotation: dict, default_rem: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Convert {quotation['Quotation No.']} to Invoice")
        self.setMinimumWidth(400)
        layout = QFormLayout(self)

        layout.addRow("Customer:", QLabel(quotation["Customer Name"]))
        self.base_spin = QDoubleSpinBox()
        self.base_spin.setRange(0.0, 1e10)
        self.base_spin.setDecimals(2)
        self.base_spin.setValue(quotation["Quotation Value (INR)"])

        self.gst_combo = QComboBox()
        self.gst_combo.addItems(["18%", "12%", "5%", "28%", "0%"])

        self.rem_spin = QSpinBox()
        self.rem_spin.setRange(1, 365)
        self.rem_spin.setValue(default_rem)

        self.due_spin = QSpinBox()
        self.due_spin.setRange(0, 365)
        self.due_spin.setValue(30)

        layout.addRow("Base Amount (INR):", self.base_spin)
        layout.addRow("GST %:", self.gst_combo)
        layout.addRow("Invoice Reminder Period (Days):", self.rem_spin)
        layout.addRow("Payment Terms (Days):", self.due_spin)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)


class QuotationsTab(QWidget):
    def __init__(self, get_store: Callable[[], ExcelStore], on_change: Callable[[], None]) -> None:
        super().__init__()
        self.get_store = get_store
        self.on_change = on_change
        self._quotations: list[dict] = []
        self._customers: list[dict] = []

        layout = QVBoxLayout(self)
        top_bar = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Filter quotations by no., customer, or status...")
        self.search_edit.textChanged.connect(self._render_table)

        add_btn = QPushButton("+ Create Quotation")
        add_btn.clicked.connect(self._create_quotation)
        fu_btn = QPushButton("Log Follow-up")
        fu_btn.clicked.connect(self._log_followup)
        conv_btn = QPushButton("Convert to Invoice")
        conv_btn.clicked.connect(self._convert_to_invoice)

        top_bar.addWidget(self.search_edit)
        top_bar.addWidget(add_btn)
        top_bar.addWidget(fu_btn)
        top_bar.addWidget(conv_btn)
        layout.addLayout(top_bar)

        self.table = QTableWidget(0, 9)
        self.table.setHorizontalHeaderLabels([
            "Quotation No.", "Date", "Customer", "Scope", "Value (INR)",
            "Valid Until", "Rem (d)", "Next Follow-up", "Status",
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table)

    def refresh(self, quotations: list[dict], customers: list[dict]) -> None:
        self._quotations = quotations
        self._customers = customers
        self._render_table()

    def _filtered(self) -> list[dict]:
        q = self.search_edit.text().strip().lower()
        return [
            item for item in self._quotations
            if not q
            or q in item["Quotation No."].lower()
            or q in item["Customer Name"].lower()
            or q in item["Current Status"].lower()
        ]

    def _render_table(self) -> None:
        rows = self._filtered()
        self.table.setRowCount(len(rows))
        for r, qtn in enumerate(rows):
            vals = [
                qtn["Quotation No."],
                qtn["Quotation Date"].isoformat() if qtn["Quotation Date"] else "",
                qtn["Customer Name"],
                qtn["Project / Scope Summary"],
                format_inr(qtn["Quotation Value (INR)"]),
                qtn["Valid Until Date"].isoformat() if qtn["Valid Until Date"] else "",
                str(qtn["Reminder Period (Days)"]),
                qtn["Next Follow-up Date"].isoformat() if qtn["Next Follow-up Date"] else "",
                qtn["Current Status"],
            ]
            for col, val in enumerate(vals):
                self.table.setItem(r, col, QTableWidgetItem(val))

    def _selected_quotation(self) -> dict | None:
        row = self.table.currentRow()
        rows = self._filtered()
        if row < 0 or row >= len(rows):
            QMessageBox.information(self, "Select Row", "Please select a quotation row first.")
            return None
        return rows[row]

    def _create_quotation(self) -> None:
        dlg = NewQuotationDialog(self._customers, self)
        if dlg.exec() != QDialog.Accepted:
            return
        data = dlg.get_data()
        if not data["Customer Name"] or data["Quotation Value (INR)"] <= 0:
            QMessageBox.warning(self, "Validation", "Customer Name and positive Quotation Value are required.")
            return
        try:
            self.get_store().add_quotation(data)
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))

    def _log_followup(self) -> None:
        qtn = self._selected_quotation()
        if not qtn:
            return
        dlg = QuotationFollowupDialog(qtn, self)
        if dlg.exec() != QDialog.Accepted:
            return
        qd = dlg.fu_date.date()
        try:
            log_quotation_followup(
                self.get_store(),
                qtn["Quotation No."],
                followup_date=dt.date(qd.year(), qd.month(), qd.day()),
                new_reminder_days=dlg.rem_spin.value(),
                new_status=dlg.status_combo.currentText(),
                action_taken=dlg.action_combo.currentText(),
                notes=dlg.notes_edit.text().strip(),
            )
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))

    def _convert_to_invoice(self) -> None:
        qtn = self._selected_quotation()
        if not qtn:
            return
        if qtn["Converted Invoice No."]:
            QMessageBox.information(
                self, "Already Converted", f"Already converted to {qtn['Converted Invoice No.']}."
            )
            return
        cust = next(
            (c for c in self._customers if c["Customer Name"].lower() == qtn["Customer Name"].lower()),
            None,
        )
        default_rem = cust["Default Invoice Reminder (Days)"] if cust else 15
        dlg = ConvertToInvoiceDialog(qtn, default_rem, self)
        if dlg.exec() != QDialog.Accepted:
            return
        gst_pct = float(dlg.gst_combo.currentText().replace("%", "")) / 100.0
        try:
            inv_no = convert_quotation_to_invoice(
                self.get_store(),
                qtn["Quotation No."],
                gst_pct=gst_pct,
                reminder_days=dlg.rem_spin.value(),
                due_days=dlg.due_spin.value(),
                base_amount=dlg.base_spin.value(),
            )
            self.on_change()
            QMessageBox.information(
                self, "Converted", f"Created Invoice {inv_no} from {qtn['Quotation No.']}."
            )
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))
