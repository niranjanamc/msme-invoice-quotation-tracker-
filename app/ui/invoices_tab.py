"""Invoices tab: list, create with customer auto-fill, record payment, and log follow-up/snooze."""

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
from app.excel_store import PAYMENT_MODES_INVOICE, ExcelStore, WorkbookLockedError
from app.reminder_engine import log_invoice_followup, record_invoice_payment


class NewInvoiceDialog(QDialog):
    def __init__(
        self,
        customers: list[dict],
        parent: QWidget | None = None,
        prefill: dict | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Create New Invoice")
        self.setMinimumWidth(460)
        self._customers = {c["Customer Name"]: c for c in customers}

        layout = QFormLayout(self)
        self.cust_combo = QComboBox()
        self.cust_combo.setEditable(True)
        self.cust_combo.addItems(sorted(self._customers.keys()))
        self.cust_combo.currentTextChanged.connect(self._on_customer_changed)

        self.cust_info_label = QLabel("")
        self.gen_date = QDateEdit(QDate.currentDate())
        self.gen_date.setCalendarPopup(True)
        self.gen_date.setDisplayFormat("yyyy-MM-dd")

        self.due_date = QDateEdit(QDate.currentDate().addDays(30))
        self.due_date.setCalendarPopup(True)
        self.due_date.setDisplayFormat("yyyy-MM-dd")

        self.base_spin = QDoubleSpinBox()
        self.base_spin.setRange(0.0, 1e10)
        self.base_spin.setDecimals(2)

        self.gst_combo = QComboBox()
        self.gst_combo.addItems(["18%", "12%", "5%", "28%", "0%"])

        self.rem_spin = QSpinBox()
        self.rem_spin.setRange(1, 365)
        self.rem_spin.setValue(15)

        self.notes_edit = QLineEdit()

        layout.addRow("Customer Name *:", self.cust_combo)
        layout.addRow("Customer Info:", self.cust_info_label)
        layout.addRow("Invoice Date *:", self.gen_date)
        layout.addRow("Due Date *:", self.due_date)
        layout.addRow("Base Amount (INR) *:", self.base_spin)
        layout.addRow("GST %:", self.gst_combo)
        layout.addRow("Reminder Period (Days) *:", self.rem_spin)
        layout.addRow("Notes:", self.notes_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

        if prefill:
            if prefill.get("Customer Name"):
                self.cust_combo.setCurrentText(prefill["Customer Name"])
            if prefill.get("Base Amount (INR)") is not None:
                self.base_spin.setValue(float(prefill["Base Amount (INR)"]))
            if prefill.get("Reminder Period (Days)"):
                self.rem_spin.setValue(int(prefill["Reminder Period (Days)"]))
            if prefill.get("Last Follow-up Notes"):
                self.notes_edit.setText(prefill["Last Follow-up Notes"])
        self._on_customer_changed(self.cust_combo.currentText())

    def _on_customer_changed(self, name: str) -> None:
        cust = self._customers.get(name.strip())
        if cust:
            self.rem_spin.setValue(cust["Default Invoice Reminder (Days)"])
            self.cust_info_label.setText(
                f"{cust['Contact Person']} | {cust['Phone / WhatsApp']} | GSTIN: {cust['GSTIN'] or 'N/A'}"
            )
        else:
            self.cust_info_label.setText("New/unregistered customer name")

    def get_data(self) -> dict:
        gd = self.gen_date.date()
        dd = self.due_date.date()
        gst_pct = float(self.gst_combo.currentText().replace("%", "")) / 100.0
        return {
            "Customer Name": self.cust_combo.currentText().strip(),
            "Invoice Generated Date": dt.date(gd.year(), gd.month(), gd.day()),
            "Due Date": dt.date(dd.year(), dd.month(), dd.day()),
            "Base Amount (INR)": self.base_spin.value(),
            "GST %": gst_pct,
            "Reminder Period (Days)": self.rem_spin.value(),
            "Last Follow-up Notes": self.notes_edit.text().strip(),
        }


class RecordPaymentDialog(QDialog):
    def __init__(self, invoice: dict, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Record Payment — {invoice['Invoice No.']}")
        self.setMinimumWidth(400)
        layout = QFormLayout(self)

        layout.addRow("Customer:", QLabel(invoice["Customer Name"]))
        layout.addRow("Current Balance:", QLabel(format_inr(invoice["Payment Balance"])))

        self.amount_spin = QDoubleSpinBox()
        self.amount_spin.setRange(0.0, 1e10)
        self.amount_spin.setDecimals(2)
        self.amount_spin.setValue(max(0.0, invoice["Payment Balance"]))

        self.tds_spin = QDoubleSpinBox()
        self.tds_spin.setRange(0.0, 1e10)
        self.tds_spin.setDecimals(2)

        self.pay_date = QDateEdit(QDate.currentDate())
        self.pay_date.setCalendarPopup(True)
        self.pay_date.setDisplayFormat("yyyy-MM-dd")

        self.mode_combo = QComboBox()
        self.mode_combo.addItems(PAYMENT_MODES_INVOICE)
        self.notes_edit = QLineEdit()

        layout.addRow("Amount Received (INR) *:", self.amount_spin)
        layout.addRow("TDS Deducted (INR):", self.tds_spin)
        layout.addRow("Payment Date:", self.pay_date)
        layout.addRow("Payment Mode:", self.mode_combo)
        layout.addRow("Notes:", self.notes_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)


class InvoiceFollowupDialog(QDialog):
    def __init__(self, invoice: dict, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Log Follow-up / Reset Timer — {invoice['Invoice No.']}")
        self.setMinimumWidth(400)
        layout = QFormLayout(self)

        self.fu_date = QDateEdit(QDate.currentDate())
        self.fu_date.setCalendarPopup(True)
        self.fu_date.setDisplayFormat("yyyy-MM-dd")

        self.rem_spin = QSpinBox()
        self.rem_spin.setRange(1, 365)
        self.rem_spin.setValue(invoice["Reminder Period (Days)"])

        self.action_combo = QComboBox()
        self.action_combo.addItems(["Call", "Email", "WhatsApp", "Snooze"])
        self.notes_edit = QLineEdit()

        layout.addRow("Follow-up Date:", self.fu_date)
        layout.addRow("Reminder Period (Days):", self.rem_spin)
        layout.addRow("Action Taken:", self.action_combo)
        layout.addRow("Notes:", self.notes_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)


class InvoicesTab(QWidget):
    def __init__(self, get_store: Callable[[], ExcelStore], on_change: Callable[[], None]) -> None:
        super().__init__()
        self.get_store = get_store
        self.on_change = on_change
        self._invoices: list[dict] = []
        self._customers: list[dict] = []

        layout = QVBoxLayout(self)
        top_bar = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Filter by invoice no., customer, or status...")
        self.search_edit.textChanged.connect(self._render_table)

        add_btn = QPushButton("+ Create Invoice")
        add_btn.clicked.connect(self._create_invoice)
        pay_btn = QPushButton("Record Payment")
        pay_btn.clicked.connect(self._record_payment)
        fu_btn = QPushButton("Log Follow-up / Snooze")
        fu_btn.clicked.connect(self._log_followup)

        top_bar.addWidget(self.search_edit)
        top_bar.addWidget(add_btn)
        top_bar.addWidget(pay_btn)
        top_bar.addWidget(fu_btn)
        layout.addLayout(top_bar)

        self.table = QTableWidget(0, 10)
        self.table.setHorizontalHeaderLabels([
            "Invoice No.", "Date", "Customer", "Total (INR)", "Received",
            "Balance", "Due Date", "Rem (d)", "Next Reminder", "Status",
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table)

    def refresh(self, invoices: list[dict], customers: list[dict]) -> None:
        self._invoices = invoices
        self._customers = customers
        self._render_table()

    def _filtered(self) -> list[dict]:
        q = self.search_edit.text().strip().lower()
        return [
            i for i in self._invoices
            if not q
            or q in i["Invoice No."].lower()
            or q in i["Customer Name"].lower()
            or q in i["Payment Status"].lower()
        ]

    def _render_table(self) -> None:
        rows = self._filtered()
        self.table.setRowCount(len(rows))
        for r, inv in enumerate(rows):
            vals = [
                inv["Invoice No."],
                inv["Invoice Generated Date"].isoformat() if inv["Invoice Generated Date"] else "",
                inv["Customer Name"],
                format_inr(inv["Invoice Total Value"]),
                format_inr(inv["Payment Received"]),
                format_inr(inv["Payment Balance"]),
                inv["Due Date"].isoformat() if inv["Due Date"] else "",
                str(inv["Reminder Period (Days)"]),
                inv["Next Reminder Date"].isoformat() if inv["Next Reminder Date"] else "",
                inv["Payment Status"],
            ]
            for col, val in enumerate(vals):
                self.table.setItem(r, col, QTableWidgetItem(val))

    def _selected_invoice(self) -> dict | None:
        row = self.table.currentRow()
        rows = self._filtered()
        if row < 0 or row >= len(rows):
            QMessageBox.information(self, "Select Row", "Please select an invoice row first.")
            return None
        return rows[row]

    def _create_invoice(self) -> None:
        dlg = NewInvoiceDialog(self._customers, self)
        if dlg.exec() != QDialog.Accepted:
            return
        data = dlg.get_data()
        if not data["Customer Name"] or data["Base Amount (INR)"] <= 0:
            QMessageBox.warning(self, "Validation", "Customer Name and positive Base Amount are required.")
            return
        try:
            self.get_store().add_invoice(data)
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))

    def _record_payment(self) -> None:
        inv = self._selected_invoice()
        if not inv:
            return
        dlg = RecordPaymentDialog(inv, self)
        if dlg.exec() != QDialog.Accepted:
            return
        qd = dlg.pay_date.date()
        try:
            record_invoice_payment(
                self.get_store(),
                inv["Invoice No."],
                amount_received=dlg.amount_spin.value(),
                tds_deducted=dlg.tds_spin.value(),
                payment_date=dt.date(qd.year(), qd.month(), qd.day()),
                payment_mode=dlg.mode_combo.currentText(),
                notes=dlg.notes_edit.text().strip(),
            )
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))

    def _log_followup(self) -> None:
        inv = self._selected_invoice()
        if not inv:
            return
        dlg = InvoiceFollowupDialog(inv, self)
        if dlg.exec() != QDialog.Accepted:
            return
        qd = dlg.fu_date.date()
        try:
            log_invoice_followup(
                self.get_store(),
                inv["Invoice No."],
                followup_date=dt.date(qd.year(), qd.month(), qd.day()),
                new_reminder_days=dlg.rem_spin.value(),
                action_taken=dlg.action_combo.currentText(),
                notes=dlg.notes_edit.text().strip(),
            )
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))
