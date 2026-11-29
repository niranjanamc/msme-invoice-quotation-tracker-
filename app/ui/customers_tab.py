"""Customer Master Registry tab (zero re-entry for repeat clients)."""

from __future__ import annotations

from typing import Callable

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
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
from app.excel_store import ExcelStore, WorkbookLockedError


class NewCustomerDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Register New Customer")
        self.setMinimumWidth(420)
        layout = QFormLayout(self)

        self.name_edit = QLineEdit()
        self.contact_edit = QLineEdit()
        self.phone_edit = QLineEdit()
        self.email_edit = QLineEdit()
        self.gstin_edit = QLineEdit()
        self.gstin_edit.setPlaceholderText("15-char GSTIN (optional)")
        self.address_edit = QLineEdit()
        self.inv_rem_spin = QSpinBox()
        self.inv_rem_spin.setRange(1, 365)
        self.inv_rem_spin.setValue(15)
        self.qtn_rem_spin = QSpinBox()
        self.qtn_rem_spin.setRange(1, 365)
        self.qtn_rem_spin.setValue(5)

        layout.addRow("Customer Name *:", self.name_edit)
        layout.addRow("Contact Person:", self.contact_edit)
        layout.addRow("Phone / WhatsApp:", self.phone_edit)
        layout.addRow("Email:", self.email_edit)
        layout.addRow("GSTIN:", self.gstin_edit)
        layout.addRow("Billing Address:", self.address_edit)
        layout.addRow("Default Invoice Reminder (Days):", self.inv_rem_spin)
        layout.addRow("Default Quote Cadence (Days):", self.qtn_rem_spin)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def get_data(self) -> dict:
        return {
            "Customer Name": self.name_edit.text().strip(),
            "Contact Person": self.contact_edit.text().strip(),
            "Phone / WhatsApp": self.phone_edit.text().strip(),
            "Email": self.email_edit.text().strip(),
            "GSTIN": self.gstin_edit.text().strip().upper(),
            "Billing Address": self.address_edit.text().strip(),
            "Default Invoice Reminder (Days)": self.inv_rem_spin.value(),
            "Default Quote Cadence (Days)": self.qtn_rem_spin.value(),
        }


class CustomersTab(QWidget):
    def __init__(self, get_store: Callable[[], ExcelStore], on_change: Callable[[], None]) -> None:
        super().__init__()
        self.get_store = get_store
        self.on_change = on_change
        self._customers: list[dict] = []

        layout = QVBoxLayout(self)
        top_bar = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Search customer by name, GSTIN, or contact...")
        self.search_edit.textChanged.connect(self._render_table)
        add_btn = QPushButton("+ Register New Customer")
        add_btn.clicked.connect(self._add_customer)
        top_bar.addWidget(self.search_edit)
        top_bar.addWidget(add_btn)
        layout.addLayout(top_bar)

        self.table = QTableWidget(0, 9)
        self.table.setHorizontalHeaderLabels([
            "ID", "Customer Name", "Contact Person", "Phone", "Email",
            "GSTIN", "Inv Rem (d)", "Quote Rem (d)", "Outstanding",
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table)

    def refresh(self, customers: list[dict]) -> None:
        self._customers = customers
        self._render_table()

    def _render_table(self) -> None:
        q = self.search_edit.text().strip().lower()
        filtered = [
            c for c in self._customers
            if not q
            or q in c["Customer Name"].lower()
            or q in c["GSTIN"].lower()
            or q in c["Contact Person"].lower()
        ]
        self.table.setRowCount(len(filtered))
        for r, c in enumerate(filtered):
            vals = [
                c["Customer ID"],
                c["Customer Name"],
                c["Contact Person"],
                c["Phone / WhatsApp"],
                c["Email"],
                c["GSTIN"],
                str(c["Default Invoice Reminder (Days)"]),
                str(c["Default Quote Cadence (Days)"]),
                format_inr(c["Outstanding Balance (INR)"]),
            ]
            for col, val in enumerate(vals):
                self.table.setItem(r, col, QTableWidgetItem(val))

    def _add_customer(self) -> None:
        dlg = NewCustomerDialog(self)
        if dlg.exec() != QDialog.Accepted:
            return
        data = dlg.get_data()
        if not data["Customer Name"]:
            QMessageBox.warning(self, "Validation", "Customer Name is required.")
            return
        try:
            self.get_store().add_customer(data)
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))
