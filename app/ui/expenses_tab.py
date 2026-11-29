"""Company Expenses tab with categories, GST/ITC, Claimable flag, and receipt file picker."""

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
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.config import format_inr
from app.excel_store import (
    EXPENSE_CATEGORIES,
    PAYMENT_MODES_EXPENSE,
    ExcelStore,
    WorkbookLockedError,
)


class AddExpenseDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Add Company Expense")
        self.setMinimumWidth(460)
        layout = QFormLayout(self)

        self.date_edit = QDateEdit(QDate.currentDate())
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("yyyy-MM-dd")
        self.vendor_edit = QLineEdit()
        self.gstin_edit = QLineEdit()
        self.gstin_edit.setPlaceholderText("15-char Vendor GSTIN (for ITC)")
        self.cat_combo = QComboBox()
        self.cat_combo.addItems(EXPENSE_CATEGORIES)
        self.desc_edit = QLineEdit()
        self.bill_edit = QLineEdit()
        self.base_spin = QDoubleSpinBox()
        self.base_spin.setRange(0.0, 1e9)
        self.base_spin.setDecimals(2)
        self.gst_spin = QDoubleSpinBox()
        self.gst_spin.setRange(0.0, 1e9)
        self.gst_spin.setDecimals(2)
        self.mode_combo = QComboBox()
        self.mode_combo.addItems(PAYMENT_MODES_EXPENSE)
        self.claim_combo = QComboBox()
        self.claim_combo.addItems(["Yes", "No"])

        receipt_row = QHBoxLayout()
        self.receipt_edit = QLineEdit()
        browse_btn = QPushButton("Browse...")
        browse_btn.clicked.connect(self._pick_receipt)
        receipt_row.addWidget(self.receipt_edit)
        receipt_row.addWidget(browse_btn)

        layout.addRow("Expense Date *:", self.date_edit)
        layout.addRow("Vendor Name *:", self.vendor_edit)
        layout.addRow("Vendor GSTIN:", self.gstin_edit)
        layout.addRow("Category *:", self.cat_combo)
        layout.addRow("Description:", self.desc_edit)
        layout.addRow("Bill / Invoice Ref No.:", self.bill_edit)
        layout.addRow("Base Amount (INR) *:", self.base_spin)
        layout.addRow("Input GST (INR):", self.gst_spin)
        layout.addRow("Payment Mode:", self.mode_combo)
        layout.addRow("Claimable for Tax:", self.claim_combo)
        layout.addRow("Receipt File Path:", receipt_row)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)

    def _pick_receipt(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Select Receipt / Bill")
        if path:
            self.receipt_edit.setText(path)

    def get_data(self) -> dict:
        qd = self.date_edit.date()
        return {
            "Expense Date": dt.date(qd.year(), qd.month(), qd.day()),
            "Vendor Name": self.vendor_edit.text().strip(),
            "Vendor GSTIN": self.gstin_edit.text().strip().upper(),
            "Expense Category": self.cat_combo.currentText(),
            "Description": self.desc_edit.text().strip(),
            "Bill / Invoice Ref No.": self.bill_edit.text().strip(),
            "Base Amount (INR)": self.base_spin.value(),
            "Input GST (INR)": self.gst_spin.value(),
            "Payment Mode": self.mode_combo.currentText(),
            "Claimable for Tax": self.claim_combo.currentText(),
            "Receipt File Path": self.receipt_edit.text().strip(),
        }


class ExpensesTab(QWidget):
    def __init__(self, get_store: Callable[[], ExcelStore], on_change: Callable[[], None]) -> None:
        super().__init__()
        self.get_store = get_store
        self.on_change = on_change
        self._expenses: list[dict] = []

        layout = QVBoxLayout(self)
        top_bar = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Filter expenses by vendor, category, or bill ref...")
        self.search_edit.textChanged.connect(self._render_table)
        add_btn = QPushButton("+ Add Expense")
        add_btn.clicked.connect(self._add_expense)
        top_bar.addWidget(self.search_edit)
        top_bar.addWidget(add_btn)
        layout.addLayout(top_bar)

        self.table = QTableWidget(0, 9)
        self.table.setHorizontalHeaderLabels([
            "Expense ID", "Date", "Vendor", "Category", "Bill Ref",
            "Base (INR)", "Input GST", "Total", "Claimable",
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table)

    def refresh(self, expenses: list[dict]) -> None:
        self._expenses = expenses
        self._render_table()

    def _render_table(self) -> None:
        q = self.search_edit.text().strip().lower()
        filtered = [
            e for e in self._expenses
            if not q
            or q in e["Vendor Name"].lower()
            or q in e["Expense Category"].lower()
            or q in e["Bill / Invoice Ref No."].lower()
        ]
        self.table.setRowCount(len(filtered))
        for r, exp in enumerate(filtered):
            vals = [
                exp["Expense ID"],
                exp["Expense Date"].isoformat() if exp["Expense Date"] else "",
                exp["Vendor Name"],
                exp["Expense Category"],
                exp["Bill / Invoice Ref No."],
                format_inr(exp["Base Amount (INR)"]),
                format_inr(exp["Input GST (INR)"]),
                format_inr(exp["Total Expense (INR)"]),
                exp["Claimable for Tax"],
            ]
            for col, val in enumerate(vals):
                self.table.setItem(r, col, QTableWidgetItem(val))

    def _add_expense(self) -> None:
        dlg = AddExpenseDialog(self)
        if dlg.exec() != QDialog.Accepted:
            return
        data = dlg.get_data()
        if not data["Vendor Name"]:
            QMessageBox.warning(self, "Validation", "Vendor Name is required.")
            return
        try:
            self.get_store().add_expense(data)
            self.on_change()
        except (ValueError, WorkbookLockedError) as exc:
            QMessageBox.warning(self, "Error", str(exc))
