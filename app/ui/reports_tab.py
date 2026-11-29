"""Reports tab: Monthly / Indian FY Quarterly / Custom Date selector + Dual CA & Quotation exports."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Callable

from PySide6.QtCore import QDate
from PySide6.QtWidgets import (
    QComboBox,
    QDateEdit,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from app.config import AppConfig, format_inr
from app.excel_store import ExcelStore
from app.report_generator import (
    CAFinancialReport,
    QuotationPipelineReport,
    export_ca_report_html,
    export_ca_report_pdf,
    export_ca_report_xlsx,
    export_quotation_report_html,
    export_quotation_report_pdf,
    export_quotation_report_xlsx,
    fy_quarter_range,
    generate_ca_financial_report,
    generate_quotation_pipeline_report,
    month_range,
)


class ReportsTab(QWidget):
    def __init__(self, get_store: Callable[[], ExcelStore], get_config: Callable[[], AppConfig]) -> None:
        super().__init__()
        self.get_store = get_store
        self.get_config = get_config
        self._ca_report: CAFinancialReport | None = None
        self._qtn_report: QuotationPipelineReport | None = None

        layout = QVBoxLayout(self)

        # Duration selector bar
        dur_box = QGroupBox("Report Period (Monthly / Indian FY Quarter / Custom Date Range)")
        dur_layout = QHBoxLayout(dur_box)

        self.mode_combo = QComboBox()
        self.mode_combo.addItems(["Monthly", "Indian FY Quarterly", "Custom Date Range"])
        self.mode_combo.currentTextChanged.connect(self._on_mode_changed)

        today = dt.date.today()
        self.year_spin = QSpinBox()
        self.year_spin.setRange(2020, 2040)
        self.year_spin.setValue(today.year)

        self.month_combo = QComboBox()
        self.month_combo.addItems([f"{m:02d}" for m in range(1, 13)])
        self.month_combo.setCurrentIndex(today.month - 1)

        self.quarter_combo = QComboBox()
        self.quarter_combo.addItems([
            "Q1 (Apr-Jun)",
            "Q2 (Jul-Sep)",
            "Q3 (Oct-Dec)",
            "Q4 (Jan-Mar)",
        ])

        self.start_date_edit = QDateEdit(QDate(today.year, today.month, 1))
        self.start_date_edit.setCalendarPopup(True)
        self.start_date_edit.setDisplayFormat("yyyy-MM-dd")
        self.end_date_edit = QDateEdit(QDate.currentDate())
        self.end_date_edit.setCalendarPopup(True)
        self.end_date_edit.setDisplayFormat("yyyy-MM-dd")

        gen_btn = QPushButton("Generate Both Reports")
        gen_btn.clicked.connect(self.generate_reports)

        dur_layout.addWidget(QLabel("Mode:"))
        dur_layout.addWidget(self.mode_combo)
        dur_layout.addWidget(QLabel("Year / FY Start:"))
        dur_layout.addWidget(self.year_spin)
        dur_layout.addWidget(self.month_combo)
        dur_layout.addWidget(self.quarter_combo)
        dur_layout.addWidget(self.start_date_edit)
        dur_layout.addWidget(self.end_date_edit)
        dur_layout.addWidget(gen_btn)
        layout.addWidget(dur_box)

        # Two side-by-side report panels
        panels = QHBoxLayout()

        # Report 1: CA / Income Tax & GST Financial Report
        ca_box = QGroupBox("Report 1: CA / Income Tax & GST Financial Report (Invoices + Expenses)")
        ca_layout = QVBoxLayout(ca_box)
        self.ca_preview = QTextEdit()
        self.ca_preview.setReadOnly(True)
        ca_btns = QHBoxLayout()
        ca_xlsx = QPushButton("Export Excel (.xlsx)")
        ca_xlsx.clicked.connect(lambda: self._export_ca("xlsx"))
        ca_html = QPushButton("Export HTML")
        ca_html.clicked.connect(lambda: self._export_ca("html"))
        ca_pdf = QPushButton("Export PDF")
        ca_pdf.clicked.connect(lambda: self._export_ca("pdf"))
        ca_btns.addWidget(ca_xlsx)
        ca_btns.addWidget(ca_html)
        ca_btns.addWidget(ca_pdf)
        ca_layout.addWidget(self.ca_preview)
        ca_layout.addLayout(ca_btns)

        # Report 2: Quotation Pipeline Report
        q_box = QGroupBox("Report 2: Quotation Pipeline & Conversion Report")
        q_layout = QVBoxLayout(q_box)
        self.q_preview = QTextEdit()
        self.q_preview.setReadOnly(True)
        q_btns = QHBoxLayout()
        q_xlsx = QPushButton("Export Excel (.xlsx)")
        q_xlsx.clicked.connect(lambda: self._export_qtn("xlsx"))
        q_html = QPushButton("Export HTML")
        q_html.clicked.connect(lambda: self._export_qtn("html"))
        q_pdf = QPushButton("Export PDF")
        q_pdf.clicked.connect(lambda: self._export_qtn("pdf"))
        q_btns.addWidget(q_xlsx)
        q_btns.addWidget(q_html)
        q_btns.addWidget(q_pdf)
        q_layout.addWidget(self.q_preview)
        q_layout.addLayout(q_btns)

        panels.addWidget(ca_box)
        panels.addWidget(q_box)
        layout.addLayout(panels)

        self._on_mode_changed(self.mode_combo.currentText())

    def _on_mode_changed(self, mode: str) -> None:
        is_month = mode == "Monthly"
        is_qtr = mode == "Indian FY Quarterly"
        is_custom = mode == "Custom Date Range"
        self.year_spin.setVisible(is_month or is_qtr)
        self.month_combo.setVisible(is_month)
        self.quarter_combo.setVisible(is_qtr)
        self.start_date_edit.setVisible(is_custom)
        self.end_date_edit.setVisible(is_custom)

    def _selected_range(self) -> tuple[dt.date, dt.date]:
        mode = self.mode_combo.currentText()
        if mode == "Monthly":
            return month_range(self.year_spin.value(), int(self.month_combo.currentText()))
        if mode == "Indian FY Quarterly":
            return fy_quarter_range(self.year_spin.value(), self.quarter_combo.currentIndex() + 1)
        sd = self.start_date_edit.date()
        ed = self.end_date_edit.date()
        return dt.date(sd.year(), sd.month(), sd.day()), dt.date(ed.year(), ed.month(), ed.day())

    def generate_reports(self) -> None:
        start, end = self._selected_range()
        cfg = self.get_config()
        store = self.get_store()
        self._ca_report = generate_ca_financial_report(
            store,
            start,
            end,
            cfg.business_name,
            cfg.business_gstin,
            cfg.business_address,
            cfg.business_phone,
            cfg.business_email,
        )
        self._qtn_report = generate_quotation_pipeline_report(
            store,
            start,
            end,
            cfg.business_name,
            business_address=cfg.business_address,
        )

        ca = self._ca_report
        self.ca_preview.setPlainText(
            f"Period: {ca.start_date} to {ca.end_date}\n"
            f"Sales Invoices: {len(ca.sales_invoices)}\n"
            f"Invoiced Base Revenue: {format_inr(ca.total_invoiced_base)}\n"
            f"Output GST Collected: {format_inr(ca.output_gst)}\n"
            f"Total Cash Collected: {format_inr(ca.total_cash_collected)}\n"
            f"Outstanding Receivables: {format_inr(ca.outstanding_receivables)}\n"
            f"TDS Deducted: {format_inr(ca.tds_deducted)}\n"
            f"Claimable Expenses ({len(ca.claimable_expenses)}): {format_inr(ca.total_claimable_expenses_base)}\n"
            f"Input GST Paid (ITC): {format_inr(ca.input_gst_paid)}\n"
            f"Net Profit / Surplus: {format_inr(ca.net_profit_surplus)}\n"
            f"Estimated Net GST Payable: {format_inr(ca.estimated_net_gst)}"
        )

        qr = self._qtn_report
        lines = [
            f"Period: {qr.start_date} to {qr.end_date}",
            f"Total Quotations: {qr.total_quotations}",
            f"Total Quoted Value: {format_inr(qr.total_quoted_value)}",
            f"Won (PO/PR): {qr.won_count} ({format_inr(qr.won_value)})",
            f"Win / Conversion Rate: {qr.conversion_rate_pct:.1f}%",
            f"Pending Follow-ups Due: {qr.pending_followups_count}",
            "",
            "Status Breakdown:",
        ]
        for st, info in qr.status_breakdown.items():
            if info["count"] > 0:
                lines.append(f"  - {st}: {info['count']} ({format_inr(info['value'])})")
        self.q_preview.setPlainText("\n".join(lines))

    def _export_ca(self, fmt: str) -> None:
        if not self._ca_report:
            self.generate_reports()
        assert self._ca_report is not None
        default_name = f"CA_Financial_Report_{self._ca_report.start_date}_{self._ca_report.end_date}.{fmt}"
        path, _ = QFileDialog.getSaveFileName(self, "Save CA Financial Report", str(Path.home() / "Documents" / default_name))
        if not path:
            return
        if fmt == "xlsx":
            export_ca_report_xlsx(self._ca_report, path)
        elif fmt == "html":
            export_ca_report_html(self._ca_report, path)
        else:
            export_ca_report_pdf(self._ca_report, path)
        QMessageBox.information(self, "Exported", f"Saved CA Financial Report to:\n{path}")

    def _export_qtn(self, fmt: str) -> None:
        if not self._qtn_report:
            self.generate_reports()
        assert self._qtn_report is not None
        default_name = f"Quotation_Pipeline_{self._qtn_report.start_date}_{self._qtn_report.end_date}.{fmt}"
        path, _ = QFileDialog.getSaveFileName(self, "Save Quotation Report", str(Path.home() / "Documents" / default_name))
        if not path:
            return
        if fmt == "xlsx":
            export_quotation_report_xlsx(self._qtn_report, path)
        elif fmt == "html":
            export_quotation_report_html(self._qtn_report, path)
        else:
            export_quotation_report_pdf(self._qtn_report, path)
        QMessageBox.information(self, "Exported", f"Saved Quotation Pipeline Report to:\n{path}")
