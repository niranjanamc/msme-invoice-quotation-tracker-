"""Unit tests for dual report generator: CA Income Tax/GST math, FY quarters, custom dates, exports."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl

from app.excel_store import ExcelStore
from app.report_generator import (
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


def _seed_sample_store(tmp_path: Path) -> ExcelStore:
    store = ExcelStore(tmp_path / "reports_master.xlsx")
    store.add_customer({"Customer Name": "Alpha Ltd", "GSTIN": "29ABCDE1234F1Z5"})

    # Q2 FY 2026-27 (Jul-Sep 2026)
    store.add_invoice(
        {
            "Invoice Generated Date": dt.date(2026, 8, 10),
            "Customer Name": "Alpha Ltd",
            "Base Amount (INR)": 100000.0,
            "GST %": 0.18,
            "TDS Deducted (INR)": 2000.0,
            "Payment Received": 116000.0,
            "Payment Status": "Paid",
        }
    )
    # Q3 FY 2026-27 (Oct-Dec 2026)
    store.add_invoice(
        {
            "Invoice Generated Date": dt.date(2026, 11, 5),
            "Customer Name": "Alpha Ltd",
            "Base Amount (INR)": 50000.0,
            "GST %": 0.18,
            "Payment Received": 20000.0,
            "Payment Status": "Partial",
        }
    )

    # Expenses: one claimable, one non-claimable
    store.add_expense(
        {
            "Expense Date": dt.date(2026, 11, 12),
            "Vendor Name": "CloudHost India",
            "Vendor GSTIN": "27AABCU9603R1ZM",
            "Expense Category": "Software & Subscriptions",
            "Description": "Server hosting",
            "Bill / Invoice Ref No.": "CH-991",
            "Base Amount (INR)": 10000.0,
            "Input GST (INR)": 1800.0,
            "Claimable for Tax": "Yes",
        }
    )
    store.add_expense(
        {
            "Expense Date": dt.date(2026, 11, 15),
            "Vendor Name": "Personal Lunch",
            "Expense Category": "Other",
            "Base Amount (INR)": 2000.0,
            "Input GST (INR)": 100.0,
            "Claimable for Tax": "No",
        }
    )

    # Quotations
    store.add_quotation(
        {
            "Quotation Date": dt.date(2026, 11, 2),
            "Customer Name": "Alpha Ltd",
            "Project / Scope Summary": "Phase 2",
            "Quotation Value (INR)": 80000.0,
            "Current Status": "Won (PO/PR)",
        }
    )
    store.add_quotation(
        {
            "Quotation Date": dt.date(2026, 11, 20),
            "Customer Name": "Alpha Ltd",
            "Project / Scope Summary": "AMC",
            "Quotation Value (INR)": 40000.0,
            "Reminder Period (Days)": 3,
            "Current Status": "Sent",
        }
    )
    return store


def test_fy_quarter_and_month_ranges() -> None:
    assert month_range(2026, 11) == (dt.date(2026, 11, 1), dt.date(2026, 11, 30))
    assert fy_quarter_range(2026, 1) == (dt.date(2026, 4, 1), dt.date(2026, 6, 30))
    assert fy_quarter_range(2026, 4) == (dt.date(2027, 1, 1), dt.date(2027, 3, 31))


def test_ca_financial_report_and_exports(tmp_path: Path) -> None:
    store = _seed_sample_store(tmp_path)
    start, end = fy_quarter_range(2026, 3)  # Oct-Dec 2026
    ca_rep = generate_ca_financial_report(store, start, end, "Shilax", "29AAAAA0000A1Z5")

    assert len(ca_rep.sales_invoices) == 1
    assert len(ca_rep.claimable_expenses) == 1
    assert ca_rep.total_invoiced_base == 50000.0
    assert ca_rep.output_gst == 9000.0
    assert ca_rep.total_claimable_expenses_base == 10000.0
    assert ca_rep.input_gst_paid == 1800.0
    assert ca_rep.net_profit_surplus == 40000.0
    assert ca_rep.estimated_net_gst == 7200.0

    xlsx_out = export_ca_report_xlsx(ca_rep, tmp_path / "ca.xlsx")
    html_out = export_ca_report_html(ca_rep, tmp_path / "ca.html")
    pdf_out = export_ca_report_pdf(ca_rep, tmp_path / "ca.pdf")
    assert xlsx_out.exists() and html_out.exists() and pdf_out.exists()
    wb = openpyxl.load_workbook(xlsx_out)
    assert wb.sheetnames == ["Tax_Summary", "Sales_Invoices", "Claimable_Expenses"]


def test_quotation_pipeline_report_and_exports(tmp_path: Path) -> None:
    store = _seed_sample_store(tmp_path)
    start, end = month_range(2026, 11)
    q_rep = generate_quotation_pipeline_report(
        store, start, end, "Shilax", as_of=dt.date(2026, 11, 25)
    )
    assert q_rep.total_quotations == 2
    assert q_rep.total_quoted_value == 120000.0
    assert q_rep.won_count == 1
    assert q_rep.conversion_rate_pct == 50.0
    assert q_rep.pending_followups_count == 1

    xlsx_out = export_quotation_report_xlsx(q_rep, tmp_path / "qtn.xlsx")
    html_out = export_quotation_report_html(q_rep, tmp_path / "qtn.html")
    pdf_out = export_quotation_report_pdf(q_rep, tmp_path / "qtn.pdf")
    assert xlsx_out.exists() and html_out.exists() and pdf_out.exists()
