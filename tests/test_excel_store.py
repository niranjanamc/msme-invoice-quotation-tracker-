"""Unit tests for ExcelStore: 6-sheet creation, formula preservation, sanitization, and lock handling."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest

from app.excel_store import (
    CUSTOMER_HEADERS,
    EXPENSE_HEADERS,
    INVOICE_HEADERS,
    QUOTATION_HEADERS,
    SHEET_CUSTOMERS,
    SHEET_EXPENSES,
    SHEET_INVOICES,
    SHEET_LOG,
    SHEET_QUOTATIONS,
    SHEET_SUMMARY,
    ExcelStore,
    SchemaValidationError,
    WorkbookLockedError,
    sanitize_text,
    validate_gstin,
)


def test_workbook_creation_and_schema(tmp_path: Path) -> None:
    wb_path = tmp_path / "test_master.xlsx"
    store = ExcelStore(wb_path)
    store.ensure_workbook()
    assert wb_path.exists()

    wb = openpyxl.load_workbook(wb_path)
    assert wb.sheetnames == [
        SHEET_INVOICES,
        SHEET_QUOTATIONS,
        SHEET_EXPENSES,
        SHEET_CUSTOMERS,
        SHEET_SUMMARY,
        SHEET_LOG,
    ]
    store.validate_schema(wb)


def test_formula_preservation_and_sanitization(tmp_path: Path) -> None:
    wb_path = tmp_path / "test_master.xlsx"
    store = ExcelStore(wb_path)

    cust_id = store.add_customer(
        {
            "Customer Name": "Acme Tech Pvt Ltd",
            "Contact Person": "=CMD|'/C calc'!A0",
            "Phone / WhatsApp": "9876543210",
            "Email": "billing@acmetech.in",
            "GSTIN": "29ABCDE1234F1Z5",
            "Default Invoice Reminder (Days)": 10,
            "Default Quote Cadence (Days)": 3,
        }
    )
    assert cust_id == "CUST-001"

    inv_no = store.add_invoice(
        {
            "Invoice Generated Date": dt.date(2026, 11, 1),
            "Customer Name": "Acme Tech Pvt Ltd",
            "Base Amount (INR)": 100000.0,
            "GST %": 0.18,
            "Reminder Period (Days)": 10,
            "Due Date": dt.date(2026, 12, 1),
        }
    )
    assert inv_no == "INV-2026-001"

    # Verify Excel formulas are intact in the saved .xlsx
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    ws_inv = wb[SHEET_INVOICES]
    assert ws_inv["F2"].value == "=D2*E2"
    assert ws_inv["G2"].value == "=D2+F2"
    assert ws_inv["J2"].value == "=G2-H2-I2"
    assert ws_inv["N2"].value == "=M2+L2"
    assert 'IF(AND(J2>0, TODAY()>=N2), "REMINDER DUE", "OK")' in str(ws_inv["P2"].value)

    ws_cust = wb[SHEET_CUSTOMERS]
    assert str(ws_cust["C2"].value).startswith("'=")
    assert ws_cust["J2"].value == "=SUMIF(Invoices!$C:$C, B2, Invoices!$G:$G)"

    # Verify read_all computes derived values properly
    data = store.read_all()
    assert len(data["invoices"]) == 1
    inv = data["invoices"][0]
    assert inv["GST Amount (INR)"] == 18000.0
    assert inv["Invoice Total Value"] == 118000.0
    assert inv["Payment Balance"] == 118000.0
    assert inv["Next Reminder Date"] == dt.date(2026, 11, 11)
    assert data["customers"][0]["Contact Person"] == "=CMD|'/C calc'!A0"


def test_lock_retry_and_shadow_read(tmp_path: Path) -> None:
    wb_path = tmp_path / "locked.xlsx"
    store = ExcelStore(wb_path)
    store.ensure_workbook()

    # Shadow read works cleanly
    data = store.read_all()
    assert data["invoices"] == []

    # Simulate persistent PermissionError during write
    with patch.object(openpyxl.Workbook, "save", side_effect=PermissionError("locked")), patch(
        "app.excel_store.time.sleep"
    ):
        with pytest.raises(WorkbookLockedError) as exc_info:
            store.add_customer({"Customer Name": "Locked Corp"})
        assert "Please close locked.xlsx in Excel" in str(exc_info.value)


def test_gstin_and_schema_validation(tmp_path: Path) -> None:
    assert validate_gstin("") is True
    assert validate_gstin("29ABCDE1234F1Z5") is True
    assert validate_gstin("INVALID") is False
    assert sanitize_text("+SUM(1,2)") == "'+SUM(1,2)"

    wb_path = tmp_path / "bad_schema.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "WrongSheet"
    wb.save(wb_path)

    store = ExcelStore(wb_path)
    with pytest.raises(SchemaValidationError):
        store.read_all()


def test_manual_edit_integrity_checks(tmp_path: Path) -> None:
    wb_path = tmp_path / "manual_edits.xlsx"
    store = ExcelStore(wb_path)
    store.add_invoice({
        "Invoice Generated Date": dt.date(2026, 11, 1),
        "Customer Name": "Manual Client",
        "Base Amount (INR)": 10000.0,
        "GST %": 0.18,
    })
    assert store.validate_workbook_integrity() == []

    # Simulate user breaking a date and overwriting a formula in Excel
    wb = openpyxl.load_workbook(wb_path)
    ws = wb[SHEET_INVOICES]
    ws["K2"].value = "31-02-2026"  # invalid Due Date
    ws["J2"].value = 9999          # overwritten Payment Balance formula
    wb.save(wb_path)

    issues = store.validate_workbook_integrity()
    assert any("Invalid date" in i for i in issues)
    assert any("Formula overwritten" in i for i in issues)


def test_one_year_fixture_workbook_integrity_and_links() -> None:
    from collections import Counter

    fixture = Path(__file__).resolve().parent / "fixtures" / "MSME_Test_Master_1Year.xlsx"
    assert fixture.exists()
    store = ExcelStore(fixture)
    assert store.validate_workbook_integrity() == []

    data = store.read_all()
    assert len(data["customers"]) == 8

    inv_months = Counter(i["Invoice Generated Date"].strftime("%Y-%m") for i in data["invoices"])
    qtn_months = Counter(q["Quotation Date"].strftime("%Y-%m") for q in data["quotations"])
    exp_months = Counter(e["Expense Date"].strftime("%Y-%m") for e in data["expenses"])

    expected_months = [
        "2025-12", "2026-01", "2026-02", "2026-03", "2026-04", "2026-05",
        "2026-06", "2026-07", "2026-08", "2026-09", "2026-10", "2026-11",
    ]
    for ym in expected_months:
        assert 4 <= inv_months[ym] <= 10, f"Invoices in {ym}: {inv_months[ym]}"
        assert 4 <= qtn_months[ym] <= 10, f"Quotations in {ym}: {qtn_months[ym]}"
        assert 4 <= exp_months[ym] <= 10, f"Expenses in {ym}: {exp_months[ym]}"

    inv_by_no = {i["Invoice No."]: i for i in data["invoices"]}
    for q in data["quotations"]:
        if q["Converted Invoice No."]:
            linked = inv_by_no[q["Converted Invoice No."]]
            assert linked["Linked Quotation No."] == q["Quotation No."]
            assert linked["Customer Name"] == q["Customer Name"]
            assert linked["Invoice Generated Date"] >= q["Quotation Date"]
