"""Unit tests for reminder_engine: per-record reminder periods, snooze, payment, and quote conversion."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from app.excel_store import ExcelStore
from app.reminder_engine import (
    convert_quotation_to_invoice,
    evaluate_reminders,
    log_invoice_followup,
    log_quotation_followup,
    record_invoice_payment,
)


def test_per_invoice_reminder_and_snooze(tmp_path: Path) -> None:
    store = ExcelStore(tmp_path / "reminders.xlsx")
    store.add_customer(
        {
            "Customer Name": "Beta Industries",
            "Default Invoice Reminder (Days)": 15,
            "Default Quote Cadence (Days)": 5,
        }
    )
    inv_no = store.add_invoice(
        {
            "Invoice Generated Date": dt.date(2026, 11, 1),
            "Customer Name": "Beta Industries",
            "Base Amount (INR)": 50000.0,
            "GST %": 0.18,
            "Reminder Period (Days)": 7,  # Custom per-invoice override
            "Due Date": dt.date(2026, 12, 1),
        }
    )

    # Day 6: not due yet
    res_day6 = evaluate_reminders(store, as_of=dt.date(2026, 11, 7), apply_status_updates=False)
    assert len(res_day6.invoice_alerts) == 0

    # Day 7: reminder due
    res_day7 = evaluate_reminders(store, as_of=dt.date(2026, 11, 8), apply_status_updates=False)
    assert len(res_day7.invoice_alerts) == 1
    assert res_day7.invoice_alerts[0].record_no == inv_no
    assert res_day7.invoice_alerts[0].reminder_days == 7

    # Log follow-up and change reminder period to 10 days
    log_invoice_followup(
        store,
        inv_no,
        followup_date=dt.date(2026, 11, 8),
        new_reminder_days=10,
        notes="Spoke with accounts team",
    )

    # On Nov 15 (7 days later), should NOT trigger because cadence is now 10 days
    res_nov15 = evaluate_reminders(store, as_of=dt.date(2026, 11, 15), apply_status_updates=False)
    assert len(res_nov15.invoice_alerts) == 0

    # On Nov 18 (10 days later), SHOULD trigger
    res_nov18 = evaluate_reminders(store, as_of=dt.date(2026, 11, 18), apply_status_updates=False)
    assert len(res_nov18.invoice_alerts) == 1


def test_partial_and_full_payment_stops_alerts(tmp_path: Path) -> None:
    store = ExcelStore(tmp_path / "payments.xlsx")
    inv_no = store.add_invoice(
        {
            "Invoice Generated Date": dt.date(2026, 10, 1),
            "Customer Name": "Gamma Corp",
            "Base Amount (INR)": 10000.0,
            "GST %": 0.18,
            "Reminder Period (Days)": 5,
            "Due Date": dt.date(2026, 10, 15),
        }
    )

    status1 = record_invoice_payment(
        store, inv_no, amount_received=5000.0, tds_deducted=1000.0, payment_date=dt.date(2026, 10, 20)
    )
    assert status1 == "Partial"

    # Still has balance 5800 -> alert triggers
    res = evaluate_reminders(store, as_of=dt.date(2026, 10, 25), apply_status_updates=True)
    assert len(res.invoice_alerts) == 1

    # Pay remaining 5800 -> Paid -> no more alerts
    status2 = record_invoice_payment(
        store, inv_no, amount_received=5800.0, payment_date=dt.date(2026, 10, 26)
    )
    assert status2 == "Paid"
    res2 = evaluate_reminders(store, as_of=dt.date(2026, 11, 1), apply_status_updates=False)
    assert len(res2.invoice_alerts) == 0


def test_quotation_followup_and_convert_to_invoice(tmp_path: Path) -> None:
    store = ExcelStore(tmp_path / "quotes.xlsx")
    store.add_customer(
        {
            "Customer Name": "Delta Solutions",
            "Default Invoice Reminder (Days)": 12,
            "Default Quote Cadence (Days)": 4,
        }
    )
    qtn_no = store.add_quotation(
        {
            "Quotation Date": dt.date(2026, 11, 1),
            "Customer Name": "Delta Solutions",
            "Project / Scope Summary": "ERP Implementation",
            "Quotation Value (INR)": 250000.0,
            "Valid Until Date": dt.date(2026, 11, 20),
            "Reminder Period (Days)": 4,
            "Current Status": "Sent",
        }
    )

    res = evaluate_reminders(store, as_of=dt.date(2026, 11, 5), apply_status_updates=True, log_alerts=True)
    assert len(res.quotation_alerts) == 1
    assert res.quotation_alerts[0].status == "Follow-up Due"

    log_quotation_followup(store, qtn_no, followup_date=dt.date(2026, 11, 5), new_status="Negotiation")
    inv_no = convert_quotation_to_invoice(store, qtn_no, gst_pct=0.18, invoice_date=dt.date(2026, 11, 6))

    data = store.read_all()
    qtn = data["quotations"][0]
    inv = data["invoices"][0]
    assert qtn["Current Status"] == "Won (PO/PR)"
    assert qtn["Converted Invoice No."] == inv_no
    assert inv["Linked Quotation No."] == qtn_no
    assert inv["Reminder Period (Days)"] == 12
    assert inv["Base Amount (INR)"] == 250000.0
