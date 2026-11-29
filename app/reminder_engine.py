"""Deterministic reminder evaluation, payment recording, follow-up snooze, and quote-to-invoice conversion."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional

from app.excel_store import ExcelStore, to_float, to_int


@dataclass
class ActionItem:
    record_type: str  # "Invoice" or "Quotation"
    record_no: str
    customer_name: str
    amount: float
    reason: str
    due_or_next_date: Optional[dt.date]
    reminder_days: int
    status: str
    priority: int = 1  # 1 = highest (overdue / expiring), 2 = reminder due


@dataclass
class MorningCheckResult:
    run_date: dt.date
    invoice_alerts: List[ActionItem] = field(default_factory=list)
    quotation_alerts: List[ActionItem] = field(default_factory=list)
    status_updates_applied: int = 0

    @property
    def total_invoice_balance(self) -> float:
        return round(sum(item.amount for item in self.invoice_alerts), 2)

    @property
    def total_quotation_value(self) -> float:
        return round(sum(item.amount for item in self.quotation_alerts), 2)

    @property
    def has_alerts(self) -> bool:
        return bool(self.invoice_alerts or self.quotation_alerts)


def evaluate_reminders(
    store: ExcelStore,
    as_of: Optional[dt.date] = None,
    apply_status_updates: bool = True,
    log_alerts: bool = False,
) -> MorningCheckResult:
    """Evaluate all open invoices and active quotations against their per-record reminder periods."""
    today = as_of or dt.date.today()
    data = store.read_all()
    result = MorningCheckResult(run_date=today)
    log_entries: List[Dict[str, str]] = []

    for inv in data["invoices"]:
        balance = inv["Payment Balance"]
        status = inv["Payment Status"]
        if balance <= 0 or status == "Paid":
            continue

        due_date = inv["Due Date"]
        next_rem = inv["Next Reminder Date"]
        rem_days = inv["Reminder Period (Days)"]
        reasons: List[str] = []
        priority = 2

        if due_date and today > due_date:
            reasons.append(f"Overdue (Due {due_date.isoformat()})")
            priority = 1
            if apply_status_updates and status != "Overdue":
                store.update_invoice(inv["Invoice No."], {"Payment Status": "Overdue"})
                status = "Overdue"
                result.status_updates_applied += 1
        elif due_date and today == due_date:
            reasons.append(f"Due Today ({due_date.isoformat()})")
            priority = 1

        if next_rem and today >= next_rem:
            reasons.append(f"Reminder Due (every {rem_days}d)")

        if reasons:
            reason_str = " | ".join(reasons)
            result.invoice_alerts.append(
                ActionItem(
                    record_type="Invoice",
                    record_no=inv["Invoice No."],
                    customer_name=inv["Customer Name"],
                    amount=balance,
                    reason=reason_str,
                    due_or_next_date=next_rem or due_date,
                    reminder_days=rem_days,
                    status=status,
                    priority=priority,
                )
            )
            if log_alerts:
                log_entries.append(
                    {
                        "Record Type": "Invoice",
                        "Record No.": inv["Invoice No."],
                        "Customer Name": inv["Customer Name"],
                        "Action Taken": "Morning Alert",
                        "Notes": reason_str,
                    }
                )

    active_q_statuses = {"Sent", "Follow-up Due", "Negotiation"}
    for qtn in data["quotations"]:
        status = qtn["Current Status"]
        if status not in active_q_statuses:
            continue

        valid_until = qtn["Valid Until Date"]
        next_fu = qtn["Next Follow-up Date"]
        rem_days = qtn["Reminder Period (Days)"]
        reasons = []
        priority = 2

        if valid_until:
            days_to_expiry = (valid_until - today).days
            if 0 <= days_to_expiry <= 3:
                reasons.append(
                    f"Expiring in {days_to_expiry}d ({valid_until.isoformat()})"
                )
                priority = 1

        if next_fu and today >= next_fu:
            reasons.append(f"Follow-up Due (every {rem_days}d)")
            if apply_status_updates and status == "Sent":
                store.update_quotation(
                    qtn["Quotation No."], {"Current Status": "Follow-up Due"}
                )
                status = "Follow-up Due"
                result.status_updates_applied += 1

        if reasons:
            reason_str = " | ".join(reasons)
            result.quotation_alerts.append(
                ActionItem(
                    record_type="Quotation",
                    record_no=qtn["Quotation No."],
                    customer_name=qtn["Customer Name"],
                    amount=qtn["Quotation Value (INR)"],
                    reason=reason_str,
                    due_or_next_date=next_fu or valid_until,
                    reminder_days=rem_days,
                    status=status,
                    priority=priority,
                )
            )
            if log_alerts:
                log_entries.append(
                    {
                        "Record Type": "Quotation",
                        "Record No.": qtn["Quotation No."],
                        "Customer Name": qtn["Customer Name"],
                        "Action Taken": "Morning Alert",
                        "Notes": reason_str,
                    }
                )

    result.invoice_alerts.sort(key=lambda x: (x.priority, x.due_or_next_date or today))
    result.quotation_alerts.sort(key=lambda x: (x.priority, x.due_or_next_date or today))

    if log_alerts and log_entries:
        store.append_logs(log_entries)

    return result


def record_invoice_payment(
    store: ExcelStore,
    invoice_no: str,
    amount_received: float,
    tds_deducted: float = 0.0,
    payment_date: Optional[dt.date] = None,
    payment_mode: str = "NEFT/RTGS",
    notes: str = "",
) -> str:
    """Record a full or partial payment on an invoice, update status, and log to Followup_Log."""
    data = store.read_all()
    inv = next((i for i in data["invoices"] if i["Invoice No."] == invoice_no), None)
    if inv is None:
        raise ValueError(f"Invoice '{invoice_no}' not found.")

    pay_date = payment_date or dt.date.today()
    new_received = round(inv["Payment Received"] + to_float(amount_received), 2)
    new_tds = round(inv["TDS Deducted (INR)"] + to_float(tds_deducted), 2)
    new_balance = round(inv["Invoice Total Value"] - new_tds - new_received, 2)
    new_status = "Paid" if new_balance <= 0.01 else "Partial"

    store.update_invoice(
        invoice_no,
        {
            "Payment Received": new_received,
            "TDS Deducted (INR)": new_tds,
            "Payment Status": new_status,
            "Last Payment Date": pay_date,
            "Payment Mode": payment_mode,
            "Last Follow-up Notes": notes or f"Payment of ₹{amount_received:,.2f} recorded",
        },
    )
    store.append_logs(
        [
            {
                "Record Type": "Invoice",
                "Record No.": invoice_no,
                "Customer Name": inv["Customer Name"],
                "Action Taken": "Payment",
                "Notes": f"Received {amount_received:.2f}, TDS {tds_deducted:.2f} via {payment_mode}. {notes}".strip(),
            }
        ]
    )
    return new_status


def log_invoice_followup(
    store: ExcelStore,
    invoice_no: str,
    followup_date: Optional[dt.date] = None,
    new_reminder_days: Optional[int] = None,
    action_taken: str = "Call",
    notes: str = "",
) -> None:
    """Reset invoice reminder timer and optionally adjust its per-invoice Reminder Period (Days)."""
    data = store.read_all()
    inv = next((i for i in data["invoices"] if i["Invoice No."] == invoice_no), None)
    if inv is None:
        raise ValueError(f"Invoice '{invoice_no}' not found.")

    fu_date = followup_date or dt.date.today()
    updates: Dict[str, Any] = {
        "Last Reminder / Follow-up Date": fu_date,
        "Last Follow-up Notes": notes or f"{action_taken} logged on {fu_date.isoformat()}",
    }
    if new_reminder_days is not None:
        updates["Reminder Period (Days)"] = max(1, to_int(new_reminder_days, 15))

    store.update_invoice(invoice_no, updates)
    store.append_logs(
        [
            {
                "Record Type": "Invoice",
                "Record No.": invoice_no,
                "Customer Name": inv["Customer Name"],
                "Action Taken": action_taken,
                "Notes": notes,
            }
        ]
    )


def log_quotation_followup(
    store: ExcelStore,
    quotation_no: str,
    followup_date: Optional[dt.date] = None,
    new_reminder_days: Optional[int] = None,
    new_status: Optional[str] = None,
    action_taken: str = "Call",
    notes: str = "",
) -> None:
    """Log a quotation follow-up, increment count, and reset Next Follow-up Date."""
    data = store.read_all()
    qtn = next((q for q in data["quotations"] if q["Quotation No."] == quotation_no), None)
    if qtn is None:
        raise ValueError(f"Quotation '{quotation_no}' not found.")

    fu_date = followup_date or dt.date.today()
    updates: Dict[str, Any] = {
        "Last Follow-up Date": fu_date,
        "Follow-up Count": qtn["Follow-up Count"] + 1,
        "Notes": notes or qtn["Notes"],
    }
    if new_reminder_days is not None:
        updates["Reminder Period (Days)"] = max(1, to_int(new_reminder_days, 5))
    if new_status:
        updates["Current Status"] = new_status

    store.update_quotation(quotation_no, updates)
    store.append_logs(
        [
            {
                "Record Type": "Quotation",
                "Record No.": quotation_no,
                "Customer Name": qtn["Customer Name"],
                "Action Taken": action_taken,
                "Notes": notes,
            }
        ]
    )


def convert_quotation_to_invoice(
    store: ExcelStore,
    quotation_no: str,
    gst_pct: float = 0.18,
    reminder_days: Optional[int] = None,
    due_days: int = 30,
    base_amount: Optional[float] = None,
    invoice_date: Optional[dt.date] = None,
) -> str:
    """Convert a quotation to a new invoice, mark quotation Won (PO/PR), and link IDs."""
    data = store.read_all()
    qtn = next((q for q in data["quotations"] if q["Quotation No."] == quotation_no), None)
    if qtn is None:
        raise ValueError(f"Quotation '{quotation_no}' not found.")

    cust = next(
        (c for c in data["customers"] if c["Customer Name"].lower() == qtn["Customer Name"].lower()),
        None,
    )
    default_rem = cust["Default Invoice Reminder (Days)"] if cust else 15
    inv_rem = reminder_days if reminder_days is not None else default_rem
    inv_date = invoice_date or dt.date.today()
    amount = base_amount if base_amount is not None else qtn["Quotation Value (INR)"]

    inv_no = store.add_invoice(
        {
            "Invoice Generated Date": inv_date,
            "Customer Name": qtn["Customer Name"],
            "Base Amount (INR)": amount,
            "GST %": gst_pct,
            "Due Date": inv_date + dt.timedelta(days=due_days),
            "Reminder Period (Days)": inv_rem,
            "Last Reminder / Follow-up Date": inv_date,
            "Payment Status": "Unpaid",
            "Linked Quotation No.": quotation_no,
            "Last Follow-up Notes": f"Converted from {quotation_no}",
        }
    )

    store.update_quotation(
        quotation_no,
        {
            "Current Status": "Won (PO/PR)",
            "Converted Invoice No.": inv_no,
        },
    )
    store.append_logs(
        [
            {
                "Record Type": "Quotation",
                "Record No.": quotation_no,
                "Customer Name": qtn["Customer Name"],
                "Action Taken": "Converted",
                "Notes": f"Converted to {inv_no}",
            }
        ]
    )
    return inv_no
