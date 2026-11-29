"""Generate a realistic 1-year (Dec 2025 - Nov 2026) master Excel test workbook."""

from __future__ import annotations

import datetime as dt
import random
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app.excel_store import ExcelStore

CUSTOMERS = [
    {
        "Customer Name": "Kaveri Precision Engineering Pvt Ltd",
        "Contact Person": "Ramesh Kulkarni",
        "Phone / WhatsApp": "+91 98450 11223",
        "Email": "accounts@kaveriprecision.in",
        "GSTIN": "29AAACK1234F1Z5",
        "Billing Address": "Peenya Industrial Area, Bengaluru, KA 560058",
        "Default Invoice Reminder (Days)": 15,
        "Default Quote Cadence (Days)": 5,
    },
    {
        "Customer Name": "Nandi Agro Tech Solutions LLP",
        "Contact Person": "Deepa Deshmukh",
        "Phone / WhatsApp": "+91 98801 44556",
        "Email": "finance@nandiagrotech.in",
        "GSTIN": "29AABFN5678G1Z2",
        "Billing Address": "Whitefield Main Rd, Bengaluru, KA 560066",
        "Default Invoice Reminder (Days)": 10,
        "Default Quote Cadence (Days)": 4,
    },
    {
        "Customer Name": "Sahyadri Logistics & Warehousing",
        "Contact Person": "Vikram Joshi",
        "Phone / WhatsApp": "+91 98200 77889",
        "Email": "ap@sahyadrilogistics.co.in",
        "GSTIN": "27AAACS9012H1Z8",
        "Billing Address": "Chakan MIDC Phase II, Pune, MH 410501",
        "Default Invoice Reminder (Days)": 15,
        "Default Quote Cadence (Days)": 5,
    },
    {
        "Customer Name": "Deccan MedTech Diagnostics",
        "Contact Person": "Dr. Ananya Rao",
        "Phone / WhatsApp": "+91 98490 33445",
        "Email": "procurement@deccanmedtech.in",
        "GSTIN": "36AAACD3456J1Z1",
        "Billing Address": "HITEC City, Hyderabad, TS 500081",
        "Default Invoice Reminder (Days)": 12,
        "Default Quote Cadence (Days)": 4,
    },
    {
        "Customer Name": "Coromandel Marine Systems",
        "Contact Person": "Senthil Nathan",
        "Phone / WhatsApp": "+91 98400 66778",
        "Email": "billing@coromandelmarine.in",
        "GSTIN": "33AAACC7890K1Z4",
        "Billing Address": "Guindy Industrial Estate, Chennai, TN 600032",
        "Default Invoice Reminder (Days)": 15,
        "Default Quote Cadence (Days)": 6,
    },
    {
        "Customer Name": "Malnad Coffee Roasters Pvt Ltd",
        "Contact Person": "Prashanth Gowda",
        "Phone / WhatsApp": "+91 94480 22334",
        "Email": "accounts@malnadroasters.in",
        "GSTIN": "29AAACM2345L1Z9",
        "Billing Address": "MG Road, Chikmagalur, KA 577101",
        "Default Invoice Reminder (Days)": 7,
        "Default Quote Cadence (Days)": 3,
    },
    {
        "Customer Name": "Vindhya Solar Infra Pvt Ltd",
        "Contact Person": "Meera Sharma",
        "Phone / WhatsApp": "+91 98111 55667",
        "Email": "payables@vindhyasolar.in",
        "GSTIN": "27AAACV6789M1Z3",
        "Billing Address": "Andheri East, Mumbai, MH 400069",
        "Default Invoice Reminder (Days)": 15,
        "Default Quote Cadence (Days)": 5,
    },
    {
        "Customer Name": "Cauvery Textiles & Exports",
        "Contact Person": "Karthik Subramanian",
        "Phone / WhatsApp": "+91 98422 88990",
        "Email": "finance@cauveryexports.in",
        "GSTIN": "33AAACC4321N1Z7",
        "Billing Address": "Avinashi Road, Coimbatore, TN 641014",
        "Default Invoice Reminder (Days)": 14,
        "Default Quote Cadence (Days)": 5,
    },
]

PROJECT_SCOPES = [
    ("ERP Billing & Inventory Module", 85000.0, 0.18),
    ("IoT Sensor Gateway & Telemetry Setup", 62000.0, 0.18),
    ("Annual Maintenance Contract (AMC)", 45000.0, 0.18),
    ("Industrial Controller Firmware Upgrade", 54000.0, 0.18),
    ("GST & Compliance Automation Integration", 38000.0, 0.18),
    ("Cloud Server Migration & Hardening", 72000.0, 0.18),
    ("Barcode & Dispatch Hardware Supply", 48000.0, 0.12),
    ("Custom Dashboard & Reporting Portal", 95000.0, 0.18),
    ("Preventive Calibration & Field Audit", 28000.0, 0.18),
    ("Solar Inverter Monitoring Kit", 66000.0, 0.12),
]

MONTHLY_FIXED_EXPENSES = [
    ("Bengaluru Tech Park Co-working", "29AAACB1111A1Z5", "Rent & Utilities", "Monthly office rent & power", 28000.0, 5040.0, "NEFT/RTGS", "Yes"),
    ("Payroll & Operations Staff", "", "Salaries & Wages", "Monthly engineering & ops payroll", 115000.0, 0.0, "NEFT/RTGS", "Yes"),
    ("CloudHost India Pvt Ltd", "27AABCU9603R1ZM", "Software & Subscriptions", "Cloud VMs & database hosting", 8500.0, 1530.0, "Card", "Yes"),
    ("Airtel Business Fiber", "29AAACA2222B1Z1", "Rent & Utilities", "Dedicated leased line internet", 3200.0, 576.0, "UPI", "Yes"),
]

VARIABLE_EXPENSES = [
    ("ElectroComp Distributors", "29AAACE3333C1Z2", "Raw Materials / Inventory", "Gateway boards & enclosures for client projects", 18500.0, 3330.0, "NEFT/RTGS", "Yes"),
    ("Rao & Associates CA Firm", "29AAACR4444D1Z3", "Professional & Legal Fees", "Monthly GST return & TDS filing", 7500.0, 1350.0, "NEFT/RTGS", "Yes"),
    ("IndiGo / KSRTC Business Travel", "29AAACI5555E1Z4", "Travel & Conveyance", "Client site visit & commissioning travel", 6400.0, 320.0, "Card", "Yes"),
    ("DigitalReach Ads Agency", "27AAACD6666F1Z5", "Marketing & Ads", "B2B lead generation campaign", 9000.0, 1620.0, "UPI", "Yes"),
    ("Metro Stationers & Print", "29AAACM7777G1Z6", "Office Supplies", "Printer cartridges, paper & courier", 2400.0, 432.0, "UPI", "Yes"),
    ("Team Refreshments (Non-ITC)", "", "Other", "Informal team snacks", 1800.0, 0.0, "UPI", "No"),
]


def build_one_year_test_workbook(output_path: Path) -> Path:
    rng = random.Random(20261129)
    if output_path.exists():
        output_path.unlink()

    store = ExcelStore(output_path)
    store.ensure_workbook()

    for cust in CUSTOMERS:
        store.add_customer(cust)

    months = [
        (2025, 12),
        (2026, 1), (2026, 2), (2026, 3), (2026, 4), (2026, 5), (2026, 6),
        (2026, 7), (2026, 8), (2026, 9), (2026, 10), (2026, 11),
    ]
    ref_today = dt.date(2026, 11, 29)
    log_entries = []

    for m_idx, (yr, mo) in enumerate(months):
        # 5 to 8 quotations per month
        n_quotes = 6 if m_idx % 2 == 0 else 7
        for q_i in range(n_quotes):
            cust = CUSTOMERS[(m_idx + q_i) % len(CUSTOMERS)]
            scope, base_val, gst_pct = PROJECT_SCOPES[(m_idx * 3 + q_i) % len(PROJECT_SCOPES)]
            q_day = min(24, 2 + q_i * 3)
            q_date = dt.date(yr, mo, q_day)
            valid_until = q_date + dt.timedelta(days=30)
            rem_days = cust["Default Quote Cadence (Days)"]
            val = round(base_val * rng.choice([0.9, 1.0, 1.15, 1.25]), -2)

            # Decide outcome chronologically
            if m_idx < 10:  # Dec 2025 - Sep 2026: mostly Won or Lost/Expired
                is_won = (q_i % 3 != 2)  # ~66% win rate
                status = "Won (PO/PR)" if is_won else ("Lost" if q_i % 2 == 0 else "Expired")
                fu_count = rng.randint(1, 3)
                last_fu = q_date + dt.timedelta(days=rem_days * fu_count)
            elif m_idx == 10:  # Oct 2026
                if q_i < 4:
                    is_won = True
                    status = "Won (PO/PR)"
                elif q_i == 4:
                    is_won = False
                    status = "Negotiation"
                else:
                    is_won = False
                    status = "Lost"
                fu_count = 2
                last_fu = q_date + dt.timedelta(days=rem_days)
            else:  # Nov 2026 (current month)
                if q_i < 4:
                    is_won = True
                    status = "Won (PO/PR)"
                elif q_i == 4:
                    is_won = False
                    status = "Follow-up Due"
                elif q_i == 5:
                    is_won = False
                    status = "Negotiation"
                else:
                    is_won = False
                    status = "Sent"
                fu_count = 1 if status != "Sent" else 0
                last_fu = q_date

            qtn_no = store.add_quotation({
                "Quotation Date": q_date,
                "Customer Name": cust["Customer Name"],
                "Project / Scope Summary": scope,
                "Quotation Value (INR)": val,
                "Valid Until Date": valid_until,
                "Reminder Period (Days)": rem_days,
                "Last Follow-up Date": last_fu,
                "Current Status": status,
                "Follow-up Count": fu_count,
                "Notes": f"{scope} proposal for {cust['Contact Person']}",
            })

            log_entries.append({
                "Timestamp": f"{q_date.isoformat()} 10:30:00",
                "Record Type": "Quotation",
                "Record No.": qtn_no,
                "Customer Name": cust["Customer Name"],
                "Action Taken": "Email",
                "Notes": f"Sent quotation for {scope}",
            })

            # Linked invoice for Won quotations + 1 direct repeat invoice per month to keep Invoices 5-7/month
            if is_won:
                inv_date = min(dt.date(yr, mo, 28), q_date + dt.timedelta(days=rng.randint(2, 5)))
                due_date = inv_date + dt.timedelta(days=30)
                inv_rem = cust["Default Invoice Reminder (Days)"]
                total_val = round(val * (1.0 + gst_pct), 2)
                tds = round(val * 0.02, 2) if val >= 50000 else 0.0

                if m_idx < 10:  # Older months paid
                    pay_rec = round(total_val - tds, 2)
                    pay_status = "Paid"
                    pay_date = inv_date + dt.timedelta(days=rng.randint(7, 25))
                    pay_mode = rng.choice(["NEFT/RTGS", "UPI"])
                elif m_idx == 10:  # Oct 2026: mix of Paid, Partial, Overdue
                    if q_i < 2:
                        pay_rec = round(total_val - tds, 2)
                        pay_status = "Paid"
                        pay_date = inv_date + dt.timedelta(days=14)
                        pay_mode = "NEFT/RTGS"
                    elif q_i == 2:
                        pay_rec = round((total_val - tds) * 0.5, 2)
                        pay_status = "Partial"
                        pay_date = inv_date + dt.timedelta(days=12)
                        pay_mode = "UPI"
                    else:
                        pay_rec = 0.0
                        pay_status = "Overdue" if ref_today > due_date else "Unpaid"
                        pay_date = None
                        pay_mode = ""
                else:  # Nov 2026: 1 paid, rest Unpaid/Partial
                    if q_i == 0:
                        pay_rec = round(total_val - tds, 2)
                        pay_status = "Paid"
                        pay_date = inv_date + dt.timedelta(days=4)
                        pay_mode = "UPI"
                    elif q_i == 1:
                        pay_rec = round((total_val - tds) * 0.4, 2)
                        pay_status = "Partial"
                        pay_date = inv_date + dt.timedelta(days=3)
                        pay_mode = "NEFT/RTGS"
                    else:
                        pay_rec = 0.0
                        pay_status = "Unpaid"
                        pay_date = None
                        pay_mode = ""

                inv_no = store.add_invoice({
                    "Invoice Generated Date": inv_date,
                    "Customer Name": cust["Customer Name"],
                    "Base Amount (INR)": val,
                    "GST %": gst_pct,
                    "TDS Deducted (INR)": tds,
                    "Payment Received": pay_rec,
                    "Due Date": due_date,
                    "Reminder Period (Days)": inv_rem,
                    "Last Reminder / Follow-up Date": inv_date,
                    "Payment Status": pay_status,
                    "Last Payment Date": pay_date,
                    "Payment Mode": pay_mode,
                    "Linked Quotation No.": qtn_no,
                    "Last Follow-up Notes": f"Converted from {qtn_no} ({scope})",
                })
                store.update_quotation(qtn_no, {"Converted Invoice No.": inv_no})

                if pay_rec > 0 and pay_date:
                    log_entries.append({
                        "Timestamp": f"{pay_date.isoformat()} 15:00:00",
                        "Record Type": "Invoice",
                        "Record No.": inv_no,
                        "Customer Name": cust["Customer Name"],
                        "Action Taken": "Payment",
                        "Notes": f"Received ₹{pay_rec:,.2f} via {pay_mode}",
                    })

        # Add 1 recurring retainer invoice per month (so every month has 5-6 invoices)
        ret_cust = CUSTOMERS[(m_idx + 2) % len(CUSTOMERS)]
        ret_date = dt.date(yr, mo, 26)
        ret_base = 25000.0
        ret_total = 29500.0
        ret_paid = ret_total if m_idx < 11 else 0.0
        store.add_invoice({
            "Invoice Generated Date": ret_date,
            "Customer Name": ret_cust["Customer Name"],
            "Base Amount (INR)": ret_base,
            "GST %": 0.18,
            "Payment Received": ret_paid,
            "Due Date": ret_date + dt.timedelta(days=15),
            "Reminder Period (Days)": ret_cust["Default Invoice Reminder (Days)"],
            "Last Reminder / Follow-up Date": ret_date,
            "Payment Status": "Paid" if m_idx < 11 else "Unpaid",
            "Last Payment Date": (ret_date + dt.timedelta(days=5)) if m_idx < 11 else None,
            "Payment Mode": "NEFT/RTGS" if m_idx < 11 else "",
            "Last Follow-up Notes": "Monthly support retainer",
        })

        # 6 to 7 expenses per month (4 fixed + 2-3 variable)
        for e_i, (vname, vgstin, cat, desc, base_e, igst_e, pmode, claim) in enumerate(MONTHLY_FIXED_EXPENSES):
            e_date = dt.date(yr, mo, min(28, 1 + e_i * 3))
            store.add_expense({
                "Expense Date": e_date,
                "Vendor Name": vname,
                "Vendor GSTIN": vgstin,
                "Expense Category": cat,
                "Description": f"{desc} ({yr}-{mo:02d})",
                "Bill / Invoice Ref No.": f"BILL-{yr}{mo:02d}-{e_i + 1:02d}",
                "Base Amount (INR)": base_e,
                "Input GST (INR)": igst_e,
                "Payment Mode": pmode,
                "Claimable for Tax": claim,
            })

        n_var = 2 if m_idx % 2 == 0 else 3
        for v_i in range(n_var):
            vname, vgstin, cat, desc, base_e, igst_e, pmode, claim = VARIABLE_EXPENSES[
                (m_idx + v_i) % len(VARIABLE_EXPENSES)
            ]
            e_date = dt.date(yr, mo, min(28, 12 + v_i * 5))
            store.add_expense({
                "Expense Date": e_date,
                "Vendor Name": vname,
                "Vendor GSTIN": vgstin,
                "Expense Category": cat,
                "Description": f"{desc} ({yr}-{mo:02d})",
                "Bill / Invoice Ref No.": f"VAR-{yr}{mo:02d}-{v_i + 1:02d}",
                "Base Amount (INR)": base_e,
                "Input GST (INR)": igst_e,
                "Payment Mode": pmode,
                "Claimable for Tax": claim,
            })

    store.append_logs(log_entries)
    store.refresh_summary()
    return output_path


if __name__ == "__main__":
    out = ROOT / "tests" / "fixtures" / "MSME_Test_Master_1Year.xlsx"
    build_one_year_test_workbook(out)
    print(f"Generated 1-year test workbook: {out}")
