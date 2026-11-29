"""Dual reporting engine: CA Income Tax & GST Financial Report + Quotation Pipeline Report."""

from __future__ import annotations

import calendar
import datetime as dt
import html
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from fpdf import FPDF
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.config import format_inr
from app.excel_store import QUOTATION_STATUSES, ExcelStore

_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_BOLD_FONT = Font(name="Calibri", size=11, bold=True)


def month_range(year: int, month: int) -> Tuple[dt.date, dt.date]:
    last_day = calendar.monthrange(year, month)[1]
    return dt.date(year, month, 1), dt.date(year, month, last_day)


def fy_quarter_range(fy_start_year: int, quarter: int) -> Tuple[dt.date, dt.date]:
    """Return inclusive (start_date, end_date) for Indian FY quarter (1=Apr-Jun .. 4=Jan-Mar)."""
    if quarter == 1:
        return dt.date(fy_start_year, 4, 1), dt.date(fy_start_year, 6, 30)
    if quarter == 2:
        return dt.date(fy_start_year, 7, 1), dt.date(fy_start_year, 9, 30)
    if quarter == 3:
        return dt.date(fy_start_year, 10, 1), dt.date(fy_start_year, 12, 31)
    if quarter == 4:
        return dt.date(fy_start_year + 1, 1, 1), dt.date(fy_start_year + 1, 3, 31)
    raise ValueError("Quarter must be 1, 2, 3, or 4")


@dataclass
class CAFinancialReport:
    start_date: dt.date
    end_date: dt.date
    business_name: str
    business_gstin: str
    business_address: str = ""
    business_phone: str = ""
    business_email: str = ""
    total_invoiced_base: float = 0.0
    output_gst: float = 0.0
    total_invoiced_value: float = 0.0
    total_cash_collected: float = 0.0
    outstanding_receivables: float = 0.0
    tds_deducted: float = 0.0
    total_claimable_expenses_base: float = 0.0
    input_gst_paid: float = 0.0
    total_claimable_expenses: float = 0.0
    net_profit_surplus: float = 0.0
    estimated_net_gst: float = 0.0
    expense_by_category: Dict[str, Dict[str, float]] = field(default_factory=dict)
    sales_invoices: List[Dict[str, Any]] = field(default_factory=list)
    claimable_expenses: List[Dict[str, Any]] = field(default_factory=list)


@dataclass
class QuotationPipelineReport:
    start_date: dt.date
    end_date: dt.date
    business_name: str
    business_address: str = ""
    total_quotations: int = 0
    total_quoted_value: float = 0.0
    status_breakdown: Dict[str, Dict[str, Any]] = field(default_factory=dict)
    won_count: int = 0
    won_value: float = 0.0
    conversion_rate_pct: float = 0.0
    pending_followups_count: int = 0
    quotations: List[Dict[str, Any]] = field(default_factory=list)


def generate_ca_financial_report(
    store: ExcelStore,
    start_date: dt.date,
    end_date: dt.date,
    business_name: str = "My MSME Business",
    business_gstin: str = "",
    business_address: str = "",
    business_phone: str = "",
    business_email: str = "",
) -> CAFinancialReport:
    """Build Report 1: CA / Income Tax & GST Financial Report (Invoices + Claimable Expenses)."""
    data = store.read_all()
    cust_gstin_map = {
        c["Customer Name"].lower(): c["GSTIN"] for c in data["customers"]
    }

    report = CAFinancialReport(
        start_date=start_date,
        end_date=end_date,
        business_name=business_name,
        business_gstin=business_gstin,
        business_address=business_address,
        business_phone=business_phone,
        business_email=business_email,
    )

    for inv in data["invoices"]:
        d = inv["Invoice Generated Date"]
        if not d or not (start_date <= d <= end_date):
            continue
        row = dict(inv)
        row["Customer GSTIN"] = cust_gstin_map.get(inv["Customer Name"].lower(), "")
        report.sales_invoices.append(row)

        report.total_invoiced_base += inv["Base Amount (INR)"]
        report.output_gst += inv["GST Amount (INR)"]
        report.total_invoiced_value += inv["Invoice Total Value"]
        report.total_cash_collected += inv["Payment Received"]
        report.outstanding_receivables += max(0.0, inv["Payment Balance"])
        report.tds_deducted += inv["TDS Deducted (INR)"]

    cat_map: Dict[str, Dict[str, float]] = defaultdict(
        lambda: {"count": 0, "base": 0.0, "input_gst": 0.0, "total": 0.0}
    )

    for exp in data["expenses"]:
        d = exp["Expense Date"]
        if not d or not (start_date <= d <= end_date):
            continue
        if exp["Claimable for Tax"].strip().lower() != "yes":
            continue
        report.claimable_expenses.append(dict(exp))
        report.total_claimable_expenses_base += exp["Base Amount (INR)"]
        report.input_gst_paid += exp["Input GST (INR)"]
        report.total_claimable_expenses += exp["Total Expense (INR)"]

        cat = exp["Expense Category"]
        cat_map[cat]["count"] += 1
        cat_map[cat]["base"] += exp["Base Amount (INR)"]
        cat_map[cat]["input_gst"] += exp["Input GST (INR)"]
        cat_map[cat]["total"] += exp["Total Expense (INR)"]

    report.total_invoiced_base = round(report.total_invoiced_base, 2)
    report.output_gst = round(report.output_gst, 2)
    report.total_invoiced_value = round(report.total_invoiced_value, 2)
    report.total_cash_collected = round(report.total_cash_collected, 2)
    report.outstanding_receivables = round(report.outstanding_receivables, 2)
    report.tds_deducted = round(report.tds_deducted, 2)
    report.total_claimable_expenses_base = round(report.total_claimable_expenses_base, 2)
    report.input_gst_paid = round(report.input_gst_paid, 2)
    report.total_claimable_expenses = round(report.total_claimable_expenses, 2)
    report.net_profit_surplus = round(
        report.total_invoiced_base - report.total_claimable_expenses_base, 2
    )
    report.estimated_net_gst = round(report.output_gst - report.input_gst_paid, 2)
    report.expense_by_category = dict(sorted(cat_map.items()))
    return report


def generate_quotation_pipeline_report(
    store: ExcelStore,
    start_date: dt.date,
    end_date: dt.date,
    business_name: str = "My MSME Business",
    as_of: dt.date | None = None,
    business_address: str = "",
) -> QuotationPipelineReport:
    """Build Report 2: Quotation Pipeline & Conversion Report."""
    today = as_of or dt.date.today()
    data = store.read_all()
    report = QuotationPipelineReport(
        start_date=start_date,
        end_date=end_date,
        business_name=business_name,
        business_address=business_address,
    )

    breakdown: Dict[str, Dict[str, Any]] = {
        s: {"count": 0, "value": 0.0} for s in QUOTATION_STATUSES
    }

    for qtn in data["quotations"]:
        d = qtn["Quotation Date"]
        if not d or not (start_date <= d <= end_date):
            continue
        report.quotations.append(dict(qtn))
        report.total_quotations += 1
        val = qtn["Quotation Value (INR)"]
        report.total_quoted_value += val
        st = qtn["Current Status"]
        if st not in breakdown:
            breakdown[st] = {"count": 0, "value": 0.0}
        breakdown[st]["count"] += 1
        breakdown[st]["value"] += val

        if st == "Won (PO/PR)":
            report.won_count += 1
            report.won_value += val
        elif st in ("Sent", "Follow-up Due", "Negotiation"):
            next_fu = qtn["Next Follow-up Date"]
            if next_fu and today >= next_fu:
                report.pending_followups_count += 1

    report.total_quoted_value = round(report.total_quoted_value, 2)
    report.won_value = round(report.won_value, 2)
    report.conversion_rate_pct = round(
        (report.won_count / report.total_quotations) * 100.0, 2
    ) if report.total_quotations > 0 else 0.0
    report.status_breakdown = breakdown
    return report


def _auto_fit(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[col_letter].width = max(14, min(38, max_len + 4))


def export_ca_report_xlsx(report: CAFinancialReport, output_path: Path | str) -> Path:
    """Export CA Financial Report to a 3-tab Excel workbook (Tax_Summary, Sales_Invoices, Claimable_Expenses)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    # Tab 1: Tax_Summary
    ws_sum = wb.active
    ws_sum.title = "Tax_Summary"
    ws_sum.append([f"{report.business_name} — CA / Income Tax & GST Financial Report"])
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    ws_sum.append([f"Period: {report.start_date.isoformat()} to {report.end_date.isoformat()}"])
    if report.business_gstin:
        ws_sum.append([f"Business GSTIN: {report.business_gstin}"])
    ws_sum.append([])

    ws_sum.append(["Metric", "Amount (INR)"])
    for c in range(1, 3):
        cell = ws_sum.cell(ws_sum.max_row, c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT

    metrics = [
        ("Total Invoiced Base Revenue", report.total_invoiced_base),
        ("Output GST Collected", report.output_gst),
        ("Total Invoiced Value (incl. GST)", report.total_invoiced_value),
        ("Total Cash Collected", report.total_cash_collected),
        ("Outstanding Receivables", report.outstanding_receivables),
        ("TDS Deducted by Clients", report.tds_deducted),
        ("Total Claimable Expenses (Base)", report.total_claimable_expenses_base),
        ("Input GST Paid (ITC Eligible)", report.input_gst_paid),
        ("Total Claimable Expenses (incl. GST)", report.total_claimable_expenses),
        ("Net Profit / Surplus (Invoiced Base - Claimable Expenses)", report.net_profit_surplus),
        ("Estimated Net GST Payable (Output GST - Input GST)", report.estimated_net_gst),
    ]
    for label, val in metrics:
        ws_sum.append([label, val])
        ws_sum.cell(ws_sum.max_row, 2).number_format = "#,##0.00"
        if "Net " in label:
            ws_sum.cell(ws_sum.max_row, 1).font = _BOLD_FONT
            ws_sum.cell(ws_sum.max_row, 2).font = _BOLD_FONT

    ws_sum.append([])
    ws_sum.append(["Claimable Expenses by Category", "Count", "Base (INR)", "Input GST (INR)", "Total (INR)"])
    for c in range(1, 6):
        cell = ws_sum.cell(ws_sum.max_row, c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
    for cat, vals in report.expense_by_category.items():
        ws_sum.append([cat, vals["count"], round(vals["base"], 2), round(vals["input_gst"], 2), round(vals["total"], 2)])
        for c in (3, 4, 5):
            ws_sum.cell(ws_sum.max_row, c).number_format = "#,##0.00"
    _auto_fit(ws_sum)

    # Tab 2: Sales_Invoices
    ws_sales = wb.create_sheet("Sales_Invoices")
    sales_headers = [
        "Invoice No.", "Date", "Customer Name", "Customer GSTIN",
        "Base Amount (INR)", "GST %", "GST Amount (INR)", "Invoice Total (INR)",
        "TDS Deducted (INR)", "Payment Received", "Balance Due", "Payment Status",
    ]
    ws_sales.append(sales_headers)
    for c in range(1, len(sales_headers) + 1):
        ws_sales.cell(1, c).fill = _HEADER_FILL
        ws_sales.cell(1, c).font = _HEADER_FONT
    for inv in report.sales_invoices:
        ws_sales.append([
            inv["Invoice No."],
            inv["Invoice Generated Date"].isoformat() if inv["Invoice Generated Date"] else "",
            inv["Customer Name"],
            inv.get("Customer GSTIN", ""),
            inv["Base Amount (INR)"],
            inv["GST %"],
            inv["GST Amount (INR)"],
            inv["Invoice Total Value"],
            inv["TDS Deducted (INR)"],
            inv["Payment Received"],
            inv["Payment Balance"],
            inv["Payment Status"],
        ])
        for c in (5, 7, 8, 9, 10, 11):
            ws_sales.cell(ws_sales.max_row, c).number_format = "#,##0.00"
        ws_sales.cell(ws_sales.max_row, 6).number_format = "0%"
    _auto_fit(ws_sales)

    # Tab 3: Claimable_Expenses
    ws_exp = wb.create_sheet("Claimable_Expenses")
    exp_headers = [
        "Expense ID", "Date", "Vendor Name", "Vendor GSTIN", "Category",
        "Description", "Bill Ref No.", "Base Amount (INR)", "Input GST (INR)",
        "Total Expense (INR)", "Payment Mode",
    ]
    ws_exp.append(exp_headers)
    for c in range(1, len(exp_headers) + 1):
        ws_exp.cell(1, c).fill = _HEADER_FILL
        ws_exp.cell(1, c).font = _HEADER_FONT
    for exp in report.claimable_expenses:
        ws_exp.append([
            exp["Expense ID"],
            exp["Expense Date"].isoformat() if exp["Expense Date"] else "",
            exp["Vendor Name"],
            exp["Vendor GSTIN"],
            exp["Expense Category"],
            exp["Description"],
            exp["Bill / Invoice Ref No."],
            exp["Base Amount (INR)"],
            exp["Input GST (INR)"],
            exp["Total Expense (INR)"],
            exp["Payment Mode"],
        ])
        for c in (8, 9, 10):
            ws_exp.cell(ws_exp.max_row, c).number_format = "#,##0.00"
    _auto_fit(ws_exp)

    wb.save(out)
    return out


def export_quotation_report_xlsx(report: QuotationPipelineReport, output_path: Path | str) -> Path:
    """Export Quotation Pipeline Report to Excel (.xlsx)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Pipeline_Summary"
    ws.append([f"{report.business_name} — Quotation Pipeline & Conversion Report"])
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    ws.append([f"Period: {report.start_date.isoformat()} to {report.end_date.isoformat()}"])
    ws.append([])
    ws.append(["Total Quotations", report.total_quotations])
    ws.append(["Total Quoted Value (INR)", report.total_quoted_value])
    ws.cell(ws.max_row, 2).number_format = "#,##0.00"
    ws.append(["Won (PO/PR) Count", report.won_count])
    ws.append(["Won Value (INR)", report.won_value])
    ws.cell(ws.max_row, 2).number_format = "#,##0.00"
    ws.append(["Win / Conversion Rate %", report.conversion_rate_pct / 100.0])
    ws.cell(ws.max_row, 2).number_format = "0.0%"
    ws.append(["Pending Follow-ups Due", report.pending_followups_count])
    ws.append([])

    ws.append(["Status", "Count", "Value (INR)"])
    for c in range(1, 4):
        ws.cell(ws.max_row, c).fill = _HEADER_FILL
        ws.cell(ws.max_row, c).font = _HEADER_FONT
    for st, info in report.status_breakdown.items():
        ws.append([st, info["count"], round(info["value"], 2)])
        ws.cell(ws.max_row, 3).number_format = "#,##0.00"
    _auto_fit(ws)

    ws_list = wb.create_sheet("Quotation_Register")
    q_headers = [
        "Quotation No.", "Date", "Customer Name", "Scope Summary",
        "Value (INR)", "Valid Until", "Reminder (Days)", "Status",
        "Follow-ups", "Converted Invoice No.",
    ]
    ws_list.append(q_headers)
    for c in range(1, len(q_headers) + 1):
        ws_list.cell(1, c).fill = _HEADER_FILL
        ws_list.cell(1, c).font = _HEADER_FONT
    for q in report.quotations:
        ws_list.append([
            q["Quotation No."],
            q["Quotation Date"].isoformat() if q["Quotation Date"] else "",
            q["Customer Name"],
            q["Project / Scope Summary"],
            q["Quotation Value (INR)"],
            q["Valid Until Date"].isoformat() if q["Valid Until Date"] else "",
            q["Reminder Period (Days)"],
            q["Current Status"],
            q["Follow-up Count"],
            q["Converted Invoice No."],
        ])
        ws_list.cell(ws_list.max_row, 5).number_format = "#,##0.00"
    _auto_fit(ws_list)

    wb.save(out)
    return out


def export_ca_report_html(report: CAFinancialReport, output_path: Path | str) -> Path:
    """Export CA Financial Report as clean printable HTML."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    e = html.escape
    sales_rows = "".join(
        f"<tr><td>{e(i['Invoice No.'])}</td><td>{i['Invoice Generated Date']}</td>"
        f"<td>{e(i['Customer Name'])}</td><td>{e(i.get('Customer GSTIN', ''))}</td>"
        f"<td class='num'>{format_inr(i['Base Amount (INR)'])}</td>"
        f"<td class='num'>{format_inr(i['GST Amount (INR)'])}</td>"
        f"<td class='num'>{format_inr(i['Invoice Total Value'])}</td>"
        f"<td>{e(i['Payment Status'])}</td></tr>"
        for i in report.sales_invoices
    )
    exp_rows = "".join(
        f"<tr><td>{e(x['Expense ID'])}</td><td>{x['Expense Date']}</td>"
        f"<td>{e(x['Vendor Name'])}</td><td>{e(x['Vendor GSTIN'])}</td>"
        f"<td>{e(x['Expense Category'])}</td><td>{e(x['Bill / Invoice Ref No.'])}</td>"
        f"<td class='num'>{format_inr(x['Base Amount (INR)'])}</td>"
        f"<td class='num'>{format_inr(x['Input GST (INR)'])}</td></tr>"
        for x in report.claimable_expenses
    )
    html_doc = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<title>CA Financial Report - {e(report.business_name)}</title>
<style>
body {{ font-family: -apple-system, BlinkMacSystemFont, Segoe UI, sans-serif; margin: 28px; color: #1f2937; }}
h1, h2 {{ color: #1f4e78; }}
table {{ border-collapse: collapse; width: 100%; margin: 14px 0 24px; font-size: 13px; }}
th, td {{ border: 1px solid #d1d5db; padding: 6px 8px; text-align: left; }}
th {{ background: #1f4e78; color: #fff; }}
.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
</style></head><body>
<h1>{e(report.business_name)} — CA / Income Tax &amp; GST Financial Report</h1>
<p><strong>Period:</strong> {report.start_date} to {report.end_date} | <strong>GSTIN:</strong> {e(report.business_gstin or 'N/A')}</p>
<h2>Tax &amp; P&amp;L Summary</h2>
<table>
<tr><th>Metric</th><th class="num">Amount</th></tr>
<tr><td>Total Invoiced Base Revenue</td><td class="num">{format_inr(report.total_invoiced_base)}</td></tr>
<tr><td>Output GST Collected</td><td class="num">{format_inr(report.output_gst)}</td></tr>
<tr><td>Total Cash Collected</td><td class="num">{format_inr(report.total_cash_collected)}</td></tr>
<tr><td>Outstanding Receivables</td><td class="num">{format_inr(report.outstanding_receivables)}</td></tr>
<tr><td>TDS Deducted</td><td class="num">{format_inr(report.tds_deducted)}</td></tr>
<tr><td>Total Claimable Expenses (Base)</td><td class="num">{format_inr(report.total_claimable_expenses_base)}</td></tr>
<tr><td>Input GST Paid (ITC Eligible)</td><td class="num">{format_inr(report.input_gst_paid)}</td></tr>
<tr><td><strong>Net Profit / Surplus</strong></td><td class="num"><strong>{format_inr(report.net_profit_surplus)}</strong></td></tr>
<tr><td><strong>Estimated Net GST Payable</strong></td><td class="num"><strong>{format_inr(report.estimated_net_gst)}</strong></td></tr>
</table>
<h2>Itemized Sales Register ({len(report.sales_invoices)})</h2>
<table><tr><th>Invoice No.</th><th>Date</th><th>Customer</th><th>GSTIN</th><th class="num">Base</th><th class="num">GST</th><th class="num">Total</th><th>Status</th></tr>{sales_rows}</table>
<h2>Itemized Claimable Expense Register ({len(report.claimable_expenses)})</h2>
<table><tr><th>Expense ID</th><th>Date</th><th>Vendor</th><th>GSTIN</th><th>Category</th><th>Bill Ref</th><th class="num">Base</th><th class="num">Input GST</th></tr>{exp_rows}</table>
</body></html>"""
    out.write_text(html_doc, encoding="utf-8")
    return out


def export_quotation_report_html(report: QuotationPipelineReport, output_path: Path | str) -> Path:
    """Export Quotation Pipeline Report as clean printable HTML."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    e = html.escape
    q_rows = "".join(
        f"<tr><td>{e(q['Quotation No.'])}</td><td>{q['Quotation Date']}</td>"
        f"<td>{e(q['Customer Name'])}</td><td>{e(q['Project / Scope Summary'])}</td>"
        f"<td class='num'>{format_inr(q['Quotation Value (INR)'])}</td>"
        f"<td>{e(q['Current Status'])}</td><td>{q['Follow-up Count']}</td></tr>"
        for q in report.quotations
    )
    st_rows = "".join(
        f"<tr><td>{e(st)}</td><td class='num'>{info['count']}</td><td class='num'>{format_inr(info['value'])}</td></tr>"
        for st, info in report.status_breakdown.items()
    )
    html_doc = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<title>Quotation Pipeline Report - {e(report.business_name)}</title>
<style>
body {{ font-family: -apple-system, BlinkMacSystemFont, Segoe UI, sans-serif; margin: 28px; color: #1f2937; }}
h1, h2 {{ color: #1f4e78; }}
table {{ border-collapse: collapse; width: 100%; margin: 14px 0 24px; font-size: 13px; }}
th, td {{ border: 1px solid #d1d5db; padding: 6px 8px; text-align: left; }}
th {{ background: #1f4e78; color: #fff; }}
.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
</style></head><body>
<h1>{e(report.business_name)} — Quotation Pipeline &amp; Conversion Report</h1>
<p><strong>Period:</strong> {report.start_date} to {report.end_date}</p>
<p><strong>Total Quotations:</strong> {report.total_quotations} | <strong>Total Value:</strong> {format_inr(report.total_quoted_value)} | <strong>Conversion Rate:</strong> {report.conversion_rate_pct:.1f}% | <strong>Pending Follow-ups:</strong> {report.pending_followups_count}</p>
<h2>Status Breakdown</h2>
<table><tr><th>Status</th><th class="num">Count</th><th class="num">Value</th></tr>{st_rows}</table>
<h2>Itemized Quotations ({len(report.quotations)})</h2>
<table><tr><th>Quotation No.</th><th>Date</th><th>Customer</th><th>Scope</th><th class="num">Value</th><th>Status</th><th>Follow-ups</th></tr>{q_rows}</table>
</body></html>"""
    out.write_text(html_doc, encoding="utf-8")
    return out


def _pdf_safe_inr(amount: float) -> str:
    return format_inr(amount).replace("₹", "INR ")


def export_ca_report_pdf(report: CAFinancialReport, output_path: Path | str) -> Path:
    """Export CA Financial Report as a clean PDF using fpdf2."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 9, f"{report.business_name} - CA Financial Report", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(
        0,
        6,
        f"Period: {report.start_date.isoformat()} to {report.end_date.isoformat()} | GSTIN: {report.business_gstin or 'N/A'}",
        new_x="LMARGIN",
        new_y="NEXT",
    )
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 7, "Tax & P&L Summary", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    rows = [
        ("Total Invoiced Base Revenue", _pdf_safe_inr(report.total_invoiced_base)),
        ("Output GST Collected", _pdf_safe_inr(report.output_gst)),
        ("Total Cash Collected", _pdf_safe_inr(report.total_cash_collected)),
        ("Outstanding Receivables", _pdf_safe_inr(report.outstanding_receivables)),
        ("TDS Deducted", _pdf_safe_inr(report.tds_deducted)),
        ("Total Claimable Expenses (Base)", _pdf_safe_inr(report.total_claimable_expenses_base)),
        ("Input GST Paid (ITC)", _pdf_safe_inr(report.input_gst_paid)),
        ("Net Profit / Surplus", _pdf_safe_inr(report.net_profit_surplus)),
        ("Estimated Net GST Payable", _pdf_safe_inr(report.estimated_net_gst)),
    ]
    for label, val in rows:
        pdf.cell(115, 6, label, border=1)
        pdf.cell(65, 6, val, border=1, align="R", new_x="LMARGIN", new_y="NEXT")

    pdf.ln(5)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 7, f"Sales Invoices ({len(report.sales_invoices)})", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    for inv in report.sales_invoices:
        pdf.cell(
            0,
            5,
            f"{inv['Invoice No.']} | {inv['Invoice Generated Date']} | {inv['Customer Name']} | Base: {_pdf_safe_inr(inv['Base Amount (INR)'])} | GST: {_pdf_safe_inr(inv['GST Amount (INR)'])} | {inv['Payment Status']}",
            new_x="LMARGIN",
            new_y="NEXT",
        )

    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 7, f"Claimable Expenses ({len(report.claimable_expenses)})", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    for exp in report.claimable_expenses:
        pdf.cell(
            0,
            5,
            f"{exp['Expense ID']} | {exp['Expense Date']} | {exp['Vendor Name']} | {exp['Expense Category']} | Base: {_pdf_safe_inr(exp['Base Amount (INR)'])} | ITC: {_pdf_safe_inr(exp['Input GST (INR)'])}",
            new_x="LMARGIN",
            new_y="NEXT",
        )

    pdf.output(str(out))
    return out


def export_quotation_report_pdf(report: QuotationPipelineReport, output_path: Path | str) -> Path:
    """Export Quotation Pipeline Report as a clean PDF using fpdf2."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 9, f"{report.business_name} - Quotation Pipeline Report", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 6, f"Period: {report.start_date.isoformat()} to {report.end_date.isoformat()}", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(
        0,
        6,
        f"Total: {report.total_quotations} | Value: {_pdf_safe_inr(report.total_quoted_value)} | Won: {report.won_count} ({report.conversion_rate_pct:.1f}%)",
        new_x="LMARGIN",
        new_y="NEXT",
    )
    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 7, "Status Breakdown", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    for st, info in report.status_breakdown.items():
        pdf.cell(90, 6, st, border=1)
        pdf.cell(30, 6, str(info["count"]), border=1, align="R")
        pdf.cell(60, 6, _pdf_safe_inr(info["value"]), border=1, align="R", new_x="LMARGIN", new_y="NEXT")

    pdf.ln(5)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 7, f"Quotations ({len(report.quotations)})", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    for q in report.quotations:
        pdf.cell(
            0,
            5,
            f"{q['Quotation No.']} | {q['Quotation Date']} | {q['Customer Name']} | {_pdf_safe_inr(q['Quotation Value (INR)'])} | {q['Current Status']}",
            new_x="LMARGIN",
            new_y="NEXT",
        )

    pdf.output(str(out))
    return out
