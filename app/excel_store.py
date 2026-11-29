"""Safe openpyxl master workbook reader, writer, formula manager, and lock handler."""

from __future__ import annotations

import datetime as dt
import re
import shutil
import tempfile
import time
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SHEET_INVOICES = "Invoices"
SHEET_QUOTATIONS = "Quotations"
SHEET_EXPENSES = "Expenses"
SHEET_CUSTOMERS = "Customers"
SHEET_SUMMARY = "Monthly_Quarterly_Summary"
SHEET_LOG = "Followup_Log"

INVOICE_HEADERS = [
    "Invoice No.",
    "Invoice Generated Date",
    "Customer Name",
    "Base Amount (INR)",
    "GST %",
    "GST Amount (INR)",
    "Invoice Total Value",
    "TDS Deducted (INR)",
    "Payment Received",
    "Payment Balance",
    "Due Date",
    "Reminder Period (Days)",
    "Last Reminder / Follow-up Date",
    "Next Reminder Date",
    "Days Elapsed",
    "Reminder Alert Status",
    "Aging Bucket",
    "Payment Status",
    "Last Payment Date",
    "Payment Mode",
    "Linked Quotation No.",
    "Last Follow-up Notes",
]

QUOTATION_HEADERS = [
    "Quotation No.",
    "Quotation Date",
    "Customer Name",
    "Project / Scope Summary",
    "Quotation Value (INR)",
    "Valid Until Date",
    "Reminder Period (Days)",
    "Last Follow-up Date",
    "Next Follow-up Date",
    "Current Status",
    "Follow-up Count",
    "Converted Invoice No.",
    "Notes",
]

EXPENSE_HEADERS = [
    "Expense ID",
    "Expense Date",
    "Vendor Name",
    "Vendor GSTIN",
    "Expense Category",
    "Description",
    "Bill / Invoice Ref No.",
    "Base Amount (INR)",
    "Input GST (INR)",
    "Total Expense (INR)",
    "Payment Mode",
    "Claimable for Tax",
    "Receipt File Path",
]

CUSTOMER_HEADERS = [
    "Customer ID",
    "Customer Name",
    "Contact Person",
    "Phone / WhatsApp",
    "Email",
    "GSTIN",
    "Billing Address",
    "Default Invoice Reminder (Days)",
    "Default Quote Cadence (Days)",
    "Total Business Value (INR)",
    "Outstanding Balance (INR)",
]

SUMMARY_MONTHLY_HEADERS = [
    "Year-Month (YYYY-MM)",
    "FY Quarter (Q1-Q4)",
    "Invoices Count",
    "Total Invoiced (INR)",
    "Output GST (INR)",
    "Total Collected (INR)",
    "Total Balance Due (INR)",
    "Claimable Expenses (INR)",
    "Input GST (INR)",
    "Net Income / Surplus (INR)",
    "Quotations Count",
    "Quotations Value (INR)",
    "Quotations Won (PO/PR)",
    "Conversion Rate %",
]

LOG_HEADERS = [
    "Timestamp",
    "Record Type",
    "Record No.",
    "Customer Name",
    "Action Taken",
    "Notes",
]

EXPENSE_CATEGORIES = [
    "Rent & Utilities",
    "Salaries & Wages",
    "Raw Materials / Inventory",
    "Software & Subscriptions",
    "Travel & Conveyance",
    "Professional & Legal Fees",
    "Marketing & Ads",
    "Office Supplies",
    "Repairs & Maintenance",
    "Other",
]

PAYMENT_MODES_INVOICE = ["UPI", "NEFT/RTGS", "Cheque", "Cash"]
PAYMENT_MODES_EXPENSE = ["UPI", "NEFT/RTGS", "Card", "Cheque", "Cash"]
QUOTATION_STATUSES = [
    "Draft",
    "Sent",
    "Follow-up Due",
    "Negotiation",
    "Won (PO/PR)",
    "Lost",
    "Expired",
]
INVOICE_STATUSES = ["Unpaid", "Partial", "Paid", "Overdue"]

GSTIN_PATTERN = re.compile(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$")

_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
_SUBHEADER_FONT = Font(name="Calibri", size=11, bold=True, color="1F4E78")
_THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


class WorkbookLockedError(Exception):
    """Raised when the master Excel workbook is locked by another process."""


class SchemaValidationError(Exception):
    """Raised when a required sheet or column header is missing."""


def sanitize_text(value: Any) -> str:
    """Prevent Excel formula injection in user-entered text cells."""
    if value is None:
        return ""
    text = str(value).strip()
    if text and text[0] in ("=", "+", "-", "@"):
        return "'" + text
    return text


def unsanitize_text(value: Any) -> str:
    """Strip leading formula-escape apostrophe when reading text back."""
    if value is None:
        return ""
    text = str(value).strip()
    if len(text) >= 2 and text[0] == "'" and text[1] in ("=", "+", "-", "@"):
        return text[1:]
    return text


def parse_date(val: Any) -> Optional[dt.date]:
    """Parse date/datetime/ISO string into a datetime.date object."""
    if val is None or val == "":
        return None
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    text = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def to_float(val: Any, default: float = 0.0) -> float:
    if val is None or val == "":
        return default
    if isinstance(val, (int, float)):
        return float(val)
    text = str(val).strip().replace(",", "").replace("₹", "")
    if text.endswith("%"):
        try:
            return float(text[:-1]) / 100.0
        except ValueError:
            return default
    try:
        return float(text)
    except ValueError:
        return default


def to_int(val: Any, default: int = 0) -> int:
    if val is None or val == "":
        return default
    try:
        return int(round(float(str(val).strip())))
    except ValueError:
        return default


def indian_fy_quarter(d: dt.date) -> Tuple[str, str]:
    """Return (FY label e.g. 'FY 2026-27', Quarter e.g. 'Q1 (Apr-Jun)')."""
    m = d.month
    y = d.year
    if 4 <= m <= 6:
        return f"FY {y}-{str(y + 1)[-2:]}", "Q1 (Apr-Jun)"
    if 7 <= m <= 9:
        return f"FY {y}-{str(y + 1)[-2:]}", "Q2 (Jul-Sep)"
    if 10 <= m <= 12:
        return f"FY {y}-{str(y + 1)[-2:]}", "Q3 (Oct-Dec)"
    return f"FY {y - 1}-{str(y)[-2:]}", "Q4 (Jan-Mar)"


def validate_gstin(gstin: str) -> bool:
    """Validate 15-character Indian GSTIN format (empty string is valid since optional)."""
    cleaned = gstin.strip().upper()
    if not cleaned:
        return True
    return bool(GSTIN_PATTERN.match(cleaned))


def _style_header_row(ws: openpyxl.worksheet.worksheet.Worksheet, headers: List[str], row_idx: int = 1) -> None:
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=header)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER
    ws.row_dimensions[row_idx].height = 28


def _auto_fit_columns(ws: openpyxl.worksheet.worksheet.Worksheet, min_width: int = 12, max_width: int = 34) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "1,00,000.00"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))


def _apply_invoice_formulas(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int) -> None:
    ws.cell(row=row_idx, column=6, value=f"=D{row_idx}*E{row_idx}").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=7, value=f"=D{row_idx}+F{row_idx}").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=10, value=f"=G{row_idx}-H{row_idx}-I{row_idx}").number_format = "#,##0.00"
    ws.cell(row=row_idx, column=14, value=f"=M{row_idx}+L{row_idx}").number_format = "YYYY-MM-DD"
    ws.cell(row=row_idx, column=15, value=f"=TODAY()-B{row_idx}").number_format = "0"
    ws.cell(
        row=row_idx,
        column=16,
        value=f'=IF(AND(J{row_idx}>0, TODAY()>=N{row_idx}), "REMINDER DUE", "OK")',
    )
    ws.cell(
        row=row_idx,
        column=17,
        value=(
            f'=IF(J{row_idx}<=0,"Paid",IF(O{row_idx}<=15,"0-15d",'
            f'IF(O{row_idx}<=30,"16-30d",IF(O{row_idx}<=60,"31-60d","60+d"))))'
        ),
    )


def _apply_quotation_formulas(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int) -> None:
    ws.cell(row=row_idx, column=9, value=f"=H{row_idx}+G{row_idx}").number_format = "YYYY-MM-DD"


def _apply_expense_formulas(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int) -> None:
    ws.cell(row=row_idx, column=10, value=f"=H{row_idx}+I{row_idx}").number_format = "#,##0.00"


def _apply_customer_formulas(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int) -> None:
    ws.cell(
        row=row_idx,
        column=10,
        value=f"=SUMIF(Invoices!$C:$C, B{row_idx}, Invoices!$G:$G)",
    ).number_format = "#,##0.00"
    ws.cell(
        row=row_idx,
        column=11,
        value=f"=SUMIF(Invoices!$C:$C, B{row_idx}, Invoices!$J:$J)",
    ).number_format = "#,##0.00"


class ExcelStore:
    """Manages reading, writing, formula preservation, and lock-safe access to the master .xlsx."""

    def __init__(self, file_path: Path | str) -> None:
        self.file_path = Path(file_path).expanduser()

    def ensure_workbook(self) -> None:
        """Create the master workbook with all 6 structured sheets if it does not exist."""
        if self.file_path.exists():
            return
        self.file_path.parent.mkdir(parents=True, exist_ok=True)
        wb = openpyxl.Workbook()
        # Rename default sheet
        ws_inv = wb.active
        ws_inv.title = SHEET_INVOICES
        _style_header_row(ws_inv, INVOICE_HEADERS)
        ws_inv.freeze_panes = "A2"
        _auto_fit_columns(ws_inv)

        for name, headers in [
            (SHEET_QUOTATIONS, QUOTATION_HEADERS),
            (SHEET_EXPENSES, EXPENSE_HEADERS),
            (SHEET_CUSTOMERS, CUSTOMER_HEADERS),
            (SHEET_SUMMARY, SUMMARY_MONTHLY_HEADERS),
            (SHEET_LOG, LOG_HEADERS),
        ]:
            ws = wb.create_sheet(title=name)
            _style_header_row(ws, headers)
            ws.freeze_panes = "A2"
            _auto_fit_columns(ws)

        self._save_with_retry(wb)

    def _open_shadow_workbook(self) -> openpyxl.Workbook:
        """Copy the .xlsx to a temporary shadow file before reading so Excel locks never block reads."""
        self.ensure_workbook()
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            tmp_path = Path(tmp.name)
        try:
            shutil.copy2(self.file_path, tmp_path)
            return openpyxl.load_workbook(tmp_path, data_only=False)
        finally:
            tmp_path.unlink(missing_ok=True)

    def _save_with_retry(self, wb: openpyxl.Workbook) -> None:
        """Save workbook with 3x 500ms retry backoff on lock errors."""
        last_err: Optional[Exception] = None
        for attempt in range(3):
            try:
                self.file_path.parent.mkdir(parents=True, exist_ok=True)
                wb.save(self.file_path)
                return
            except (PermissionError, OSError) as exc:
                last_err = exc
                if attempt < 2:
                    time.sleep(0.5)
        raise WorkbookLockedError(
            f"Please close {self.file_path.name} in Excel and click Retry."
        ) from last_err

    def validate_schema(self, wb: Optional[openpyxl.Workbook] = None) -> None:
        """Verify required sheets and header columns exist."""
        own_wb = wb is None
        if own_wb:
            wb = self._open_shadow_workbook()
        assert wb is not None
        expected = {
            SHEET_INVOICES: INVOICE_HEADERS,
            SHEET_QUOTATIONS: QUOTATION_HEADERS,
            SHEET_EXPENSES: EXPENSE_HEADERS,
            SHEET_CUSTOMERS: CUSTOMER_HEADERS,
            SHEET_SUMMARY: SUMMARY_MONTHLY_HEADERS,
            SHEET_LOG: LOG_HEADERS,
        }
        for sheet_name, req_headers in expected.items():
            if sheet_name not in wb.sheetnames:
                raise SchemaValidationError(f"Missing required sheet: '{sheet_name}'")
            ws = wb[sheet_name]
            actual = [
                str(ws.cell(row=1, column=i).value or "").strip()
                for i in range(1, len(req_headers) + 1)
            ]
            for idx, col_name in enumerate(req_headers):
                if actual[idx] != col_name:
                    raise SchemaValidationError(
                        f"Sheet '{sheet_name}' column {idx + 1} expected '{col_name}', found '{actual[idx]}'"
                    )

    def validate_workbook_integrity(self) -> List[str]:
        """Inspect manual Excel edits for invalid dates, non-numeric amounts, duplicates, or broken formulas."""
        wb = self._open_shadow_workbook()
        self.validate_schema(wb)
        issues: List[str] = []

        def _is_num(val: Any) -> bool:
            if val is None or val == "":
                return True
            if isinstance(val, (int, float)):
                return True
            cleaned = str(val).strip().replace(",", "").replace("₹", "").rstrip("%")
            try:
                float(cleaned)
                return True
            except ValueError:
                return False

        # 1. Invoices checks
        seen_inv: set[str] = set()
        for r, row in self._sheet_rows(wb[SHEET_INVOICES], INVOICE_HEADERS):
            inv_no = str(row.get("Invoice No.") or "").strip()
            if not inv_no:
                issues.append(f"Invoices Row {r}: Missing 'Invoice No.'")
            elif inv_no in seen_inv:
                issues.append(f"Invoices Row {r}: Duplicate Invoice No. '{inv_no}'")
            seen_inv.add(inv_no)

            for dcol in ("Invoice Generated Date", "Due Date"):
                if row.get(dcol) and parse_date(row.get(dcol)) is None:
                    issues.append(f"Invoices Row {r} ({inv_no}): Invalid date '{row.get(dcol)}' in '{dcol}'")
            for ncol in ("Base Amount (INR)", "Payment Received", "TDS Deducted (INR)", "Reminder Period (Days)"):
                if not _is_num(row.get(ncol)):
                    issues.append(f"Invoices Row {r} ({inv_no}): Non-numeric value '{row.get(ncol)}' in '{ncol}'")
            st = str(row.get("Payment Status") or "").strip()
            if st and st not in INVOICE_STATUSES:
                issues.append(f"Invoices Row {r} ({inv_no}): Unexpected Payment Status '{st}'")
            for fcol in ("GST Amount (INR)", "Invoice Total Value", "Payment Balance", "Next Reminder Date"):
                fval = str(row.get(fcol) or "").strip()
                if fval and not fval.startswith("="):
                    issues.append(f"Invoices Row {r} ({inv_no}): Formula overwritten in '{fcol}' (found '{fval}')")

        # 2. Quotations checks
        seen_qtn: set[str] = set()
        for r, row in self._sheet_rows(wb[SHEET_QUOTATIONS], QUOTATION_HEADERS):
            qno = str(row.get("Quotation No.") or "").strip()
            if not qno:
                issues.append(f"Quotations Row {r}: Missing 'Quotation No.'")
            elif qno in seen_qtn:
                issues.append(f"Quotations Row {r}: Duplicate Quotation No. '{qno}'")
            seen_qtn.add(qno)

            for dcol in ("Quotation Date", "Valid Until Date"):
                if row.get(dcol) and parse_date(row.get(dcol)) is None:
                    issues.append(f"Quotations Row {r} ({qno}): Invalid date '{row.get(dcol)}' in '{dcol}'")
            for ncol in ("Quotation Value (INR)", "Reminder Period (Days)"):
                if not _is_num(row.get(ncol)):
                    issues.append(f"Quotations Row {r} ({qno}): Non-numeric value '{row.get(ncol)}' in '{ncol}'")
            st = str(row.get("Current Status") or "").strip()
            if st and st not in QUOTATION_STATUSES:
                issues.append(f"Quotations Row {r} ({qno}): Unexpected Status '{st}'")
            nfu = str(row.get("Next Follow-up Date") or "").strip()
            if nfu and not nfu.startswith("="):
                issues.append(f"Quotations Row {r} ({qno}): Formula overwritten in 'Next Follow-up Date'")

        # 3. Expenses checks
        seen_exp: set[str] = set()
        for r, row in self._sheet_rows(wb[SHEET_EXPENSES], EXPENSE_HEADERS):
            eid = str(row.get("Expense ID") or "").strip()
            if not eid:
                issues.append(f"Expenses Row {r}: Missing 'Expense ID'")
            elif eid in seen_exp:
                issues.append(f"Expenses Row {r}: Duplicate Expense ID '{eid}'")
            seen_exp.add(eid)

            if row.get("Expense Date") and parse_date(row.get("Expense Date")) is None:
                issues.append(f"Expenses Row {r} ({eid}): Invalid Expense Date '{row.get('Expense Date')}'")
            for ncol in ("Base Amount (INR)", "Input GST (INR)"):
                if not _is_num(row.get(ncol)):
                    issues.append(f"Expenses Row {r} ({eid}): Non-numeric value '{row.get(ncol)}' in '{ncol}'")
            vgstin = str(row.get("Vendor GSTIN") or "").strip()
            if vgstin and not validate_gstin(vgstin):
                issues.append(f"Expenses Row {r} ({eid}): Invalid Vendor GSTIN '{vgstin}'")

        # 4. Customers checks
        seen_cust: set[str] = set()
        for r, row in self._sheet_rows(wb[SHEET_CUSTOMERS], CUSTOMER_HEADERS):
            cname = str(row.get("Customer Name") or "").strip()
            if not cname:
                issues.append(f"Customers Row {r}: Missing 'Customer Name'")
            elif cname.lower() in seen_cust:
                issues.append(f"Customers Row {r}: Duplicate Customer Name '{cname}'")
            seen_cust.add(cname.lower())

            cgstin = str(row.get("GSTIN") or "").strip()
            if cgstin and not validate_gstin(cgstin):
                issues.append(f"Customers Row {r} ({cname}): Invalid GSTIN '{cgstin}'")

        return issues

    @staticmethod
    def _sheet_rows(ws: openpyxl.worksheet.worksheet.Worksheet, headers: List[str]) -> List[Tuple[int, Dict[str, Any]]]:
        rows: List[Tuple[int, Dict[str, Any]]] = []
        for r in range(2, ws.max_row + 1):
            values = [ws.cell(row=r, column=c).value for c in range(1, len(headers) + 1)]
            if all(v is None or str(v).strip() == "" for v in values):
                continue
            row_dict = {}
            for h, v in zip(headers, values):
                if isinstance(v, str):
                    row_dict[h] = unsanitize_text(v)
                else:
                    row_dict[h] = v
            rows.append((r, row_dict))
        return rows

    def _compute_invoice_derived(self, raw: Dict[str, Any], row_num: int) -> Dict[str, Any]:
        base = to_float(raw.get("Base Amount (INR)"))
        gst_pct = to_float(raw.get("GST %"))
        if gst_pct > 1.0:
            gst_pct = gst_pct / 100.0
        gst_amt = round(base * gst_pct, 2)
        total = round(base + gst_amt, 2)
        tds = to_float(raw.get("TDS Deducted (INR)"))
        received = to_float(raw.get("Payment Received"))
        balance = round(total - tds - received, 2)
        gen_date = parse_date(raw.get("Invoice Generated Date"))
        due_date = parse_date(raw.get("Due Date"))
        rem_days = to_int(raw.get("Reminder Period (Days)"), 15)
        last_rem = parse_date(raw.get("Last Reminder / Follow-up Date")) or gen_date
        next_rem = (last_rem + dt.timedelta(days=rem_days)) if last_rem else None
        today = dt.date.today()
        days_elapsed = (today - gen_date).days if gen_date else 0
        alert_status = "REMINDER DUE" if (balance > 0 and next_rem and today >= next_rem) else "OK"
        if balance <= 0:
            aging = "Paid"
        elif days_elapsed <= 15:
            aging = "0-15d"
        elif days_elapsed <= 30:
            aging = "16-30d"
        elif days_elapsed <= 60:
            aging = "31-60d"
        else:
            aging = "60+d"

        return {
            "_row": row_num,
            "Invoice No.": str(raw.get("Invoice No.") or "").strip(),
            "Invoice Generated Date": gen_date,
            "Customer Name": str(raw.get("Customer Name") or "").strip(),
            "Base Amount (INR)": base,
            "GST %": gst_pct,
            "GST Amount (INR)": gst_amt,
            "Invoice Total Value": total,
            "TDS Deducted (INR)": tds,
            "Payment Received": received,
            "Payment Balance": balance,
            "Due Date": due_date,
            "Reminder Period (Days)": rem_days,
            "Last Reminder / Follow-up Date": last_rem,
            "Next Reminder Date": next_rem,
            "Days Elapsed": days_elapsed,
            "Reminder Alert Status": alert_status,
            "Aging Bucket": aging,
            "Payment Status": str(raw.get("Payment Status") or "Unpaid").strip(),
            "Last Payment Date": parse_date(raw.get("Last Payment Date")),
            "Payment Mode": str(raw.get("Payment Mode") or "").strip(),
            "Linked Quotation No.": str(raw.get("Linked Quotation No.") or "").strip(),
            "Last Follow-up Notes": str(raw.get("Last Follow-up Notes") or "").strip(),
        }

    def _compute_quotation_derived(self, raw: Dict[str, Any], row_num: int) -> Dict[str, Any]:
        q_date = parse_date(raw.get("Quotation Date"))
        valid_until = parse_date(raw.get("Valid Until Date"))
        rem_days = to_int(raw.get("Reminder Period (Days)"), 5)
        last_fu = parse_date(raw.get("Last Follow-up Date")) or q_date
        next_fu = (last_fu + dt.timedelta(days=rem_days)) if last_fu else None
        return {
            "_row": row_num,
            "Quotation No.": str(raw.get("Quotation No.") or "").strip(),
            "Quotation Date": q_date,
            "Customer Name": str(raw.get("Customer Name") or "").strip(),
            "Project / Scope Summary": str(raw.get("Project / Scope Summary") or "").strip(),
            "Quotation Value (INR)": to_float(raw.get("Quotation Value (INR)")),
            "Valid Until Date": valid_until,
            "Reminder Period (Days)": rem_days,
            "Last Follow-up Date": last_fu,
            "Next Follow-up Date": next_fu,
            "Current Status": str(raw.get("Current Status") or "Sent").strip(),
            "Follow-up Count": to_int(raw.get("Follow-up Count"), 0),
            "Converted Invoice No.": str(raw.get("Converted Invoice No.") or "").strip(),
            "Notes": str(raw.get("Notes") or "").strip(),
        }

    def _compute_expense_derived(self, raw: Dict[str, Any], row_num: int) -> Dict[str, Any]:
        base = to_float(raw.get("Base Amount (INR)"))
        igst = to_float(raw.get("Input GST (INR)"))
        return {
            "_row": row_num,
            "Expense ID": str(raw.get("Expense ID") or "").strip(),
            "Expense Date": parse_date(raw.get("Expense Date")),
            "Vendor Name": str(raw.get("Vendor Name") or "").strip(),
            "Vendor GSTIN": str(raw.get("Vendor GSTIN") or "").strip().upper(),
            "Expense Category": str(raw.get("Expense Category") or "Other").strip(),
            "Description": str(raw.get("Description") or "").strip(),
            "Bill / Invoice Ref No.": str(raw.get("Bill / Invoice Ref No.") or "").strip(),
            "Base Amount (INR)": base,
            "Input GST (INR)": igst,
            "Total Expense (INR)": round(base + igst, 2),
            "Payment Mode": str(raw.get("Payment Mode") or "UPI").strip(),
            "Claimable for Tax": str(raw.get("Claimable for Tax") or "Yes").strip(),
            "Receipt File Path": str(raw.get("Receipt File Path") or "").strip(),
        }

    def read_all(self) -> Dict[str, List[Dict[str, Any]]]:
        """Read all sheets from a shadow copy and compute derived values."""
        wb = self._open_shadow_workbook()
        self.validate_schema(wb)

        invoices = [
            self._compute_invoice_derived(raw, r)
            for r, raw in self._sheet_rows(wb[SHEET_INVOICES], INVOICE_HEADERS)
        ]
        quotations = [
            self._compute_quotation_derived(raw, r)
            for r, raw in self._sheet_rows(wb[SHEET_QUOTATIONS], QUOTATION_HEADERS)
        ]
        expenses = [
            self._compute_expense_derived(raw, r)
            for r, raw in self._sheet_rows(wb[SHEET_EXPENSES], EXPENSE_HEADERS)
        ]

        # Compute customer totals from invoices
        cust_total: Dict[str, float] = defaultdict(float)
        cust_out: Dict[str, float] = defaultdict(float)
        for inv in invoices:
            cname = inv["Customer Name"].lower()
            cust_total[cname] += inv["Invoice Total Value"]
            cust_out[cname] += max(0.0, inv["Payment Balance"])

        customers = []
        for r, raw in self._sheet_rows(wb[SHEET_CUSTOMERS], CUSTOMER_HEADERS):
            cname = str(raw.get("Customer Name") or "").strip()
            customers.append(
                {
                    "_row": r,
                    "Customer ID": str(raw.get("Customer ID") or "").strip(),
                    "Customer Name": cname,
                    "Contact Person": str(raw.get("Contact Person") or "").strip(),
                    "Phone / WhatsApp": str(raw.get("Phone / WhatsApp") or "").strip(),
                    "Email": str(raw.get("Email") or "").strip(),
                    "GSTIN": str(raw.get("GSTIN") or "").strip().upper(),
                    "Billing Address": str(raw.get("Billing Address") or "").strip(),
                    "Default Invoice Reminder (Days)": to_int(raw.get("Default Invoice Reminder (Days)"), 15),
                    "Default Quote Cadence (Days)": to_int(raw.get("Default Quote Cadence (Days)"), 5),
                    "Total Business Value (INR)": round(cust_total[cname.lower()], 2),
                    "Outstanding Balance (INR)": round(cust_out[cname.lower()], 2),
                }
            )

        logs = [
            {
                "_row": r,
                "Timestamp": str(raw.get("Timestamp") or "").strip(),
                "Record Type": str(raw.get("Record Type") or "").strip(),
                "Record No.": str(raw.get("Record No.") or "").strip(),
                "Customer Name": str(raw.get("Customer Name") or "").strip(),
                "Action Taken": str(raw.get("Action Taken") or "").strip(),
                "Notes": str(raw.get("Notes") or "").strip(),
            }
            for r, raw in self._sheet_rows(wb[SHEET_LOG], LOG_HEADERS)
        ]

        return {
            "invoices": invoices,
            "quotations": quotations,
            "expenses": expenses,
            "customers": customers,
            "logs": logs,
        }

    def next_id(self, prefix: str, existing_ids: List[str], year: Optional[int] = None) -> str:
        """Generate sequential ID like INV-2026-001, QTN-2026-001, EXP-2026-001, or CUST-001."""
        max_num = 0
        if prefix == "CUST":
            pat = re.compile(r"^CUST-(\d+)$")
            for eid in existing_ids:
                m = pat.match(eid.strip())
                if m:
                    max_num = max(max_num, int(m.group(1)))
            return f"CUST-{max_num + 1:03d}"

        yr = year or dt.date.today().year
        pat = re.compile(rf"^{re.escape(prefix)}-{yr}-(\d+)$")
        for eid in existing_ids:
            m = pat.match(eid.strip())
            if m:
                max_num = max(max_num, int(m.group(1)))
        return f"{prefix}-{yr}-{max_num + 1:03d}"

    def _open_for_write(self) -> openpyxl.Workbook:
        self.ensure_workbook()
        wb = openpyxl.load_workbook(self.file_path, data_only=False)
        self.validate_schema(wb)
        return wb

    def add_customer(self, customer: Dict[str, Any]) -> str:
        """Add a new customer, validating case-insensitive name uniqueness."""
        wb = self._open_for_write()
        ws = wb[SHEET_CUSTOMERS]
        existing = self._sheet_rows(ws, CUSTOMER_HEADERS)
        new_name = sanitize_text(customer["Customer Name"])
        for _, row in existing:
            if str(row["Customer Name"]).strip().lower() == new_name.lower():
                raise ValueError(f"Customer '{new_name}' already exists.")
        gstin = str(customer.get("GSTIN") or "").strip().upper()
        if not validate_gstin(gstin):
            raise ValueError(f"Invalid 15-character GSTIN: '{gstin}'")

        cust_id = customer.get("Customer ID") or self.next_id(
            "CUST", [str(r["Customer ID"]) for _, r in existing]
        )
        row_idx = ws.max_row + 1
        if row_idx == 2 and all(ws.cell(2, c).value is None for c in range(1, 5)):
            row_idx = 2

        ws.cell(row_idx, 1, sanitize_text(cust_id))
        ws.cell(row_idx, 2, new_name)
        ws.cell(row_idx, 3, sanitize_text(customer.get("Contact Person", "")))
        ws.cell(row_idx, 4, sanitize_text(customer.get("Phone / WhatsApp", "")))
        ws.cell(row_idx, 5, sanitize_text(customer.get("Email", "")))
        ws.cell(row_idx, 6, sanitize_text(gstin))
        ws.cell(row_idx, 7, sanitize_text(customer.get("Billing Address", "")))
        ws.cell(row_idx, 8, to_int(customer.get("Default Invoice Reminder (Days)"), 15))
        ws.cell(row_idx, 9, to_int(customer.get("Default Quote Cadence (Days)"), 5))
        _apply_customer_formulas(ws, row_idx)
        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)
        return cust_id

    def add_invoice(self, invoice: Dict[str, Any]) -> str:
        """Append a new invoice row with live Excel formulas."""
        wb = self._open_for_write()
        ws = wb[SHEET_INVOICES]
        existing = self._sheet_rows(ws, INVOICE_HEADERS)
        gen_date = parse_date(invoice.get("Invoice Generated Date")) or dt.date.today()
        inv_no = invoice.get("Invoice No.") or self.next_id(
            "INV", [str(r["Invoice No."]) for _, r in existing], year=gen_date.year
        )
        due_date = parse_date(invoice.get("Due Date")) or (gen_date + dt.timedelta(days=30))
        last_rem = parse_date(invoice.get("Last Reminder / Follow-up Date")) or gen_date
        rem_days = max(1, to_int(invoice.get("Reminder Period (Days)"), 15))
        gst_pct = to_float(invoice.get("GST %"), 0.18)
        if gst_pct > 1.0:
            gst_pct /= 100.0

        row_idx = ws.max_row + 1
        if row_idx == 2 and all(ws.cell(2, c).value is None for c in range(1, 5)):
            row_idx = 2

        ws.cell(row_idx, 1, sanitize_text(inv_no))
        c_gen = ws.cell(row_idx, 2, gen_date)
        c_gen.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 3, sanitize_text(invoice["Customer Name"]))
        c_base = ws.cell(row_idx, 4, to_float(invoice.get("Base Amount (INR)")))
        c_base.number_format = "#,##0.00"
        c_gst = ws.cell(row_idx, 5, gst_pct)
        c_gst.number_format = "0%"
        c_tds = ws.cell(row_idx, 8, to_float(invoice.get("TDS Deducted (INR)"), 0.0))
        c_tds.number_format = "#,##0.00"
        c_rec = ws.cell(row_idx, 9, to_float(invoice.get("Payment Received"), 0.0))
        c_rec.number_format = "#,##0.00"
        c_due = ws.cell(row_idx, 11, due_date)
        c_due.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 12, rem_days)
        c_lrem = ws.cell(row_idx, 13, last_rem)
        c_lrem.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 18, sanitize_text(invoice.get("Payment Status", "Unpaid")))
        lpay = parse_date(invoice.get("Last Payment Date"))
        c_lpay = ws.cell(row_idx, 19, lpay)
        if lpay:
            c_lpay.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 20, sanitize_text(invoice.get("Payment Mode", "")))
        ws.cell(row_idx, 21, sanitize_text(invoice.get("Linked Quotation No.", "")))
        ws.cell(row_idx, 22, sanitize_text(invoice.get("Last Follow-up Notes", "")))
        _apply_invoice_formulas(ws, row_idx)

        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)
        return inv_no

    def update_invoice(self, invoice_no: str, updates: Dict[str, Any]) -> None:
        """Update fields of an existing invoice and preserve all formulas."""
        wb = self._open_for_write()
        ws = wb[SHEET_INVOICES]
        col_map = {h: i + 1 for i, h in enumerate(INVOICE_HEADERS)}
        target_row = None
        for r, row_dict in self._sheet_rows(ws, INVOICE_HEADERS):
            if str(row_dict["Invoice No."]).strip() == invoice_no.strip():
                target_row = r
                break
        if target_row is None:
            raise ValueError(f"Invoice '{invoice_no}' not found.")

        formula_cols = {
            "GST Amount (INR)",
            "Invoice Total Value",
            "Payment Balance",
            "Next Reminder Date",
            "Days Elapsed",
            "Reminder Alert Status",
            "Aging Bucket",
        }
        for key, val in updates.items():
            if key in formula_cols or key not in col_map:
                continue
            c_idx = col_map[key]
            cell = ws.cell(target_row, c_idx)
            if isinstance(val, (dt.date, dt.datetime)):
                cell.value = val.date() if isinstance(val, dt.datetime) else val
                cell.number_format = "YYYY-MM-DD"
            elif isinstance(val, (int, float)):
                cell.value = val
            else:
                cell.value = sanitize_text(val)

        _apply_invoice_formulas(ws, target_row)
        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)

    def add_quotation(self, quotation: Dict[str, Any]) -> str:
        """Append a new quotation row with live Next Follow-up Date formula."""
        wb = self._open_for_write()
        ws = wb[SHEET_QUOTATIONS]
        existing = self._sheet_rows(ws, QUOTATION_HEADERS)
        q_date = parse_date(quotation.get("Quotation Date")) or dt.date.today()
        qtn_no = quotation.get("Quotation No.") or self.next_id(
            "QTN", [str(r["Quotation No."]) for _, r in existing], year=q_date.year
        )
        valid_until = parse_date(quotation.get("Valid Until Date")) or (q_date + dt.timedelta(days=30))
        last_fu = parse_date(quotation.get("Last Follow-up Date")) or q_date
        rem_days = max(1, to_int(quotation.get("Reminder Period (Days)"), 5))

        row_idx = ws.max_row + 1
        if row_idx == 2 and all(ws.cell(2, c).value is None for c in range(1, 5)):
            row_idx = 2

        ws.cell(row_idx, 1, sanitize_text(qtn_no))
        c_qd = ws.cell(row_idx, 2, q_date)
        c_qd.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 3, sanitize_text(quotation["Customer Name"]))
        ws.cell(row_idx, 4, sanitize_text(quotation.get("Project / Scope Summary", "")))
        c_val = ws.cell(row_idx, 5, to_float(quotation.get("Quotation Value (INR)")))
        c_val.number_format = "#,##0.00"
        c_vu = ws.cell(row_idx, 6, valid_until)
        c_vu.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 7, rem_days)
        c_lfu = ws.cell(row_idx, 8, last_fu)
        c_lfu.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 10, sanitize_text(quotation.get("Current Status", "Sent")))
        ws.cell(row_idx, 11, to_int(quotation.get("Follow-up Count"), 0))
        ws.cell(row_idx, 12, sanitize_text(quotation.get("Converted Invoice No.", "")))
        ws.cell(row_idx, 13, sanitize_text(quotation.get("Notes", "")))
        _apply_quotation_formulas(ws, row_idx)

        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)
        return qtn_no

    def update_quotation(self, quotation_no: str, updates: Dict[str, Any]) -> None:
        """Update fields of an existing quotation and preserve Next Follow-up Date formula."""
        wb = self._open_for_write()
        ws = wb[SHEET_QUOTATIONS]
        col_map = {h: i + 1 for i, h in enumerate(QUOTATION_HEADERS)}
        target_row = None
        for r, row_dict in self._sheet_rows(ws, QUOTATION_HEADERS):
            if str(row_dict["Quotation No."]).strip() == quotation_no.strip():
                target_row = r
                break
        if target_row is None:
            raise ValueError(f"Quotation '{quotation_no}' not found.")

        for key, val in updates.items():
            if key == "Next Follow-up Date" or key not in col_map:
                continue
            cell = ws.cell(target_row, col_map[key])
            if isinstance(val, (dt.date, dt.datetime)):
                cell.value = val.date() if isinstance(val, dt.datetime) else val
                cell.number_format = "YYYY-MM-DD"
            elif isinstance(val, (int, float)):
                cell.value = val
            else:
                cell.value = sanitize_text(val)

        _apply_quotation_formulas(ws, target_row)
        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)

    def add_expense(self, expense: Dict[str, Any]) -> str:
        """Append a new company expense row with live Total Expense formula."""
        wb = self._open_for_write()
        ws = wb[SHEET_EXPENSES]
        existing = self._sheet_rows(ws, EXPENSE_HEADERS)
        exp_date = parse_date(expense.get("Expense Date")) or dt.date.today()
        exp_id = expense.get("Expense ID") or self.next_id(
            "EXP", [str(r["Expense ID"]) for _, r in existing], year=exp_date.year
        )
        vgstin = str(expense.get("Vendor GSTIN") or "").strip().upper()
        if not validate_gstin(vgstin):
            raise ValueError(f"Invalid Vendor GSTIN: '{vgstin}'")

        row_idx = ws.max_row + 1
        if row_idx == 2 and all(ws.cell(2, c).value is None for c in range(1, 5)):
            row_idx = 2

        ws.cell(row_idx, 1, sanitize_text(exp_id))
        c_ed = ws.cell(row_idx, 2, exp_date)
        c_ed.number_format = "YYYY-MM-DD"
        ws.cell(row_idx, 3, sanitize_text(expense["Vendor Name"]))
        ws.cell(row_idx, 4, sanitize_text(vgstin))
        ws.cell(row_idx, 5, sanitize_text(expense.get("Expense Category", "Other")))
        ws.cell(row_idx, 6, sanitize_text(expense.get("Description", "")))
        ws.cell(row_idx, 7, sanitize_text(expense.get("Bill / Invoice Ref No.", "")))
        c_b = ws.cell(row_idx, 8, to_float(expense.get("Base Amount (INR)")))
        c_b.number_format = "#,##0.00"
        c_g = ws.cell(row_idx, 9, to_float(expense.get("Input GST (INR)"), 0.0))
        c_g.number_format = "#,##0.00"
        ws.cell(row_idx, 11, sanitize_text(expense.get("Payment Mode", "UPI")))
        ws.cell(row_idx, 12, sanitize_text(expense.get("Claimable for Tax", "Yes")))
        ws.cell(row_idx, 13, sanitize_text(expense.get("Receipt File Path", "")))
        _apply_expense_formulas(ws, row_idx)

        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)
        return exp_id

    def append_logs(self, entries: List[Dict[str, str]]) -> None:
        """Append audit log rows to Followup_Log."""
        if not entries:
            return
        wb = self._open_for_write()
        ws = wb[SHEET_LOG]
        for entry in entries:
            row_idx = ws.max_row + 1
            if row_idx == 2 and all(ws.cell(2, c).value is None for c in range(1, 5)):
                row_idx = 2
            ts = entry.get("Timestamp") or dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ws.cell(row_idx, 1, sanitize_text(ts))
            ws.cell(row_idx, 2, sanitize_text(entry.get("Record Type", "")))
            ws.cell(row_idx, 3, sanitize_text(entry.get("Record No.", "")))
            ws.cell(row_idx, 4, sanitize_text(entry.get("Customer Name", "")))
            ws.cell(row_idx, 5, sanitize_text(entry.get("Action Taken", "")))
            ws.cell(row_idx, 6, sanitize_text(entry.get("Notes", "")))
        self._save_with_retry(wb)

    def refresh_summary(self) -> None:
        """Public method to recalculate and save Monthly_Quarterly_Summary."""
        wb = self._open_for_write()
        self._refresh_summary_sheet(wb)
        self._save_with_retry(wb)

    def _refresh_summary_sheet(self, wb: openpyxl.Workbook) -> None:
        """Rebuild Monthly_Quarterly_Summary from Invoices, Quotations, and Expenses."""
        invoices = [
            self._compute_invoice_derived(raw, r)
            for r, raw in self._sheet_rows(wb[SHEET_INVOICES], INVOICE_HEADERS)
        ]
        quotations = [
            self._compute_quotation_derived(raw, r)
            for r, raw in self._sheet_rows(wb[SHEET_QUOTATIONS], QUOTATION_HEADERS)
        ]
        expenses = [
            self._compute_expense_derived(raw, r)
            for r, raw in self._sheet_rows(wb[SHEET_EXPENSES], EXPENSE_HEADERS)
        ]

        monthly: Dict[str, Dict[str, Any]] = {}

        def _ensure_month(ym: str, d: dt.date) -> Dict[str, Any]:
            if ym not in monthly:
                fy, q = indian_fy_quarter(d)
                monthly[ym] = {
                    "ym": ym,
                    "fy": fy,
                    "quarter": q,
                    "inv_count": 0,
                    "inv_base": 0.0,
                    "inv_total": 0.0,
                    "out_gst": 0.0,
                    "collected": 0.0,
                    "balance": 0.0,
                    "claim_exp": 0.0,
                    "in_gst": 0.0,
                    "qtn_count": 0,
                    "qtn_val": 0.0,
                    "qtn_won": 0,
                }
            return monthly[ym]

        for inv in invoices:
            d = inv["Invoice Generated Date"]
            if not d:
                continue
            m = _ensure_month(d.strftime("%Y-%m"), d)
            m["inv_count"] += 1
            m["inv_base"] += inv["Base Amount (INR)"]
            m["inv_total"] += inv["Invoice Total Value"]
            m["out_gst"] += inv["GST Amount (INR)"]
            m["collected"] += inv["Payment Received"]
            m["balance"] += max(0.0, inv["Payment Balance"])

        for exp in expenses:
            d = exp["Expense Date"]
            if not d:
                continue
            m = _ensure_month(d.strftime("%Y-%m"), d)
            if exp["Claimable for Tax"].lower() == "yes":
                m["claim_exp"] += exp["Base Amount (INR)"]
                m["in_gst"] += exp["Input GST (INR)"]

        for qtn in quotations:
            d = qtn["Quotation Date"]
            if not d:
                continue
            m = _ensure_month(d.strftime("%Y-%m"), d)
            m["qtn_count"] += 1
            m["qtn_val"] += qtn["Quotation Value (INR)"]
            if qtn["Current Status"] == "Won (PO/PR)":
                m["qtn_won"] += 1

        ws = wb[SHEET_SUMMARY]
        ws.delete_rows(1, ws.max_row + 1)
        _style_header_row(ws, SUMMARY_MONTHLY_HEADERS, row_idx=1)

        row_idx = 2
        quarterly: Dict[Tuple[str, str], Dict[str, Any]] = {}

        for ym in sorted(monthly.keys()):
            m = monthly[ym]
            net_surplus = m["inv_base"] - m["claim_exp"]
            conv_rate = (m["qtn_won"] / m["qtn_count"]) if m["qtn_count"] > 0 else 0.0
            vals = [
                m["ym"],
                f"{m['fy']} {m['quarter']}",
                m["inv_count"],
                round(m["inv_total"], 2),
                round(m["out_gst"], 2),
                round(m["collected"], 2),
                round(m["balance"], 2),
                round(m["claim_exp"], 2),
                round(m["in_gst"], 2),
                round(net_surplus, 2),
                m["qtn_count"],
                round(m["qtn_val"], 2),
                m["qtn_won"],
                round(conv_rate, 4),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row_idx, c_idx, val)
                if c_idx in (4, 5, 6, 7, 8, 9, 10, 12):
                    cell.number_format = "#,##0.00"
                elif c_idx == 14:
                    cell.number_format = "0.0%"
            row_idx += 1

            qkey = (m["fy"], m["quarter"])
            if qkey not in quarterly:
                quarterly[qkey] = {
                    "inv_count": 0,
                    "inv_base": 0.0,
                    "inv_total": 0.0,
                    "out_gst": 0.0,
                    "collected": 0.0,
                    "balance": 0.0,
                    "claim_exp": 0.0,
                    "in_gst": 0.0,
                    "qtn_count": 0,
                    "qtn_val": 0.0,
                    "qtn_won": 0,
                }
            qd = quarterly[qkey]
            for k in (
                "inv_count",
                "inv_base",
                "inv_total",
                "out_gst",
                "collected",
                "balance",
                "claim_exp",
                "in_gst",
                "qtn_count",
                "qtn_val",
                "qtn_won",
            ):
                qd[k] += m[k]

        # Quarterly Summary Table
        row_idx += 1
        ws.cell(row_idx, 1, "Quarterly Summary (Indian FY Apr-Mar)").font = _SUBHEADER_FONT
        row_idx += 1
        q_headers = ["Financial Year"] + SUMMARY_MONTHLY_HEADERS[1:]
        _style_header_row(ws, q_headers, row_idx=row_idx)
        row_idx += 1

        for (fy, qtr) in sorted(quarterly.keys()):
            qd = quarterly[(fy, qtr)]
            net_surplus = qd["inv_base"] - qd["claim_exp"]
            conv_rate = (qd["qtn_won"] / qd["qtn_count"]) if qd["qtn_count"] > 0 else 0.0
            vals = [
                fy,
                qtr,
                qd["inv_count"],
                round(qd["inv_total"], 2),
                round(qd["out_gst"], 2),
                round(qd["collected"], 2),
                round(qd["balance"], 2),
                round(qd["claim_exp"], 2),
                round(qd["in_gst"], 2),
                round(net_surplus, 2),
                qd["qtn_count"],
                round(qd["qtn_val"], 2),
                qd["qtn_won"],
                round(conv_rate, 4),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row_idx, c_idx, val)
                if c_idx in (4, 5, 6, 7, 8, 9, 10, 12):
                    cell.number_format = "#,##0.00"
                elif c_idx == 14:
                    cell.number_format = "0.0%"
            row_idx += 1

        _auto_fit_columns(ws)
