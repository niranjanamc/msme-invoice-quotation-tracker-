# MSME Business & Tax Tracker

A lightweight, local-first, cross-platform (macOS & Windows) desktop application for Indian startups and MSMEs to track **Quotations**, **Invoices** (with per-record configurable reminder periods), **Company Expenses**, **Customer Master Records**, and **CA-ready Income Tax / GST & Quotation Pipeline Reports** using a single user-editable Excel workbook (`.xlsx`) as the master record.

## Key Features

- **Single Master Excel Workbook** (`~/Documents/MSME_Master_Tracker.xlsx` by default) with 6 structured sheets:
  1. `Invoices` (GST %, Output GST, TDS Deducted, Payment Balance, per-invoice `Reminder Period (Days)`, `Next Reminder Date`, `Reminder Alert Status`, `Aging Bucket`)
  2. `Quotations` (per-quotation `Reminder Period (Days)`, `Next Follow-up Date`, status tracking, `Converted Invoice No.`)
  3. `Expenses` (10 standard accounting categories, Vendor GSTIN, Input GST for ITC, `Claimable for Tax`, optional receipt path)
  4. `Customers` (zero re-entry registry with default invoice & quote cadences and live `SUMIF` totals)
  5. `Monthly_Quarterly_Summary` (auto-refreshed monthly & Indian FY `Apr–Mar` quarterly totals)
  6. `Followup_Log` (audit trail of morning alerts, calls, emails, snoozes, payments, and conversions)
- **Zero Background Daemon**: Uses OS-native schedulers (`launchd` on macOS, Windows Task Scheduler via `schtasks` on Windows) to run `--morning-check` once daily and exit immediately.
- **Dual Duration-Selectable Reports** (Monthly, Indian FY Quarterly `Q1–Q4`, or Custom Date Range):
  - **Report 1 — CA / Income Tax & GST Financial Report**: Sales Invoices + Claimable Expenses + Net Profit/Surplus + Net GST Payable, exported to 3-tab `.xlsx`, Printable `.html`, and `.pdf`.
  - **Report 2 — Quotation Pipeline & Conversion Report**: Volume, status breakdown, win rate %, and pending follow-ups, exported to `.xlsx`, `.html`, and `.pdf`.

## Setup & Usage (macOS & Windows)

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### Launch Desktop GUI
```bash
python -m app.main
```

### Run Headless Morning Check
```bash
python -m app.main --morning-check
```

### Install / Remove Daily OS Morning Schedule
```bash
python -m app.main --install-schedule 09:00
python -m app.main --uninstall-schedule
```

### Run Tests
```bash
pytest -v
```

## Packaging

- **macOS (`.app`)**: `./packaging/build_macos.sh`
- **Windows (`.exe`)**: `.\packaging\build_windows.ps1`
