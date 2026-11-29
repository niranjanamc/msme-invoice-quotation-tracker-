# MSME Business & Tax Tracker

**Developed by Niranjana Murthy C**

A lightweight, local-first, cross-platform (macOS & Windows) desktop application for Indian startups and MSMEs to track **Quotations**, **Invoices** (with per-record configurable reminder periods), **Company Expenses**, **Customer Master Records**, and **CA-ready Income Tax / GST & Quotation Pipeline Reports** using a single user-editable Excel workbook (`.xlsx`) as the master record.

## Key Features

- **Custom Business Profile**: Configure each customer's **Company / Business Name**, **Address**, **Phone**, **Email**, and **GSTIN** under **Business & Settings** (appears in the app header and exported CA/Quotation reports).
- **About / Credits**: Accessible directly from the **About / Credits** button in the main window.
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

## Distributing to Customers (Self-Contained Installers)

All Python and Qt6 dependencies (`PySide6`, `openpyxl`, `fpdf2`, `platformdirs`, `winotify`) are bundled inside the packaged builds—customers do **not** need Python installed.

### macOS (Apple Silicon / MacBook)
- **Package**: `dist/MSME_Business_Tracker_macOS.zip` (extracts `MSME Business Tracker.app`; drag into `/Applications`). Running `./packaging/build_macos.sh` in a local macOS terminal also produces `dist/MSME_Business_Tracker_macOS.dmg`.
- **First-time open (unsigned pilot build)**: Right-click `MSME Business Tracker.app` → **Open** → **Open** (or run `xattr -cr "/Applications/MSME Business Tracker.app"`).

### Windows (Windows 10 / 11)
- **Automated Build via GitHub Actions**: Push `main` to GitHub and download the **MSME-Business-Tracker-Windows-Installer** artifact from the **Actions** tab (contains both portable `MSMEBusinessTracker.exe` and the setup wizard `MSME_Business_Tracker_Windows_Setup.exe`).
- **Local Windows Build**: Run `.\packaging\build_windows.ps1` on any Windows 10/11 PC.
- **First-time open (unsigned pilot build)**: Click **More info** → **Run anyway** if Windows SmartScreen prompts.

## Developer Setup & Tests

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\Activate.ps1
pip install -r requirements.txt
pytest -v
python -m app.main
```
