# Vanvest Trading Statement Portal

A local web portal to merge new PDF statements into your existing Excel tracker.

---

## What it does

1. **Upload** a new PDF statement + your existing Excel file
2. **Parses** all transactions from the PDF
3. **Deduplicates** — only adds records not already in the Excel (matched by Position ID)
4. **Filters** cancelled orders automatically
5. **Merges & sorts** by Open Time (descending)
6. **Rebuilds** all sheets:
   - Closed Transactions (with Year-Month + Running Balance)
   - Monthly Summary (with all metrics + KPI section)
   - P&L by Symbol
7. **Download** the updated Excel file

---

## Requirements

- Python 3.8 or higher
- Internet connection (first run only, to install packages)

---

## Quick Start

### Mac / Linux

```bash
chmod +x start_mac.sh
./start_mac.sh
```

Then open: **http://localhost:5050**

### Windows

Double-click **start_windows.bat**

Then open: **http://localhost:5050**

---

## First run

The launcher automatically:
- Creates a Python virtual environment (`venv/` folder)
- Installs required packages: `flask`, `openpyxl`, `pdfplumber`

Subsequent runs skip installation and start immediately.

---

## Usage

1. Run the launcher
2. Open http://localhost:5050 in your browser
3. Drag & drop (or click to browse):
   - **Left zone** → New PDF statement from Vanvest
   - **Right zone** → Your existing Excel file (e.g. `statement_v10.xlsx`)
4. Click **Process & Update Statement**
5. Review the results (new records added, stats)
6. Click **Download Updated Excel File**

---

## Output

Each download is a fully formatted Excel with:
- **Summary** tab — month-by-month breakdown with KPIs
- **Closed Transactions** tab — all trades sorted newest first
- **P&L by Symbol** tab — aggregated by instrument

---

## Portability

The `venv/` folder is created locally inside the project directory.
To move to another machine: copy the entire `trading_portal/` folder.
The launcher will recreate the `venv/` on first run.

---

## Folder structure

```
trading_portal/
├── app.py              ← Main application
├── requirements.txt    ← Python dependencies
├── start_mac.sh        ← Mac/Linux launcher
├── start_windows.bat   ← Windows launcher
├── README.md           ← This file
├── templates/
│   └── index.html      ← Web UI
├── uploads/            ← Temporary upload storage (auto-cleaned)
└── outputs/            ← Generated Excel files (auto-saved here)
```
