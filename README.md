# Excel Report Generator ✅

Objective: Generate Excel summaries from CSV inputs using pandas, openpyxl, matplotlib, and a Tkinter GUI.

## Features

- Load CSV and compute Revenue when Units and Price are present
- Create pivot tables (sum of Revenue by Region/Product)
- Generate charts and save screenshots
- Export styled Excel reports via `openpyxl`
- Simple Tkinter GUI with file upload and save dialogs

## Setup (Windows PowerShell) ⚙️

1. Create and activate venv:

```powershell
# from repo root
python -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

2. Run sample generation:

```powershell
python sample_run.py
```

3. Run GUI:

```powershell
python src/gui.py
```

## CLI usage

```powershell
python src/generator.py -i data/sales.csv -o outputs/sales_report.xlsx
```

## Deliverables

- `outputs/` will contain the generated Excel file
- `screenshots/` will contain chart images
- `data/` contains sample CSVs

## Notes

- `Tkinter` is in the Python standard library on most platforms (Windows includes it by default).
- The `scripts/setup_venv.ps1` file automates venv creation & install for Windows PowerShell.
