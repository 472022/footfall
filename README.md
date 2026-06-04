# Footfall Report Generator

A Python desktop application (Tkinter) to automatically generate:
1. **Daily Footfall Report** (Excel)
2. **Category-wise & Shop-wise Footfall Report** (Excel)
3. **Last Swipe Final Report** (Excel)

---

## Requirements

- Python 3.8 or higher
- `pandas`
- `openpyxl`
- `tkinter` (bundled with Python on Windows/Mac)

---

## Installation & Setup

### Step 1: Install Python
Download from https://www.python.org/downloads/ (Python 3.8+)
On Windows, check **"Add Python to PATH"** during installation.

### Step 2: Install dependencies

Open Terminal / Command Prompt in the project folder and run:
```
pip install -r requirements.txt
```

### Step 3: Run the application
```
python app.py
```

---

## How to Use

### First-time Setup
1. Click **Browse / Update** next to "Category Mapping File" and select your `catagory.xlsx`.
   - Stored locally — will auto-load every time you open the app.
   - Update it anytime by clicking **Browse / Update** again.

### Generating Reports
1. **Browse** → Raw Data Excel (your `raw_data.xls` SAP export)
2. **Browse** → Last Swipe Raw Data (your `last_swipe_raw_data.xls`)
3. **Browse** → Output Directory (where reports will be saved; defaults to Desktop)
4. Click **⚡ Generate All Reports**
5. Three Excel files are created instantly:
   - `Daily_Footfall_Report_YYYYMMDD_HHMMSS.xlsx`
   - `Category_Shop_Footfall_Report_YYYYMMDD_HHMMSS.xlsx`
   - `Last_Swipe_Report_YYYYMMDD_HHMMSS.xlsx`

---

## Input File Formats

| File | Format | Key Columns |
|---|---|---|
| `raw_data.xls` | SAP UTF-16 TSV export | Per. No., Date, PSA Text, ESG Text, In Time, Out Time |
| `last_swipe_raw_data.xls` | SAP ZRTM0074 UTF-16 TSV | SrNo, PSA, Pers.No., Name, ESG, Last Swipe |
| `catagory.xlsx` | Standard XLSX | Element, ESG values (comma-separated) |

---

## Output Report Formats

### Daily Footfall Report
- Rows = Employee categories; Columns = Dates
- Sub-total rows (Total Blue Collar, Total Footfall) use Excel SUM formulas
- Weekends highlighted

### Category & Shop-wise Report
- Sheet 1: Category-wise (ESG Text × Dates)
- Sheet 2: Shop-wise (PSA Text × Dates)
- Sheet 3: Raw present-employee data
- Grand Total row/column with live formulas

### Last Swipe Report
- Employees sorted by last swipe (oldest first)
- Color coded: Red >14 days, Yellow 7-14 days, Green ≤7 days

---

## Troubleshooting

| Error | Solution |
|---|---|
| ModuleNotFoundError | Run `pip install -r requirements.txt` |
| Could not find header row | Verify correct SAP UTF-16 file was selected |
| No records generated | Check date range and file format |
| Category file missing | Re-upload via Browse/Update button |
