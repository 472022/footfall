# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Footfall Report Generator is a Python/Tkinter desktop application that processes SAP attendance exports and generates three Excel reports:
- **Daily Footfall Report** – Employee count per category by date
- **Category & Shop-wise Footfall Report** – ESG (category) and PSA (location) breakdowns
- **Last Swipe Report** – Absenteeism tracking with color-coded staleness

## Commands

```bash
# Install dependencies
pip install -r requirements.txt

# Run the application
python app.py
```

No build step, test suite, or linting configuration exists.

## Architecture

There are two parallel implementations:

### Active Implementation (root-level)
- **`app.py`** – Tkinter GUI (`FootfallApp(tk.Tk)`): file pickers, status log, background thread that calls `ReportProcessor.run()`
- **`processor.py`** – All data processing and Excel generation logic (`ReportProcessor` class)

### Refactored Implementation (`/src/`)
- **`main.py`** → **`src/app.py`** – Enhanced GUI with progress bar
- **`src/report_generator.py`** – Alternative `ReportGenerator` class
- **`src/utils.py`** – Config loading, app data directory helpers

The root-level files are the active codebase. The `/src/` folder is a refactoring in progress and may diverge.

## Data Flow

```
SAP Export Files (UTF-16 TSV disguised as .xls)
    raw_data.xls + last_swipe_raw_data.xls + category.xlsx
           ↓
    read_raw_xls() / read_last_swipe_xls() / load_category_mapping()
           ↓
    ReportProcessor.generate_daily_footfall()
    ReportProcessor.generate_category_shop_report()
    ReportProcessor.generate_last_swipe_report()
           ↓
    Three timestamped .xlsx files in user-selected output directory
```

## Key Parsing Details

**SAP Input Files:** UTF-16 TSV files with `.xls` extension — must be read via `codecs.open()` with UTF-16 encoding, not standard Excel parsers.

**Last Swipe parser** handles:
- Multi-level headers and repeated page headers within the file
- Sparse PSA/CC fields that require forward-filling across grouped rows
- Grade derivation from ESG codes (MT-A, MT-B, Level 1–6, Apprentices, Quess, etc.)

**Category mapping shorthand:** `category.xlsx` Col A holds display labels; Col B holds comma-separated ESG text values with expansion support (e.g., `"Level 1, 2, 3"` → `["Level 1", "Level 2", "Level 3"]`).

**Presence detection** (`is_present(row)`) checks multiple fields — Remarks, In Time, Att./Abs. codes — because SAP exports are inconsistent.

## Excel Output Conventions

- Grand Total rows/columns use live Excel `SUM` formulas (not pre-calculated values) so users can modify data.
- Global style constants (`HEADER_FILL`, `SUBHEADER_FILL`, `TOTAL_FILL`, fonts, borders) are defined at module level in `processor.py`.
- Date headers use `d-Mmm` format; daily report includes day-of-week row below dates.
- Last Swipe report color-codes rows: Red (>14 days since last swipe), Yellow (7–14 days), Green (≤7 days); employees with last swipe in the past 2 days are excluded.

## Config Persistence

- Category file path saved to `~/.footfall_app_config.json`
- App data directory: `~/.footfall_app/`
- Output directory defaults to user's Desktop
