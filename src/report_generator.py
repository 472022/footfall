"""
Core report generation logic for the Footfall Report Generator.

Reports generated:
  1. Daily_Footfall_Report.xlsx
  2. Category_and_Shop_wise_Footfall_Report.xlsx
  3. Last_Swipe_Report.xlsx
"""

from __future__ import annotations

import io
import os
import re
from datetime import datetime, date
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side, numbers
)
from openpyxl.utils import get_column_letter
import pandas as pd


# ── colour palette ─────────────────────────────────────────────────────────
CLR_HEADER_BLUE  = "1a3c5e"
CLR_HEADER_LIGHT = "d6e4f0"
CLR_TOTAL_YELLOW = "fff3cd"
CLR_ODD_ROW      = "f7fafc"
CLR_EVEN_ROW     = "edf2f7"
CLR_WHITE        = "FFFFFF"
CLR_GRAND        = "e2e8f0"

_THIN = Side(style="thin", color="a0aec0")
_THIN_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _font(bold=False, color="000000", size=9) -> Font:
    return Font(name="Calibri", bold=bold, color=color, size=size)


def _align(h="center", v="center", wrap=False) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


# ── helpers ────────────────────────────────────────────────────────────────

def _read_utf16_tsv(path: str) -> pd.DataFrame:
    """Read a UTF-16 tab-separated text file disguised as .xls."""
    with open(path, "rb") as f:
        content = f.read()
    text = content.decode("utf-16")
    lines = text.split("\r\n")

    # Find the header line (first non-empty line after the stats header)
    header_idx = 0
    for i, line in enumerate(lines):
        stripped = line.strip()
        if stripped and "\tPer. No.\t" in line:
            header_idx = i
            break
        if stripped and "\tSrNo\t" in line:
            header_idx = i
            break

    df = pd.read_csv(io.StringIO(text), sep="\t", skiprows=header_idx,
                     dtype=str, low_memory=False)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _read_excel(path: str) -> pd.DataFrame:
    """Read xlsx via openpyxl or utf-16 tsv for old .xls files."""
    try:
        with open(path, "rb") as f:
            header = f.read(4)
        if header[:4] == b"\xd0\xcf\x11\xe0":
            raise ValueError("Binary OLE xls — needs libreoffice conversion")
        if header[:2] in (b"\xff\xfe", b"\xfe\xff"):
            return _read_utf16_tsv(path)
        # xlsx or modern format
        return pd.read_excel(path, dtype=str)
    except Exception:
        return _read_utf16_tsv(path)


def _read_any_xls(path: str) -> pd.DataFrame:
    """Read any .xls/.xlsx gracefully, converting binary XLS via subprocess if needed."""
    with open(path, "rb") as f:
        header = f.read(4)

    if header[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return _read_utf16_tsv(path)

    if header[:4] == b"\xd0\xcf\x11\xe0":
        # Binary OLE2 → convert with libreoffice
        import subprocess, tempfile, shutil
        tmp = tempfile.mkdtemp()
        try:
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "xlsx",
                 path, "--outdir", tmp],
                check=True, capture_output=True
            )
            xlsx_name = Path(path).stem + ".xlsx"
            xlsx_path = os.path.join(tmp, xlsx_name)
            wb = openpyxl.load_workbook(xlsx_path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                return pd.DataFrame()
            cols = [str(c) if c is not None else f"col_{i}"
                    for i, c in enumerate(rows[0])]
            return pd.DataFrame(rows[1:], columns=cols)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    # XLSX
    return pd.read_excel(path, dtype=str)


# ── category mapping ───────────────────────────────────────────────────────

def _load_category_mapping(cat_path: str) -> Dict[str, List[str]]:
    """
    Parse category.xlsx into {element_label: [esg_text_values, ...]}

    Expected layout (column A = label, column B = comma-separated ESG texts):
      Blue Collar- Permanent | MTA, MTB
      NAPS & Trainee         | Diploma Apprentice, FTA -12th Pass, ...
      White Collar           | Level 1, 2, 3, 4, 6
    """
    wb = openpyxl.load_workbook(cat_path, data_only=True)
    ws = wb.active
    mapping: Dict[str, List[str]] = {}

    SKIP_LABELS = {"Element", "Total Blue Collar", "Total Footfall",
                   "Contractor", None}

    for row in ws.iter_rows(values_only=True):
        label = row[0]
        esgs_raw = row[1] if len(row) > 1 else None

        if label in SKIP_LABELS:
            continue
        if label is None:
            continue

        label = str(label).strip()
        if not label:
            continue

        if esgs_raw:
            raw = str(esgs_raw)
            # Handle "Level 1, 2, 3, 4, 6" → ["Level 1","Level 2",...]
            if re.search(r"Level \d", raw):
                parts = [p.strip() for p in raw.split(",")]
                expanded = []
                for p in parts:
                    if re.match(r"^Level \d+$", p):
                        expanded.append(p)
                    elif re.match(r"^\d+$", p):
                        expanded.append(f"Level {p}")
                    else:
                        expanded.append(p)
                mapping[label] = expanded
            else:
                mapping[label] = [p.strip() for p in raw.split(",")]
        else:
            mapping[label] = []   # Contractor, Professional FT, etc. — no ESG mapped

    return mapping


def _classify_esg(esg_text: str, mapping: Dict[str, List[str]]) -> str:
    """Return the category label for a given ESG text value."""
    esg_text = str(esg_text).strip()
    for label, esgs in mapping.items():
        if esg_text in esgs:
            return label
    # Fallback: any "Level N" not explicitly mapped → White Collar
    if re.match(r"^Level \d+$", esg_text):
        for label in mapping:
            if "White Collar" in label or "white collar" in label.lower():
                return label
    return "Unclassified"


# ── raw data processing ────────────────────────────────────────────────────

class RawDataProcessor:
    """Loads and pre-processes the main attendance raw data."""

    PRESENT_ATT_TEXTS = {"CERT ATTD (AWAY ON DUTY)", "AWAY ON DUTY"}

    def __init__(self, raw_path: str, cat_path: str):
        self.raw_path = raw_path
        self.cat_path = cat_path
        self.mapping = _load_category_mapping(cat_path)
        self.df: Optional[pd.DataFrame] = None
        self.df_present: Optional[pd.DataFrame] = None

    def load(self) -> None:
        df = _read_any_xls(self.raw_path)

        # Clean up
        df = df.rename(columns=lambda c: str(c).strip())

        # Remove duplicate header rows that sneak in
        if "Per. No." in df.columns:
            df = df[df["Per. No."] != "Per. No."].copy()
        if "ESG Text" in df.columns:
            df = df[df["ESG Text"] != "ESG Text"].copy()
        if "Actual Shift" in df.columns:
            df = df[df["Actual Shift"] != "Actual Shift"].copy()

        df = df.dropna(subset=["Per. No."])

        # Parse date
        if "Date" in df.columns:
            df["_date"] = pd.to_datetime(
                df["Date"].astype(str).str.strip(),
                format="%d.%m.%Y", errors="coerce"
            )

        # Determine presence:
        #   Present if In Time OR Out Time is filled,
        #   OR Att./Abs. text contains 'CERT ATTD'
        in_time  = df.get("In Time",  pd.Series(dtype=str))
        out_time = df.get("Out Time", pd.Series(dtype=str))
        att1     = df.get("Att./Abs.(1st half) Text", pd.Series(dtype=str))
        att2     = df.get("Att./Abs.(2nd half) Text", pd.Series(dtype=str))

        has_in   = in_time.notna()  & (in_time.str.strip()  != "")
        has_out  = out_time.notna() & (out_time.str.strip() != "")
        cert1    = att1.str.contains("CERT ATTD", na=False)
        cert2    = att2.str.contains("CERT ATTD", na=False)

        df["_present"] = has_in | has_out | cert1 | cert2

        # Classify ESG
        esg_col = "ESG Text" if "ESG Text" in df.columns else None
        if esg_col:
            df["_category"] = df[esg_col].fillna("").apply(
                lambda x: _classify_esg(x, self.mapping))

        self.df = df
        self.df_present = df[df["_present"]].copy()

    def get_dates(self) -> List[date]:
        if "_date" in self.df.columns:
            dates = self.df["_date"].dropna().dt.date.unique()
            return sorted(dates)
        return []

    def count_by_date_category(self) -> pd.DataFrame:
        """Returns a pivot: rows=category, cols=date, values=count of present."""
        df = self.df_present.copy()
        if "_date" not in df.columns or "_category" not in df.columns:
            return pd.DataFrame()

        df["_date_str"] = df["_date"].dt.strftime("%-d/%-m/%Y").fillna("")
        # Some systems need %#d on Windows:
        try:
            df["_date_str"] = df["_date"].dt.strftime("%-d/%-m/%Y").fillna("")
        except Exception:
            df["_date_str"] = df["_date"].dt.strftime("%d/%m/%Y").fillna("")

        pivot = df.groupby(["_category", "_date"]).size().unstack(fill_value=0)
        return pivot

    def count_shop_by_date(self) -> pd.DataFrame:
        """PSA Text × date count."""
        df = self.df_present.copy()
        psa_col = "PSA Text" if "PSA Text" in df.columns else None
        if psa_col is None or "_date" not in df.columns:
            return pd.DataFrame()
        pivot = df.groupby([psa_col, "_date"]).size().unstack(fill_value=0)
        return pivot

    def count_esg_by_date(self) -> pd.DataFrame:
        """ESG Text × date count (for the Yasin-style sheet)."""
        df = self.df_present.copy()
        esg_col = "ESG Text" if "ESG Text" in df.columns else None
        if esg_col is None or "_date" not in df.columns:
            return pd.DataFrame()
        pivot = df.groupby([esg_col, "_date"]).size().unstack(fill_value=0)
        return pivot

    def get_raw_present_df(self) -> pd.DataFrame:
        """Return the present records for raw sheet."""
        return self.df_present


# ── Daily Footfall report ─────────────────────────────────────────────────

def _col_letter(n: int) -> str:
    return get_column_letter(n)


def write_daily_footfall(proc: RawDataProcessor, out_path: str) -> None:
    """
    Creates Daily_Footfall_Report.xlsx matching the provided template layout:
      Row 1: DWD
      Row 2: Element | date1 | date2 | …
      Row 3: <day-of-week>
      Row 4: Blue Collar- Permanent
      Row 5: Blue Collar- Temp
      Row 6: NAPS & Trainee
      Row 7: Total Blue Collar  (formula)
      Row 8: Contractor
      Row 9: Professional FT
      Row 10: Technical FT
      Row 11: White Collar
      Row 12: Total Footfall    (formula)
    """
    mapping = proc.mapping
    dates = proc.get_dates()

    # Order of rows as per template
    ROW_LABELS = [
        "Blue Collar- Permanent",
        "Blue Collar- Temp",
        "NAPS & Trainee",
        "Total Blue Collar",     # formula row
        "Contractor",
        "Professional FT",
        "Technical FT",
        "White Collar",
        "Total Footfall",        # formula row
    ]

    FORMULA_ROWS = {
        "Total Blue Collar": (4, 6),   # sum of rows 4 (BC-Perm) and 6 (NAPS)
        "Total Footfall": None,         # SUM of rows 7..11
    }

    # Count present per category per date
    cat_counts: Dict[str, Dict[date, int]] = {}
    for cat_label in ROW_LABELS:
        cat_counts[cat_label] = {}

    for d in dates:
        df_day = proc.df_present[proc.df_present["_date"].dt.date == d]
        for label in ROW_LABELS:
            if label in ("Total Blue Collar", "Total Footfall"):
                continue
            esgs = mapping.get(label, [])
            if esgs:
                cnt = int(df_day["ESG Text"].isin(esgs).sum())
            else:
                cnt = 0
            cat_counts[label][d] = cnt

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    # ── Row 1: Title ──────────────────────────────────────────────────────
    ws.cell(1, 1, "DWD")
    ws.cell(1, 1).font = _font(bold=True, size=11, color=CLR_HEADER_BLUE)

    # ── Row 2: Element | dates ────────────────────────────────────────────
    ws.cell(2, 1, "Element")
    ws.cell(2, 1).font = _font(bold=True, color=CLR_WHITE)
    ws.cell(2, 1).fill = _fill(CLR_HEADER_BLUE)
    ws.cell(2, 1).alignment = _align()

    for i, d in enumerate(dates, start=2):
        cell = ws.cell(2, i)
        cell.value = datetime(d.year, d.month, d.day)
        cell.number_format = "D/M/YYYY"
        cell.font = _font(bold=True, color=CLR_WHITE)
        cell.fill = _fill(CLR_HEADER_BLUE)
        cell.alignment = _align()

    # ── Row 3: Day-of-week ────────────────────────────────────────────────
    DAY_NAMES = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    ws.cell(3, 1, "")
    for i, d in enumerate(dates, start=2):
        day_name = d.strftime("%a")
        cell = ws.cell(3, i)
        cell.value = day_name
        cell.font = _font(bold=True, color=CLR_HEADER_BLUE)
        cell.fill = _fill(CLR_HEADER_LIGHT)
        cell.alignment = _align()

    # ── Data rows 4..12 ───────────────────────────────────────────────────
    LABEL_ROW = {label: idx + 4 for idx, label in enumerate(ROW_LABELS)}

    for label in ROW_LABELS:
        r = LABEL_ROW[label]
        lbl_cell = ws.cell(r, 1)
        lbl_cell.value = label
        lbl_cell.font = _font(bold=label in ("Total Blue Collar", "Total Footfall"))
        lbl_cell.alignment = _align(h="left")
        lbl_cell.border = _THIN_BORDER

        is_total = label in ("Total Blue Collar", "Total Footfall")
        if is_total:
            lbl_cell.fill = _fill(CLR_TOTAL_YELLOW)

        for i, d in enumerate(dates, start=2):
            cell = ws.cell(r, i)
            cell.border = _THIN_BORDER
            cell.alignment = _align()

            if label == "Total Blue Collar":
                # =BC_Perm + NAPS (rows 4 and 6)
                bc_row = LABEL_ROW["Blue Collar- Permanent"]
                naps_row = LABEL_ROW["NAPS & Trainee"]
                col = _col_letter(i)
                cell.value = f"={col}{bc_row}+{col}{naps_row}"
                cell.fill = _fill(CLR_TOTAL_YELLOW)
                cell.font = _font(bold=True)
            elif label == "Total Footfall":
                # =SUM(Total_BC to White_Collar) = rows 7..11
                total_bc_row  = LABEL_ROW["Total Blue Collar"]
                white_col_row = LABEL_ROW["White Collar"]
                col = _col_letter(i)
                cell.value = f"=SUM({col}{total_bc_row}:{col}{white_col_row})"
                cell.fill = _fill(CLR_TOTAL_YELLOW)
                cell.font = _font(bold=True)
            else:
                val = cat_counts[label].get(d, 0)
                cell.value = val if val else None
                row_color = CLR_ODD_ROW if (r % 2 == 0) else CLR_EVEN_ROW
                if not is_total:
                    cell.fill = _fill(row_color)

    # ── Column widths ─────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 28
    for i in range(2, len(dates) + 2):
        ws.column_dimensions[_col_letter(i)].width = 11

    # ── Freeze panes ──────────────────────────────────────────────────────
    ws.freeze_panes = "B4"

    wb.save(out_path)


# ── Category & Shop-wise report ───────────────────────────────────────────

def write_category_shop_report(proc: RawDataProcessor, out_path: str) -> None:
    """
    Creates Category_and_Shop_wise_Footfall_Report.xlsx with three sheets:
      Sheet 1 (Shop-wise)    — PSA Text rows × date columns + Grand Total
      Sheet 2 (Category-wise)— ESG Text rows × date columns + Grand Total
      Sheet 3 (Raw Data)     — Full present records
    """
    wb = openpyxl.Workbook()

    # ── Sheet 1: Shop-wise (like "Arun") ─────────────────────────────────
    ws1 = wb.active
    ws1.title = "Shop-wise"
    _write_pivot_sheet(ws1, proc.count_shop_by_date(),
                       row_label="PSA Text", remarks="Present")

    # ── Sheet 2: Category / ESG (like "Yasin") ───────────────────────────
    ws2 = wb.create_sheet("ESG-wise")
    _write_pivot_sheet(ws2, proc.count_esg_by_date(),
                       row_label="ESG Text", remarks="Present")

    # ── Sheet 3: Raw present data (like "DHCV ...") ───────────────────────
    ws3 = wb.create_sheet("Raw Present Data")
    _write_raw_sheet(ws3, proc)

    wb.save(out_path)


def _write_pivot_sheet(ws, pivot: pd.DataFrame, row_label: str, remarks: str) -> None:
    """Write a pivot table to a worksheet with styling."""
    if pivot.empty:
        ws.cell(1, 1, "No data found.")
        return

    dates = sorted(pivot.columns)
    rows  = sorted(pivot.index)

    # Row 1: Remarks
    ws.cell(1, 1, "Remarks ")
    ws.cell(1, 1).font = _font(bold=True, color=CLR_HEADER_BLUE)
    ws.cell(1, 2, remarks)
    ws.cell(1, 2).font = _font(bold=True, color="2d6a4f")

    # Row 2: blank
    # Row 3: count label + Column Labels
    ws.cell(3, 1, f"Count of {row_label}")
    ws.cell(3, 2, "Column Labels")
    for c in ws[3]:
        c.font = _font(bold=True, color=CLR_HEADER_BLUE)

    # Row 4: headers
    ws.cell(4, 1, "Row Labels")
    ws.cell(4, 1).font = _font(bold=True, color=CLR_WHITE)
    ws.cell(4, 1).fill = _fill(CLR_HEADER_BLUE)
    ws.cell(4, 1).alignment = _align()

    for ci, d in enumerate(dates, start=2):
        cell = ws.cell(4, ci)
        cell.value = d.strftime("%-d.%-m.%Y") if hasattr(d, "strftime") else str(d)
        cell.font = _font(bold=True, color=CLR_WHITE)
        cell.fill = _fill(CLR_HEADER_BLUE)
        cell.alignment = _align()
        cell.border = _THIN_BORDER

    # Grand Total header
    gt_col = len(dates) + 2
    gt_cell = ws.cell(4, gt_col)
    gt_cell.value = "Grand Total"
    gt_cell.font = _font(bold=True, color=CLR_WHITE)
    gt_cell.fill = _fill(CLR_HEADER_BLUE)
    gt_cell.alignment = _align()
    gt_cell.border = _THIN_BORDER

    # Data rows
    for ri, row_key in enumerate(rows, start=5):
        lbl = ws.cell(ri, 1)
        lbl.value = row_key
        lbl.font = _font(bold=False)
        lbl.alignment = _align(h="left")
        lbl.border = _THIN_BORDER
        row_fill = _fill(CLR_ODD_ROW if ri % 2 == 0 else CLR_EVEN_ROW)
        lbl.fill = row_fill

        row_total = 0
        for ci, d in enumerate(dates, start=2):
            val = int(pivot.loc[row_key, d]) if d in pivot.columns else 0
            cell = ws.cell(ri, ci)
            cell.value = val if val else None
            cell.alignment = _align()
            cell.border = _THIN_BORDER
            cell.fill = row_fill
            row_total += val

        gt = ws.cell(ri, gt_col)
        gt.value = row_total
        gt.font = _font(bold=True)
        gt.alignment = _align()
        gt.border = _THIN_BORDER
        gt.fill = _fill(CLR_GRAND)

    # Grand Total row
    grand_row = 5 + len(rows)
    ws.cell(grand_row, 1, "Grand Total").font = _font(bold=True, color=CLR_WHITE)
    ws.cell(grand_row, 1).fill = _fill(CLR_HEADER_BLUE)
    ws.cell(grand_row, 1).alignment = _align()
    ws.cell(grand_row, 1).border = _THIN_BORDER

    overall_total = 0
    for ci, d in enumerate(dates, start=2):
        col_sum = int(pivot[d].sum())
        cell = ws.cell(grand_row, ci)
        cell.value = col_sum
        cell.font = _font(bold=True, color=CLR_WHITE)
        cell.fill = _fill(CLR_HEADER_BLUE)
        cell.alignment = _align()
        cell.border = _THIN_BORDER
        overall_total += col_sum

    gt_final = ws.cell(grand_row, gt_col)
    gt_final.value = overall_total
    gt_final.font = _font(bold=True, color=CLR_WHITE)
    gt_final.fill = _fill(CLR_HEADER_BLUE)
    gt_final.alignment = _align()
    gt_final.border = _THIN_BORDER

    # Column widths
    ws.column_dimensions["A"].width = 26
    for ci in range(2, gt_col + 1):
        ws.column_dimensions[_col_letter(ci)].width = 14


def _write_raw_sheet(ws, proc: RawDataProcessor) -> None:
    """Write the present records (like DHCV sheet)."""
    df = proc.get_raw_present_df()
    if df.empty:
        ws.cell(1, 1, "No data.")
        return

    # Select meaningful columns
    keep_cols = [c for c in [
        "Per. No.", "Name", "Date", "PSA Text", "ESG Text",
        "Cost Centre", "Cost Centre Text",
        "Working Cost Centre", "Working Cost Centre Text",
        "Access control group", "Access control group Tex",
        "Planned Shift", "Actual Shift", "Substitution Shift",
        "In Time", "Out Time",
        "Att./Abs.(1st half) Text", "Att./Abs.(2nd half) Text",
        "TM Status", "ESG Time Quota", "Gender"
    ] if c in df.columns]

    df_out = df[keep_cols].copy()
    df_out.insert(len(df_out.columns), "Remarks", "Present")

    # Header
    for ci, col in enumerate(df_out.columns, start=1):
        cell = ws.cell(1, ci)
        cell.value = col
        cell.font = _font(bold=True, color=CLR_WHITE)
        cell.fill = _fill(CLR_HEADER_BLUE)
        cell.alignment = _align(h="left")
        cell.border = _THIN_BORDER

    # Data
    for ri, (_, row) in enumerate(df_out.iterrows(), start=2):
        row_fill = _fill(CLR_ODD_ROW if ri % 2 == 0 else CLR_EVEN_ROW)
        for ci, val in enumerate(row, start=1):
            cell = ws.cell(ri, ci)
            if pd.isna(val):
                cell.value = None
            else:
                cell.value = str(val).strip() if str(val) != "nan" else None
            cell.font = _font()
            cell.fill = row_fill
            cell.alignment = _align(h="left")
            cell.border = _THIN_BORDER

    # Widths
    for ci, col in enumerate(df_out.columns, start=1):
        max_len = max(len(str(col)), 12)
        ws.column_dimensions[_col_letter(ci)].width = min(max_len + 2, 30)

    ws.freeze_panes = "A2"


# ── Last Swipe report ──────────────────────────────────────────────────────

class LastSwipeProcessor:
    """Processes the Last Swipe raw data."""

    def __init__(self, swipe_path: str, raw_path: Optional[str] = None):
        self.swipe_path = swipe_path
        self.raw_path   = raw_path
        self.df: Optional[pd.DataFrame] = None
        self._pers_esg: Dict[str, str] = {}   # pers_no -> ESG Text (Grade)

    def load(self) -> None:
        with open(self.swipe_path, "rb") as f:
            hdr = f.read(4)

        if hdr[:2] in (b"\xff\xfe", b"\xfe\xff"):
            self.df = self._parse_utf16_swipe()
        else:
            self.df = self._parse_binary_swipe()

        # Build ESG lookup from main raw data
        if self.raw_path and os.path.exists(self.raw_path):
            self._build_esg_lookup()

    def _parse_utf16_swipe(self) -> pd.DataFrame:
        with open(self.swipe_path, "rb") as f:
            content = f.read()
        text = content.decode("utf-16")
        lines = text.split("\r\n")

        # Find header line
        header_idx = 0
        for i, line in enumerate(lines):
            if "SrNo" in line and "Pers.No." in line:
                header_idx = i
                break

        # Parse records, forward-filling PSA/CC
        records = []
        current_psa      = ""
        current_psa_text = ""
        current_cc       = ""

        data_lines = lines[header_idx + 2:]  # skip header+subheader
        for line in data_lines:
            if not line.strip():
                continue
            parts = [p.strip() for p in line.split("\t")]
            if len(parts) < 17:
                continue
            try:
                srno = int(parts[1])
            except (ValueError, IndexError):
                continue

            psa      = parts[2]  if parts[2]  else current_psa
            psa_text = parts[3]  if parts[3]  else current_psa_text
            cc       = parts[4]  if parts[4]  else current_cc
            current_psa, current_psa_text, current_cc = psa, psa_text, cc

            pers_raw   = parts[5] if len(parts) > 5 else ""
            name       = parts[6] if len(parts) > 6 else ""
            esg        = parts[10] if len(parts) > 10 else ""
            desig      = parts[11] if len(parts) > 11 else ""
            absent     = parts[14] if len(parts) > 14 else ""
            lwop_auth  = parts[15] if len(parts) > 15 else ""
            lwop_unauth= parts[16] if len(parts) > 16 else ""
            last_swipe = parts[17] if len(parts) > 17 else ""

            records.append({
                "SrNo"       : srno,
                "PSA"        : psa,
                "PSA Text"   : psa_text,
                "CC"         : cc.lstrip("0") if cc else "",
                "Pers.No."   : pers_raw.lstrip("0"),
                "Name"       : name,
                "_ESG_code"  : esg,
                "_Desig"     : desig,
                "Absent_days": absent,
                "LWOP_Auth"  : lwop_auth,
                "LWOP_Unauth": lwop_unauth,
                "Last Swipe" : last_swipe,
            })

        return pd.DataFrame(records)

    def _parse_binary_swipe(self) -> pd.DataFrame:
        """Fallback for binary XLS."""
        import subprocess, tempfile, shutil
        tmp = tempfile.mkdtemp()
        try:
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "xlsx",
                 self.swipe_path, "--outdir", tmp],
                check=True, capture_output=True
            )
            xlsx_name = Path(self.swipe_path).stem + ".xlsx"
            xlsx_path = os.path.join(tmp, xlsx_name)
            wb = openpyxl.load_workbook(xlsx_path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                return pd.DataFrame()
            cols = [str(c) if c else f"col_{i}" for i, c in enumerate(rows[0])]
            return pd.DataFrame(rows[1:], columns=cols)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def _build_esg_lookup(self) -> None:
        """Build {pers_no: ESG_Text} from main raw data."""
        try:
            df_raw = _read_any_xls(self.raw_path)
            df_raw = df_raw.rename(columns=lambda c: str(c).strip())
            if "Per. No." in df_raw.columns and "ESG Text" in df_raw.columns:
                df_raw = df_raw[df_raw["ESG Text"] != "ESG Text"]
                df_raw["_pers"] = df_raw["Per. No."].astype(str).str.strip().str.lstrip("0")
                lookup = df_raw.drop_duplicates("_pers").set_index("_pers")["ESG Text"]
                self._pers_esg = lookup.to_dict()
        except Exception:
            pass

    def get_grade(self, pers_no: str, esg_code: str, desig: str) -> str:
        """Resolve Grade from available info."""
        pers_no = str(pers_no).strip().lstrip("0")
        if pers_no in self._pers_esg:
            return str(self._pers_esg[pers_no]).strip()
        if desig and desig.strip():
            return desig.strip()
        return esg_code if esg_code else "N/A"


def write_last_swipe_report(proc: LastSwipeProcessor, out_path: str,
                             title_period: str = "") -> None:
    """
    Creates Last_Swipe_Report.xlsx.
    Columns: SrNo | PSA | PSA Text | CC | Pers.No. | Name | Grade | Last Swipe
    """
    df = proc.df
    if df is None or df.empty:
        raise ValueError("No data loaded for Last Swipe report.")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title_period or "Last Swipe Report"

    HEADERS = ["SrNo", "PSA", "PSA Text", "CC", "Pers.No.", "Name", "Grade", "Last Swipe"]

    # ── Header row ────────────────────────────────────────────────────────
    for ci, h in enumerate(HEADERS, start=1):
        cell = ws.cell(1, ci)
        cell.value = h
        cell.font = _font(bold=True, color=CLR_WHITE)
        cell.fill = _fill(CLR_HEADER_BLUE)
        cell.alignment = _align()
        cell.border = _THIN_BORDER

    # ── Data rows ─────────────────────────────────────────────────────────
    for ri, (_, row) in enumerate(df.iterrows(), start=2):
        row_fill = _fill(CLR_ODD_ROW if ri % 2 == 0 else CLR_EVEN_ROW)

        grade = proc.get_grade(
            str(row.get("Pers.No.", "")),
            str(row.get("_ESG_code", "")),
            str(row.get("_Desig", ""))
        )

        # Parse last swipe date
        last_swipe_raw = str(row.get("Last Swipe", "")).strip()
        last_swipe_val: object = last_swipe_raw
        if last_swipe_raw and last_swipe_raw not in ("00.00.0000", "00-00-0000", "", "nan"):
            try:
                last_swipe_val = datetime.strptime(last_swipe_raw, "%d.%m.%Y").date()
            except ValueError:
                pass
        elif last_swipe_raw in ("00.00.0000", "00-00-0000"):
            last_swipe_val = "00-00-0000"

        values = [
            row.get("SrNo", ri - 1),
            row.get("PSA", ""),
            row.get("PSA Text", ""),
            row.get("CC", ""),
            row.get("Pers.No.", ""),
            row.get("Name", ""),
            grade,
            last_swipe_val,
        ]

        for ci, val in enumerate(values, start=1):
            cell = ws.cell(ri, ci)
            if pd.isna(val) if not isinstance(val, (date, datetime, str)) else False:
                cell.value = None
            else:
                cell.value = val if str(val) != "nan" else None
            cell.font = _font()
            cell.fill = row_fill
            cell.alignment = _align(h="left" if ci in (3, 6, 7) else "center")
            cell.border = _THIN_BORDER

            if ci == 8 and isinstance(last_swipe_val, (date, datetime)):
                cell.number_format = "DD-MM-YYYY"

    # ── Column widths ─────────────────────────────────────────────────────
    widths = [7, 8, 20, 12, 12, 26, 22, 14]
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[_col_letter(ci)].width = w

    ws.freeze_panes = "A2"
    wb.save(out_path)


# ── Orchestrator ───────────────────────────────────────────────────────────

class ReportGenerator:
    def __init__(self,
                 raw_path: str,
                 swipe_path: str,
                 cat_path: str,
                 out_dir: str,
                 progress_callback: Optional[Callable] = None,
                 log_callback: Optional[Callable] = None):
        self.raw_path  = raw_path
        self.swipe_path= swipe_path
        self.cat_path  = cat_path
        self.out_dir   = out_dir
        self._prog     = progress_callback or (lambda v, m="": None)
        self._log      = log_callback      or (lambda m: None)

    def _progress(self, val, msg=""):
        self._prog(val, msg)
        if msg:
            self._log(msg)

    def generate_all(self) -> Dict[str, str]:
        results: Dict[str, str] = {}
        os.makedirs(self.out_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        # ── 1. Load raw data ──────────────────────────────────────────────
        self._progress(5, "Loading raw attendance data…")
        proc = RawDataProcessor(self.raw_path, self.cat_path)
        proc.load()

        dates = proc.get_dates()
        if not dates:
            raise ValueError(
                "No valid dates found in the raw data file. "
                "Please check the file format and ensure it contains date records.")

        self._log(f"   Found {len(dates)} date(s): "
                  f"{dates[0].strftime('%d %b')} – {dates[-1].strftime('%d %b %Y')}")
        self._log(f"   Total present records: {len(proc.df_present)}")

        # ── 2. Daily Footfall ─────────────────────────────────────────────
        self._progress(25, "Generating Daily Footfall Report…")
        daily_path = os.path.join(self.out_dir, f"Daily_Footfall_Report_{ts}.xlsx")
        write_daily_footfall(proc, daily_path)
        results["Daily Footfall Report"] = daily_path
        self._log(f"   ✅ Daily Footfall saved: {daily_path}")

        # ── 3. Category & Shop-wise ───────────────────────────────────────
        self._progress(50, "Generating Category & Shop-wise Report…")
        cat_path = os.path.join(self.out_dir, f"Category_Shop_Footfall_Report_{ts}.xlsx")
        write_category_shop_report(proc, cat_path)
        results["Category & Shop-wise Report"] = cat_path
        self._log(f"   ✅ Category/Shop report saved: {cat_path}")

        # ── 4. Last Swipe ─────────────────────────────────────────────────
        self._progress(70, "Loading Last Swipe raw data…")
        swipe_proc = LastSwipeProcessor(self.swipe_path, self.raw_path)
        swipe_proc.load()

        if swipe_proc.df is None or swipe_proc.df.empty:
            raise ValueError("Last Swipe raw data appears to be empty or could not be parsed.")

        self._log(f"   Last Swipe records loaded: {len(swipe_proc.df)}")

        # Detect period from file content for sheet title
        period = self._detect_swipe_period()

        self._progress(85, "Generating Last Swipe Report…")
        swipe_out = os.path.join(self.out_dir, f"Last_Swipe_Report_{ts}.xlsx")
        write_last_swipe_report(swipe_proc, swipe_out, title_period=period)
        results["Last Swipe Report"] = swipe_out
        self._log(f"   ✅ Last Swipe report saved: {swipe_out}")

        self._progress(100, f"✅ All 3 reports generated in: {self.out_dir}")
        return results

    def _detect_swipe_period(self) -> str:
        """Try to extract period from last swipe raw file header."""
        try:
            with open(self.swipe_path, "rb") as f:
                hdr_bytes = f.read(2)
            if hdr_bytes in (b"\xff\xfe", b"\xfe\xff"):
                with open(self.swipe_path, "rb") as f:
                    content = f.read()
                text = content.decode("utf-16")
                lines = text.split("\r\n")
                for line in lines[:5]:
                    m = re.search(r"PERIOD\s+(\d{2}\.\d{2}\.\d{4}\s+TO\s+\d{2}\.\d{2}\.\d{4})", line, re.I)
                    if m:
                        return f"From {m.group(1)}"
        except Exception:
            pass
        return f"Last Swipe Report"
