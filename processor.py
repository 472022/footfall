"""
Report Processor - Core logic for generating all footfall reports
"""

import codecs
import re
from io import StringIO
from pathlib import Path
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter


# ─── Helpers ────────────────────────────────────────────────────────────────

_OLE2_MAGIC = b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1'

def _is_binary_xls(path: str) -> bool:
    """Return True if the file is a genuine OLE2/BIFF binary Excel file."""
    with open(path, 'rb') as f:
        return f.read(8) == _OLE2_MAGIC


def _open_sap_file(path: str) -> str:
    """Read a SAP TSV export, trying UTF-16 variants then UTF-8."""
    for enc in ("utf-16", "utf-16-le", "utf-16-be", "utf-8"):
        try:
            with codecs.open(path, "r", encoding=enc, errors="replace") as f:
                return f.read()
        except (UnicodeError, UnicodeDecodeError):
            continue
    raise ValueError(f"Could not decode {path} with any supported encoding.")


def _find_header_row_excel(path: str, candidates: tuple) -> int:
    """Scan a binary .xls for the first row containing any candidate column name."""
    raw = pd.read_excel(path, header=None, dtype=str, engine='xlrd')
    for i, row in raw.iterrows():
        if any(str(v).strip() in candidates for v in row if pd.notna(v)):
            return i
    raise ValueError(
        f"Could not find header row in {path}. "
        f"First rows:\n{raw.head(5).to_string()}"
    )


def read_raw_xls(path: str) -> pd.DataFrame:
    """Read SAP attendance export — handles both binary .xls and UTF-16 TSV."""
    _HEADER_CANDIDATES = ("Per. No.", "Pers.No.", "Personnel No.", "Perno", "Employee")

    if _is_binary_xls(path):
        header_idx = _find_header_row_excel(path, _HEADER_CANDIDATES)
        df = pd.read_excel(path, header=header_idx, dtype=str, engine='xlrd')
    else:
        content = _open_sap_file(path)
        lines = content.split("\n")
        header_idx = None
        for i, line in enumerate(lines):
            if any(candidate in line for candidate in _HEADER_CANDIDATES):
                header_idx = i
                break
        if header_idx is None:
            preview = "\n".join(repr(l) for l in lines[:20])
            raise ValueError(
                f"Could not find header row in raw data file. First 20 lines:\n{preview}"
            )
        df = pd.read_csv(StringIO(content), sep="\t", skiprows=header_idx)

    # Normalise column names (strip whitespace)
    df.columns = df.columns.str.strip()
    # Drop unnamed leading column if present
    df = df.loc[:, ~df.columns.str.startswith("Unnamed: 0")]
    # Resolve the actual personnel number column name
    perno_col = next((c for c in df.columns if c in _HEADER_CANDIDATES), None)
    if perno_col is None:
        raise ValueError(f"Personnel number column not found. Columns: {list(df.columns)}")
    if perno_col != "Per. No.":
        df = df.rename(columns={perno_col: "Per. No."})
    # Keep only rows with a valid Per. No.
    df = df.dropna(subset=["Per. No."])
    df["Per. No."] = df["Per. No."].astype(str).str.strip()
    df = df[df["Per. No."].str.match(r"^\d{7,10}$")]
    # Parse date
    df["Date"] = pd.to_datetime(df["Date"], format="%d.%m.%Y", errors="coerce")
    df = df.dropna(subset=["Date"])
    return df


def read_last_swipe_xls(path: str) -> pd.DataFrame:
    """
    Parse the last-swipe high-absentism report (SAP ZRTM0074, UTF-16 TSV).

    Key challenges handled here:
    - The report repeats page headers mid-file (lines containing 'SrNo  PSA  PSA Text ...')
      These must be stripped before parsing.
    - PSA and PSA Text only appear on the FIRST record of each PSA group; blank otherwise.
    - CC only appears on the FIRST record of each CC sub-group; blank otherwise.
    - Both must be forward-filled correctly (PSA fills across the whole group;
      CC fills until the next non-blank CC, but resets when PSA changes).
    """
    raw_lines = _open_sap_file(path).splitlines(keepends=True)

    # ── Step 1: parse line by line, skip page headers and blank lines ──────
    # Columns in the file (0-based after stripping leading empty col):
    # 0=SrNo, 1=PSA, 2=PSA Text, 3=CC, 4=Pers.No., 5=Name, 6=Job, 7=Position,
    # 8=EG, 9=ESG, 10=Desig, 11=DOB, 12=Age, 13=Absent_days, 14=LWOP_Auth,
    # 15=LWOP_Unauth, 16=Last_Swipe

    records = []
    for raw in raw_lines:
        line = raw.rstrip("\r\n")
        cols = line.split("\t")
        # Strip the leading empty column the file always has
        if cols and cols[0] == "":
            cols = cols[1:]
        if not cols or not any(c.strip() for c in cols):
            continue  # blank line

        srno = cols[0].strip() if len(cols) > 0 else ""
        # Skip header/footer/page-repeat lines: SrNo is not a digit
        if not srno or not srno.isdigit():
            continue

        def g(i):
            return cols[i].strip() if len(cols) > i else ""

        records.append({
            "SrNo":       int(srno),
            "PSA":        g(1),
            "PSA Text":   g(2),
            "CC":         g(3),
            "Pers.No.":   g(4),
            "Name":       g(5),
            "ESG":        g(9),
            "Last_Swipe": g(16),
        })

    df = pd.DataFrame(records)

    # ── Step 2: forward-fill PSA and PSA Text across all rows ─────────────
    # PSA appears only on the first record of each PSA block; rest are blank.
    df["PSA"]      = df["PSA"].replace("", pd.NA).ffill()
    df["PSA Text"] = df["PSA Text"].replace("", pd.NA).ffill()

    # ── Step 3: forward-fill CC within the same PSA group ─────────────────
    # CC appears on the first record of each CC sub-group; blank for rest.
    # groupby+transform preserves original index and all columns.
    df["CC"] = df["CC"].replace("", pd.NA)
    df["CC"] = df.groupby("PSA", sort=False)["CC"].transform(lambda s: s.ffill())
    df["CC"] = df["CC"].fillna("")  # any remaining blanks stay empty string

    # ── Step 4: keep only valid employee rows ─────────────────────────────
    df["Pers.No."] = df["Pers.No."].astype(str).str.strip()
    df = df[df["Pers.No."].str.match(r"^\d{5,10}$")].copy()

    # ── Step 5: parse Last Swipe date ─────────────────────────────────────
    df["Last_Swipe"] = pd.to_datetime(df["Last_Swipe"], dayfirst=True, errors="coerce")

    # ── Step 6: derive Grade from ESG code ────────────────────────────────
    esg_grade_map = {
        "52": "MT-B", "51": "MT-A",
        "33": "Level 3", "42": "Level 4", "43": "Level 4",
        "44": "Level 5", "45": "Level 6",
        "53": "Technical Apprentice", "54": "Trade/ITI Apprentice",
        "55": "Diploma Apprentice", "56": "LE Trainees",
        "97": "Quess", "98": "Quess", "96": "Quess",
        "TD": "FTA -12th Pass", "TU": "ITI ATS", "TB": "Trainee",
        "TP": "Trainee-P",
    }
    df["Grade"] = df["ESG"].astype(str).str.strip().map(esg_grade_map).fillna(df["ESG"].astype(str))

    return df.reset_index(drop=True)


def load_category_mapping(path: str) -> dict:
    """
    Load category mapping from Category Excel.
    Returns dict: { category_name: [list_of_ESG_Text_values] }

    Handles shorthand notation in the mapping file:
    - "MTA, MTB"  → ["MT-A", "MT-B"]   (add hyphen)
    - "Level 1, 2, 3, 4, 6" → ["Level 1", "Level 2", "Level 3", "Level 4", "Level 6"]
    """
    from openpyxl import load_workbook as _load
    wb_cat = _load(path)
    ws = wb_cat.active
    mapping = {}
    for row in ws.iter_rows(min_row=1, values_only=True):
        if not row[0] or row[0] == "Element":
            continue
        cat = str(row[0]).strip()
        if not row[1]:
            mapping[cat] = []
            continue

        raw_vals = str(row[1]).split(",")
        expanded = []
        for raw in raw_vals:
            v = raw.strip()
            if not v:
                continue

            # "MTA" → "MT-A", "MTB" → "MT-B"
            if v.upper() in ("MTA", "MT-A"):
                expanded.append("MT-A")
            elif v.upper() in ("MTB", "MT-B"):
                expanded.append("MT-B")
            # "Level N" where N is a plain number → full "Level N" string
            elif v.isdigit():
                # This handles "Level 1, 2, 3, 4, 6" — the first token is "Level 1"
                # and subsequent tokens are plain digits that continue the Level series
                # Find if the previous entries were "Level X" pattern
                if expanded and expanded[-1].startswith("Level "):
                    expanded.append("Level " + v)
                else:
                    expanded.append(v)
            else:
                expanded.append(v)

        mapping[cat] = expanded
    return mapping


def is_present(row):
    """A person is 'Present' if Remarks is 'Present' or they have an In Time."""
    remarks = str(row.get("Remarks ", "")).strip().lower()
    in_time = row.get("In Time", None)
    # Also check attendance abs columns
    att1 = str(row.get("Att./Abs.(1st half)", "")).strip()
    att2 = str(row.get("Att./Abs.(2nd half)", "")).strip()
    if remarks == "present":
        return True
    if pd.notna(in_time) and str(in_time).strip() not in ("", "nan"):
        return True
    if att1 in ("W0", "V0", "A", "P") or att2 in ("W0", "V0", "A", "P"):
        return True
    return False


# ─── Style helpers ──────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", start_color="1E3A5F", end_color="1E3A5F")
SUBHEADER_FILL = PatternFill("solid", start_color="D6E4F0", end_color="D6E4F0")
TOTAL_FILL = PatternFill("solid", start_color="FFF9C4", end_color="FFF9C4")
GRAND_TOTAL_FILL = PatternFill("solid", start_color="C8E6C9", end_color="C8E6C9")

HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name="Arial", size=9)
BOLD_FONT = Font(name="Arial", bold=True, size=9)
LABEL_FONT = Font(name="Arial", bold=True, size=9, color="1E3A5F")

THIN = Side(style="thin", color="AAAAAA")
MEDIUM = Side(style="medium", color="444444")
THIN_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MEDIUM_BORDER = Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=MEDIUM)

CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")


def style_header_cell(cell, text=None):
    if text is not None:
        cell.value = text
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = CENTER
    cell.border = THIN_BORDER


def style_total_cell(cell, value=None):
    if value is not None:
        cell.value = value
    cell.font = BOLD_FONT
    cell.fill = TOTAL_FILL
    cell.alignment = CENTER
    cell.border = THIN_BORDER


def style_body_cell(cell, value=None, align=CENTER):
    if value is not None:
        cell.value = value
    cell.font = BODY_FONT
    cell.alignment = align
    cell.border = THIN_BORDER


# ─── Main Processor ─────────────────────────────────────────────────────────

class ReportProcessor:
    def __init__(self, raw_data_path, last_swipe_path, category_path, output_dir, log_fn=print):
        self.raw_data_path = raw_data_path
        self.last_swipe_path = last_swipe_path
        self.category_path = category_path
        self.output_dir = Path(output_dir)
        self.log = log_fn

    def run(self):
        self.output_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        # 1. Load category mapping
        self.log("Loading category mapping...", "info")
        self.cat_map = load_category_mapping(self.category_path)
        self.log(f"  Categories: {list(self.cat_map.keys())}", "info")

        # 2. Load raw data
        self.log("Reading raw attendance data...", "info")
        self.df = read_raw_xls(self.raw_data_path)
        self.log(f"  Records loaded: {len(self.df)}", "info")

        # Determine date range from data
        self.dates = sorted(self.df["Date"].dropna().unique())
        self.log(f"  Date range: {self.dates[0].strftime('%d-%b-%Y')} to {self.dates[-1].strftime('%d-%b-%Y')}", "info")

        # 3. Generate Daily Footfall Report
        self.log("Generating Daily Footfall Report...", "info")
        daily_path = self.output_dir / f"Daily_Footfall_Report_{ts}.xlsx"
        self.generate_daily_footfall(daily_path)
        self.log(f"  ✓ Saved: {daily_path.name}", "success")

        # 4. Generate Category & Shop-wise Report
        self.log("Generating Category & Shop-wise Footfall Report...", "info")
        catshop_path = self.output_dir / f"Category_Shop_Footfall_Report_{ts}.xlsx"
        self.generate_category_shop_report(catshop_path)
        self.log(f"  ✓ Saved: {catshop_path.name}", "success")

        # 5. Generate Last Swipe Report
        self.log("Reading Last Swipe raw data...", "info")
        ls_df = read_last_swipe_xls(self.last_swipe_path)
        self.log(f"  Records: {len(ls_df)}", "info")
        ls_path = self.output_dir / f"Last_Swipe_Report_{ts}.xlsx"
        self.log("Generating Last Swipe Final Report...", "info")
        self.generate_last_swipe_report(ls_df, ls_path)
        self.log(f"  ✓ Saved: {ls_path.name}", "success")

        self.log(f"\n🎉 All 3 reports generated successfully in: {self.output_dir}", "success")

    # ── Daily Footfall ────────────────────────────────────────────────────────

    def generate_daily_footfall(self, out_path):
        """
        Generates the Daily Footfall report exactly matching the original format:
        - Row 1: 'DWD' with yellow fill
        - Row 2: 'Element' + dates formatted as d-Mmm (e.g. 1-Feb), bold, centered, no fill
        - Row 3: Day-of-week names, bold, no fill
        - Rows 4+: Category data rows — label bold, data centered, no fill
        - Total Blue Collar row: gray fill C0C0C0, formula =Bx+By (sum of two sub-rows)
        - Total Footfall row: cyan fill CCFFFF, formula =SUM(...)
        - Column A width ~20, date columns narrow ~4
        """
        df = self.df.copy()
        df["_present"] = df.apply(is_present, axis=1)

        # Map ESG Text -> category
        esg_to_cat = {}
        for cat, esg_list in self.cat_map.items():
            for esg in esg_list:
                esg_to_cat[esg.strip()] = cat
        df["_category"] = df["ESG Text"].astype(str).str.strip().map(esg_to_cat)

        dates = self.dates
        present_df = df[df["_present"] & df["_category"].notna()]

        pivot = present_df.pivot_table(
            index="_category",
            columns="Date",
            values="Per. No.",
            aggfunc="count",
            fill_value=0,
        )

        ordered_cats = list(self.cat_map.keys())

        # ── Styles matching the original exactly ──────────────────────────────
        # Fills
        fill_dwd    = PatternFill("solid", fgColor="FFFFCC")   # Row 1: yellow
        fill_total_bc = PatternFill("solid", fgColor="C0C0C0") # Total Blue Collar: gray
        fill_total_ff = PatternFill("solid", fgColor="CCFFFF") # Total Footfall: cyan

        # Fonts
        font_bold   = Font(name="Calibri", bold=True, size=11)
        font_normal = Font(name="Calibri", size=11)

        # Alignments
        align_center = Alignment(horizontal="center", vertical="center")
        align_left   = Alignment(horizontal="left",   vertical="center")

        # ── Build workbook ────────────────────────────────────────────────────
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        n_dates = len(dates)

        # ── Row 1: "DWD" ──────────────────────────────────────────────────────
        ws.cell(row=1, column=1, value="DWD").fill = fill_dwd
        ws.cell(row=1, column=1).font = font_bold
        ws.row_dimensions[1].height = 14.5

        # ── Row 2: "Element" + date headers ──────────────────────────────────
        ws.row_dimensions[2].height = 35.5
        c = ws.cell(row=2, column=1, value="Element")
        c.font = font_bold
        c.alignment = align_center

        for col_idx, date in enumerate(dates, start=2):
            c = ws.cell(row=2, column=col_idx, value=date.to_pydatetime())
            c.number_format = '[$-409]d\\-mmm'
            c.font = font_bold
            c.alignment = align_center

        # ── Row 3: day-of-week ────────────────────────────────────────────────
        ws.row_dimensions[3].height = 14.5
        dow_names = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        for col_idx, date in enumerate(dates, start=2):
            dow = date.to_pydatetime().weekday()  # 0=Mon … 6=Sun
            c = ws.cell(row=3, column=col_idx, value=dow_names[dow])
            c.font = font_bold

        # ── Rows 4+: Category data ────────────────────────────────────────────
        # We need to track the actual Excel row numbers so we can build the
        # correct cell-reference formulas (e.g. =B6+B4, =SUM(B7:B11))
        cat_row = {}   # category name -> excel row number
        row_num = 4

        for cat in ordered_cats:
            cat_row[cat] = row_num

            is_total_bc = (cat == "Total Blue Collar")
            is_total_ff = (cat == "Total Footfall")
            is_total    = is_total_bc or is_total_ff

            ws.row_dimensions[row_num].height = 14.5

            # Label cell (column A)
            lc = ws.cell(row=row_num, column=1, value=cat)
            lc.font = font_bold
            lc.alignment = align_left
            if is_total_bc:
                lc.fill = fill_total_bc
            elif is_total_ff:
                lc.fill = fill_total_ff

            # Data cells (one per date)
            for col_idx, date in enumerate(dates, start=2):
                dc = ws.cell(row=row_num, column=col_idx)
                dc.alignment = align_center
                dc.font = font_normal

                if is_total_bc:
                    # Formula mirrors original: =Bcol_perm + Bcol_naps
                    # i.e. the two non-total rows that precede it in the Blue Collar block
                    col_letter = get_column_letter(col_idx)
                    perm_row = cat_row.get("Blue Collar- Permanent", row_num - 2)
                    naps_row = cat_row.get("NAPS & Trainee",         row_num - 1)
                    dc.value = f"={col_letter}{naps_row}+{col_letter}{perm_row}"
                    dc.fill  = fill_total_bc

                elif is_total_ff:
                    # Formula mirrors original: =SUM(col, total_bc_row : last_row_before_total_ff)
                    col_letter = get_column_letter(col_idx)
                    total_bc_row = cat_row.get("Total Blue Collar", row_num - 5)
                    dc.value = f"=SUM({col_letter}{total_bc_row}:{col_letter}{row_num - 1})"
                    dc.fill  = fill_total_ff

                else:
                    # Plain data – count of present employees for this category on this date
                    val = 0
                    if cat in pivot.index and date in pivot.columns:
                        val = int(pivot.loc[cat, date])
                    # Categories with no ESG mapping (e.g. Professional FT, Technical FT, Contractor)
                    # show 0 in original; categories with mappings but no data show None (blank)
                    has_mapping = bool(self.cat_map.get(cat))
                    if has_mapping:
                        dc.value = val if val > 0 else None
                    else:
                        dc.value = 0  # write 0 to match original format

            row_num += 1

        # ── Row 15: helper CHOOSE formula (present in original) ───────────────
        ws.cell(row=15, column=1,
                value='=CHOOSE(WEEKDAY(B2),"Sun","Mon","Tue","Wed","Thu","Fri","Sat")')
        ws.row_dimensions[14].height = 14.5
        ws.row_dimensions[15].height = 14.5

        # ── Column widths (matching original) ─────────────────────────────────
        ws.column_dimensions["A"].width = 20.35
        # Date columns: narrow (~4 chars wide), alternating slightly like original
        narrow_widths = [3.9, 4.72, 3.9, 4.72, 3.99, 3.81]
        for col_idx in range(2, n_dates + 2):
            w = narrow_widths[(col_idx - 2) % len(narrow_widths)]
            ws.column_dimensions[get_column_letter(col_idx)].width = w

        wb.save(out_path)

    # ── Category & Shop-wise ──────────────────────────────────────────────────

    def generate_category_shop_report(self, out_path):
        """
        Generates a workbook with:
          Sheet1: Category-wise footfall (ESG Text categories per date)
          Sheet2: Shop-wise footfall (PSA Text per date)
          Sheet3: Raw filtered data
        """
        df = self.df.copy()
        df["_present"] = df.apply(is_present, axis=1)
        present_df = df[df["_present"]]
        dates = self.dates
        date_cols = [d.strftime("%d.%m.%Y") for d in dates]

        wb = Workbook()

        # ── Sheet 1: Category-wise (ESG Text) ──────────────────────────────
        ws1 = wb.active
        ws1.title = "Category-wise Footfall"
        self._write_pivot_sheet(
            ws1,
            present_df,
            group_col="ESG Text",
            dates=dates,
            title="Category-wise Footfall",
            row_label="ESG Category",
        )

        # ── Sheet 2: Shop-wise (PSA Text) ──────────────────────────────────
        ws2 = wb.create_sheet("Shop-wise Footfall")
        self._write_pivot_sheet(
            ws2,
            present_df,
            group_col="PSA Text",
            dates=dates,
            title="Shop-wise Footfall",
            row_label="Shop (PSA)",
        )

        # ── Sheet 3: Raw Filtered Data ──────────────────────────────────────
        ws3 = wb.create_sheet("Raw Data")
        raw_cols = [
            "Per. No.", "Name", "Date", "PSA Text", "ESG Text",
            "Cost Centre", "Cost Centre Text",
            "Planned Shift", "Actual Shift",
            "In Time", "Out Time",
        ]
        avail = [c for c in raw_cols if c in present_df.columns]
        raw_out = present_df[avail].copy()
        raw_out["Date"] = raw_out["Date"].dt.strftime("%d.%m.%Y")

        # Header
        for ci, col in enumerate(raw_out.columns, start=1):
            cell = ws3.cell(row=1, column=ci)
            style_header_cell(cell, col)
            ws3.column_dimensions[get_column_letter(ci)].width = 18

        for ri, row_data in enumerate(raw_out.itertuples(index=False), start=2):
            for ci, val in enumerate(row_data, start=1):
                cell = ws3.cell(row=ri, column=ci)
                style_body_cell(cell, val, LEFT)

        ws3.freeze_panes = "A2"

        wb.save(out_path)

    def _write_pivot_sheet(self, ws, df, group_col, dates, title, row_label):
        # Pivot: rows = group, columns = dates, values = count of Per. No.
        pivot = df.pivot_table(
            index=group_col,
            columns="Date",
            values="Per. No.",
            aggfunc="count",
            fill_value=0,
        )

        n_dates = len(dates)
        total_cols = n_dates + 2  # label + dates + Grand Total

        # Row 1: Title
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        title_cell = ws.cell(row=1, column=1, value=f"Remarks: Present - {title}")
        title_cell.font = Font(name="Arial", bold=True, size=11, color="FFFFFF")
        title_cell.fill = HEADER_FILL
        title_cell.alignment = CENTER

        # Row 2: "Count of Date" + "Column Labels" merged header
        ws.cell(row=2, column=1, value=f"Count of {group_col}")
        ws.cell(row=2, column=1).font = BOLD_FONT
        ws.cell(row=2, column=1).fill = SUBHEADER_FILL
        ws.cell(row=2, column=1).border = THIN_BORDER
        ws.cell(row=2, column=2, value="Column Labels")
        ws.cell(row=2, column=2).font = BOLD_FONT
        ws.cell(row=2, column=2).fill = SUBHEADER_FILL
        ws.cell(row=2, column=2).border = THIN_BORDER

        # Row 3: Headers
        ws.cell(row=3, column=1, value="Row Labels")
        ws.cell(row=3, column=1).font = BOLD_FONT
        ws.cell(row=3, column=1).fill = SUBHEADER_FILL
        ws.cell(row=3, column=1).alignment = CENTER
        ws.cell(row=3, column=1).border = THIN_BORDER

        for ci, date in enumerate(dates, start=2):
            cell = ws.cell(row=3, column=ci)
            style_header_cell(cell, date.strftime("%d.%m.%Y"))

        # Grand Total header
        gt_cell = ws.cell(row=3, column=n_dates + 2)
        style_header_cell(gt_cell, "Grand Total")

        # Data rows
        row_labels = sorted(pivot.index.tolist())
        for ri, label in enumerate(row_labels, start=4):
            lbl_cell = ws.cell(row=ri, column=1, value=label)
            lbl_cell.font = BODY_FONT
            lbl_cell.alignment = LEFT
            lbl_cell.border = THIN_BORDER

            row_sum = 0
            for ci, date in enumerate(dates, start=2):
                val = int(pivot.loc[label, date]) if date in pivot.columns else 0
                cell = ws.cell(row=ri, column=ci)
                style_body_cell(cell, val if val > 0 else None)
                row_sum += val

            # Grand Total for this row (formula)
            col_start = get_column_letter(2)
            col_end = get_column_letter(n_dates + 1)
            gt = ws.cell(row=ri, column=n_dates + 2)
            gt.value = f"=SUM({col_start}{ri}:{col_end}{ri})"
            gt.font = BOLD_FONT
            gt.fill = TOTAL_FILL
            gt.alignment = CENTER
            gt.border = THIN_BORDER

        # Grand Total row
        total_row = len(row_labels) + 4
        gt_lbl = ws.cell(row=total_row, column=1, value="Grand Total")
        gt_lbl.font = Font(name="Arial", bold=True, size=9, color="FFFFFF")
        gt_lbl.fill = PatternFill("solid", start_color="2E7D32", end_color="2E7D32")
        gt_lbl.alignment = LEFT
        gt_lbl.border = THIN_BORDER

        for ci in range(2, n_dates + 3):
            col_letter = get_column_letter(ci)
            cell = ws.cell(row=total_row, column=ci)
            cell.value = f"=SUM({col_letter}4:{col_letter}{total_row - 1})"
            cell.font = Font(name="Arial", bold=True, size=9, color="FFFFFF")
            cell.fill = PatternFill("solid", start_color="2E7D32", end_color="2E7D32")
            cell.alignment = CENTER
            cell.border = THIN_BORDER

        # Column widths
        ws.column_dimensions["A"].width = 28
        for ci in range(2, total_cols + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 13
        ws.freeze_panes = "B4"

    # ── Last Swipe ────────────────────────────────────────────────────────────

    def generate_last_swipe_report(self, ls_df, out_path):
        """
        Generate Last Swipe Final Report.

        Filtering rule: exclude employees whose last swipe date is within the
        last 2 days before today (i.e. yesterday and the day before). These are
        considered 'recently seen' and don't need attention yet.
        Example: if today is 25-Feb, remove rows where Last_Swipe is 24-Feb or 23-Feb.
        All other dates (22-Feb and earlier, plus today 25-Feb) are kept.
        """
        from datetime import date, timedelta

        today = date.today()
        cutoff_start = today - timedelta(days=2)   # 23-Feb when today=25-Feb
        cutoff_end   = today   # 24-Feb when today=25-Feb

        # Filter out rows whose Last_Swipe falls in the 2-day exclusion window
        if "Last_Swipe" in ls_df.columns:
            mask_exclude = (
                ls_df["Last_Swipe"].dt.date >= cutoff_start
            ) & (
                ls_df["Last_Swipe"].dt.date <= cutoff_end
            )
            ls_df = ls_df[~mask_exclude].copy()

        # Sort: oldest last swipe first (most concerning at top)
        ls_df = ls_df.sort_values("Last_Swipe", na_position="last").reset_index(drop=True)

        # ── Sheet name from data date range ───────────────────────────────
        if ls_df["Last_Swipe"].notna().any():
            min_d = ls_df["Last_Swipe"].min()
            max_d = ls_df["Last_Swipe"].max()
            period = f"From {min_d.strftime('%d.%m.%Y')} to {max_d.strftime('%d.%m.%Y')}"
        else:
            period = "Last Swipe Report"

        wb = Workbook()
        ws = wb.active
        ws.title = period[:31]

        # ── Header row ────────────────────────────────────────────────────
        out_cols = ["SrNo", "PSA", "PSA Text", "CC", "Pers.No.", "Name", "Grade", "Last Swipe"]
        for ci, col in enumerate(out_cols, start=1):
            cell = ws.cell(row=1, column=ci)
            style_header_cell(cell, col)

        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 20

        # ── Data rows ─────────────────────────────────────────────────────
        row_num = 2
        for idx, row in ls_df.iterrows():
            sr_no    = row_num - 1
            psa      = str(row.get("PSA",      "")).strip()
            psa_text = str(row.get("PSA Text", "")).strip()
            cc       = str(row.get("CC",       "")).strip()
            pers_no  = str(row.get("Pers.No.", "")).strip()
            name     = str(row.get("Name",     "")).strip()
            grade    = str(row.get("Grade",    "")).strip()
            last_swipe = row.get("Last_Swipe", None)

            # Format last swipe
            if pd.notna(last_swipe):
                last_swipe_val = last_swipe.to_pydatetime() if hasattr(last_swipe, "to_pydatetime") else last_swipe
            else:
                last_swipe_val = "00-00-0000"

            values = [sr_no, psa, psa_text, cc, pers_no, name, grade, last_swipe_val]

            # Alternating light-blue stripe every other row
            stripe = PatternFill("solid", fgColor="EBF5FB") if row_num % 2 == 0 else None

            for ci, val in enumerate(values, start=1):
                cell = ws.cell(row=row_num, column=ci)
                cell.value = val
                cell.font  = BODY_FONT
                cell.border = THIN_BORDER

                if ci == 8 and isinstance(val, datetime):
                    cell.number_format = "DD/MM/YYYY"
                    cell.alignment = CENTER
                    # Color-code by staleness
                    try:
                        days_ago = (datetime.now() - val).days
                        if days_ago > 14:
                            cell.fill = PatternFill("solid", fgColor="FFCDD2")   # red
                        elif days_ago > 7:
                            cell.fill = PatternFill("solid", fgColor="FFF9C4")   # yellow
                        else:
                            cell.fill = PatternFill("solid", fgColor="C8E6C9")   # green
                    except Exception:
                        cell.alignment = CENTER
                elif ci in (1, 4, 5):
                    cell.alignment = CENTER
                    if stripe:
                        cell.fill = stripe
                else:
                    cell.alignment = LEFT
                    if stripe:
                        cell.fill = stripe

            row_num += 1

        # ── Column widths ─────────────────────────────────────────────────
        widths = [6, 8, 20, 14, 12, 24, 22, 14]
        for ci, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(ci)].width = w

        # ── Legend ────────────────────────────────────────────────────────
        legend_row = row_num + 2
        ws.cell(row=legend_row, column=1, value="Legend:").font = BOLD_FONT
        items = [
            ("FFCDD2", "> 14 days since last swipe"),
            ("FFF9C4", "7–14 days since last swipe"),
            ("C8E6C9", "≤ 7 days since last swipe"),
        ]
        for i, (color, text) in enumerate(items):
            r = legend_row + 1 + i
            ws.cell(row=r, column=1).fill   = PatternFill("solid", fgColor=color)
            ws.cell(row=r, column=1).border = THIN_BORDER
            ws.cell(row=r, column=2, value=text).font = BODY_FONT

        ws.cell(row=legend_row + 5, column=1,
                value=f"Note: Excluded last swipe dates {cutoff_start.strftime('%d-%b')} and {cutoff_end.strftime('%d-%b')} (last 2 days before today)"
                ).font = Font(name="Calibri", size=9, italic=True, color="666666")

        wb.save(out_path)
