import os
import io
import json
import uuid
import traceback
from datetime import datetime
from flask import Flask, request, jsonify, send_file, render_template_string

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

UPLOAD_FOLDER = '/tmp/footfall_uploads'
OUTPUT_FOLDER = '/tmp/footfall_outputs'
LOG_FILE = '/tmp/footfall_log.json'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

ESG_CATEGORY_MAP = {
    'Blue Collar- Permanent': ['MT-A', 'MT-B'],
    'Blue Collar- Temp':      [],
    'NAPS & Trainee':         [
        'Diploma Apprentice', 'FTA -12th Pass', 'Intern',
        'LE Trainees', 'Technical Apprentice',
        'Trade/ITI Apprentice', 'Trainee',
    ],
    'Contractor':             [],
    'Professional FT':        [],
    'Technical FT':           [],
    'White Collar':           ['Level 1', 'Level 2', 'Level 3', 'Level 4', 'Level 5', 'Level 6'],
}

ROW_ORDER = [
    'Blue Collar- Permanent',
    'Blue Collar- Temp',
    'NAPS & Trainee',
    'Total Blue Collar',
    'Contractor',
    'Professional FT',
    'Technical FT',
    'White Collar',
    'Total Footfall',
]

DAYS = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat']


def load_log():
    if os.path.exists(LOG_FILE):
        with open(LOG_FILE) as f:
            return json.load(f)
    return []


def save_log(entries):
    with open(LOG_FILE, 'w') as f:
        json.dump(entries, f, indent=2)


def read_xls_or_xlsx(path):
    ext = path.rsplit('.', 1)[-1].lower()
    engine = 'xlrd' if ext == 'xls' else 'openpyxl'
    return pd.ExcelFile(path, engine=engine)


def detect_raw_data_sheet(xl):
    """Scan all sheets and all rows (up to 10) to find the attendance header."""
    # Detect if the user uploaded the app's own output file
    if 'Mapping' in xl.sheet_names:
        raise ValueError(
            "This file looks like a previously generated Daily Footfall Report "
            "(it contains a 'Mapping' sheet). Please upload the raw SAP attendance "
            "export file instead (e.g. DHCV_03_03_and_04_03.xls)."
        )

    for sname in xl.sheet_names:
        df = xl.parse(sname, header=None)
        if df.shape[1] < 5 or df.shape[0] < 5:
            continue
        for row_idx in range(min(10, df.shape[0])):
            row = [str(x).lower() for x in df.iloc[row_idx].tolist()]
            if (any('per' in c for c in row) and
                any('remark' in c for c in row) and
                any(c == 'date' for c in row) and
                any('esg' in c for c in row)):
                result = df.copy()
                result.columns = df.iloc[row_idx].tolist()
                result = result.iloc[row_idx + 1:].reset_index(drop=True)
                return sname, result

    sheet_info = {s: xl.parse(s, header=None).shape for s in xl.sheet_names}
    # Show a sample of the first-row values to help diagnose column name mismatches
    first_rows = {}
    for s in xl.sheet_names:
        df = xl.parse(s, header=None)
        if df.shape[0] > 0:
            first_rows[s] = [str(x) for x in df.iloc[0].tolist()[:10]]
    raise ValueError(
        f"Could not find attendance data. No sheet contains the required columns "
        f"(Per.No, Date, ESG Text, Remarks).\n"
        f"Sheets found: {sheet_info}\n"
        f"First row values (first 10 cols): {first_rows}\n\n"
        f"Please upload the DHCV raw attendance file (e.g. DHCV_03_03_and_04_03.xls), "
        f"NOT the Daily Footfall template."
    )


def parse_raw_attendance(xl):
    sheet_name, raw = detect_raw_data_sheet(xl)
    header = raw.columns.tolist()

    col_map = {}
    for i, h in enumerate(header):
        h_lower = str(h).lower().strip()
        if 'per' in h_lower and ('no' in h_lower or '.' in h_lower):
            col_map['per_no'] = i
        elif h_lower == 'name':
            col_map['name'] = i
        elif h_lower == 'date':
            col_map['date'] = i
        elif 'esg' in h_lower and 'text' in h_lower:
            col_map['esg'] = i
        elif h_lower == 'remarks':
            col_map['remarks'] = i
        elif 'psa' in h_lower and 'text' in h_lower:
            col_map['psa'] = i

    required = ['per_no', 'date', 'esg', 'remarks']
    missing = [k for k in required if k not in col_map]
    if missing:
        raise ValueError(f"Could not find columns: {missing} in sheet '{sheet_name}'. Found header: {header}")

    df = raw.copy()
    df = df.rename(columns={
        df.columns[col_map['per_no']]: 'per_no',
        df.columns[col_map['date']]:   'date',
        df.columns[col_map['esg']]:    'esg_text',
        df.columns[col_map['remarks']]:'remarks',
    })
    if 'name' in col_map:
        df = df.rename(columns={df.columns[col_map['name']]: 'name'})

    df = df[['per_no', 'date', 'esg_text', 'remarks']].copy()
    df['per_no']   = df['per_no'].astype(str).str.strip()
    df['esg_text'] = df['esg_text'].astype(str).str.strip()
    df['remarks']  = df['remarks'].astype(str).str.strip()

    # Normalize date
    def parse_date(d):
        if pd.isnull(d) or str(d).strip() in ('', 'nan'):
            return None
        try:
            return pd.to_datetime(d, dayfirst=True).date()
        except Exception:
            return None

    df['date'] = df['date'].apply(parse_date)
    df = df[df['date'].notna()]
    return df


def map_esg_to_category(esg_text):
    for cat, esg_list in ESG_CATEGORY_MAP.items():
        if esg_text in esg_list:
            return cat
    return None


def compute_footfall(raw_df):
    df = raw_df[raw_df['remarks'].str.lower() == 'present'].copy()
    df['category'] = df['esg_text'].apply(map_esg_to_category)
    df = df[df['category'].notna()]

    dates = sorted(df['date'].unique())
    result = {}
    for d in dates:
        day_df = df[df['date'] == d]
        counts = {}
        for cat in ESG_CATEGORY_MAP:
            counts[cat] = int((day_df['category'] == cat).sum())
        counts['Total Blue Collar'] = (
            counts['Blue Collar- Permanent'] +
            counts['Blue Collar- Temp'] +
            counts['NAPS & Trainee']
        )
        counts['Total Footfall'] = sum(
            counts[c] for c in ['Total Blue Collar', 'Contractor', 'Professional FT', 'Technical FT', 'White Collar']
        )
        result[d] = counts
    return result, dates


def build_excel(footfall_data, dates, year, month):
    import calendar
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'

    # ── Styles ─────────────────────────────────────────────────────────────
    header_font   = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    label_font    = Font(name='Arial', bold=True, size=10)
    data_font     = Font(name='Arial', size=10)
    total_font    = Font(name='Arial', bold=True, size=10)
    title_font    = Font(name='Arial', bold=True, size=13, color='1F3864')

    blue_fill    = PatternFill('solid', start_color='1F4E79')
    lt_blue_fill = PatternFill('solid', start_color='BDD7EE')
    total_fill   = PatternFill('solid', start_color='D6E4F0')
    sunday_fill  = PatternFill('solid', start_color='F4CCCC')
    white_fill   = PatternFill('solid', start_color='FFFFFF')
    alt_fill     = PatternFill('solid', start_color='EEF4FB')

    thin  = Side(style='thin',   color='B0B0B0')
    thick = Side(style='medium', color='2F75B6')
    thin_border  = Border(left=thin,  right=thin,  top=thin,  bottom=thin)
    thick_border = Border(left=thick, right=thick, top=thick, bottom=thick)

    center  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_al = Alignment(horizontal='left',   vertical='center')

    num_days = calendar.monthrange(year, month)[1]
    all_days = [datetime(year, month, d).date() for d in range(1, num_days + 1)]

    # ── Row 1: Title ────────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_days + 2)
    title_cell = ws.cell(row=1, column=1,
        value=f'DWD — Daily Footfall Report   {datetime(year, month, 1).strftime("%B %Y")}')
    title_cell.font    = title_font
    title_cell.fill   = PatternFill('solid', start_color='DEEAF1')
    title_cell.alignment = Alignment(horizontal='center', vertical='center')

    # ── Row 2: "Element" + date headers ─────────────────────────────────────
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 18
    hdr = ws.cell(row=2, column=1, value='Element')
    hdr.font = header_font; hdr.fill = blue_fill
    hdr.alignment = center; hdr.border = thick_border

    for col_idx, d in enumerate(all_days, start=2):
        cell = ws.cell(row=2, column=col_idx, value=f"{d.day}-{d.strftime('%b')}")
        is_sun = d.weekday() == 6
        cell.font      = Font(name='Arial', bold=True, size=9, color='FFFFFF' if not is_sun else '800000')
        cell.fill      = sunday_fill if is_sun else blue_fill
        cell.alignment = center
        cell.border    = thin_border

    # ── Row 3: Day names ─────────────────────────────────────────────────────
    day_cell = ws.cell(row=3, column=1, value='Day')
    day_cell.font = label_font; day_cell.fill = lt_blue_fill
    day_cell.alignment = center; day_cell.border = thin_border

    for col_idx, d in enumerate(all_days, start=2):
        day_name = DAYS[d.weekday() % 7 if d.weekday() != 6 else 0]
        # Python weekday: Mon=0..Sun=6; DAYS[0]=Sun
        day_name = d.strftime('%a')
        cell = ws.cell(row=3, column=col_idx, value=day_name)
        is_sun = d.weekday() == 6
        cell.font      = Font(name='Arial', bold=True, size=9, color='800000' if is_sun else '1F4E79')
        cell.fill      = sunday_fill if is_sun else lt_blue_fill
        cell.alignment = center
        cell.border    = thin_border

    # ── Data rows ────────────────────────────────────────────────────────────
    total_rows = {'Total Blue Collar', 'Total Footfall'}
    for row_offset, row_label in enumerate(ROW_ORDER):
        excel_row = row_offset + 4
        ws.row_dimensions[excel_row].height = 20

        is_total = row_label in total_rows
        bg = total_fill if is_total else (alt_fill if row_offset % 2 == 0 else white_fill)

        lbl = ws.cell(row=excel_row, column=1, value=row_label)
        lbl.font      = total_font if is_total else label_font
        lbl.fill      = bg
        lbl.alignment = left_al
        lbl.border    = thick_border if is_total else thin_border

        for col_idx, d in enumerate(all_days, start=2):
            if row_label == 'Total Blue Collar':
                bc_row  = ROW_ORDER.index('Blue Collar- Permanent') + 4
                bct_row = ROW_ORDER.index('Blue Collar- Temp')      + 4
                nap_row = ROW_ORDER.index('NAPS & Trainee')         + 4
                col_letter = get_column_letter(col_idx)
                val = f'={col_letter}{bc_row}+{col_letter}{bct_row}+{col_letter}{nap_row}'
            elif row_label == 'Total Footfall':
                tbc_row = ROW_ORDER.index('Total Blue Collar') + 4
                con_row = ROW_ORDER.index('Contractor')        + 4
                pft_row = ROW_ORDER.index('Professional FT')   + 4
                tft_row = ROW_ORDER.index('Technical FT')      + 4
                wc_row  = ROW_ORDER.index('White Collar')      + 4
                col_letter = get_column_letter(col_idx)
                val = f'={col_letter}{tbc_row}+{col_letter}{con_row}+{col_letter}{pft_row}+{col_letter}{tft_row}+{col_letter}{wc_row}'
            else:
                date_obj = d
                if date_obj in footfall_data:
                    val = footfall_data[date_obj].get(row_label, 0)
                else:
                    val = 0

            is_sun = d.weekday() == 6
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.font      = total_font if is_total else data_font
            cell.fill      = sunday_fill if is_sun else bg
            cell.alignment = center
            cell.border    = thick_border if is_total else thin_border
            if isinstance(val, int) and val == 0 and not is_total:
                cell.font = Font(name='Arial', size=10, color='BBBBBB')

    # ── Sunday label note ────────────────────────────────────────────────────
    note_row = len(ROW_ORDER) + 5
    ws.cell(row=note_row, column=1, value='🔴 Red columns = Sundays (non-working days)').font = Font(
        name='Arial', size=8, italic=True, color='888888')

    # ── Column widths ────────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 24
    for col_idx in range(2, num_days + 3):
        ws.column_dimensions[get_column_letter(col_idx)].width = 7

    # ── Sheet2: Mapping legend ───────────────────────────────────────────────
    ws2 = wb.create_sheet('Mapping')
    ws2.column_dimensions['A'].width = 26
    ws2.column_dimensions['B'].width = 70

    ws2.cell(row=1, column=1, value='Category').font = Font(bold=True, name='Arial', size=10)
    ws2.cell(row=1, column=2, value='ESG Text Values').font = Font(bold=True, name='Arial', size=10)
    for c in [1, 2]:
        ws2.cell(row=1, column=c).fill = PatternFill('solid', start_color='1F4E79')
        ws2.cell(row=1, column=c).font = Font(bold=True, name='Arial', size=10, color='FFFFFF')
        ws2.cell(row=1, column=c).alignment = Alignment(horizontal='center')

    for i, (cat, esgs) in enumerate(ESG_CATEGORY_MAP.items(), start=2):
        ws2.cell(row=i, column=1, value=cat).font  = Font(name='Arial', size=9, bold=True)
        ws2.cell(row=i, column=2, value=', '.join(esgs) if esgs else '(none)').font = Font(name='Arial', size=9)
        bg = PatternFill('solid', start_color='EEF4FB' if i % 2 == 0 else 'FFFFFF')
        ws2.cell(row=i, column=1).fill = bg
        ws2.cell(row=i, column=2).fill = bg

    return wb


# ── HTML Template ────────────────────────────────────────────────────────────
HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Footfall Report Generator</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600&display=swap" rel="stylesheet">
<style>
  :root {
    --bg:       #0d1117;
    --surface:  #161b22;
    --border:   #21262d;
    --accent:   #2f81f7;
    --accent2:  #56d364;
    --danger:   #f85149;
    --warn:     #e3b341;
    --text:     #e6edf3;
    --muted:    #7d8590;
    --mono:     'IBM Plex Mono', monospace;
    --sans:     'IBM Plex Sans', sans-serif;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    background: var(--bg);
    color: var(--text);
    font-family: var(--sans);
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
  }

  /* ── Top bar ── */
  .topbar {
    width: 100%;
    background: var(--surface);
    border-bottom: 1px solid var(--border);
    padding: 14px 32px;
    display: flex;
    align-items: center;
    gap: 12px;
  }
  .topbar-logo {
    font-family: var(--mono);
    font-size: 13px;
    font-weight: 600;
    color: var(--accent);
    letter-spacing: 0.05em;
  }
  .topbar-divider { color: var(--border); font-size: 18px; }
  .topbar-title {
    font-size: 13px;
    color: var(--muted);
    font-family: var(--mono);
  }

  /* ── Main layout ── */
  .main {
    width: 100%;
    max-width: 860px;
    padding: 40px 24px 80px;
    display: flex;
    flex-direction: column;
    gap: 28px;
  }

  .page-header h1 {
    font-size: 22px;
    font-weight: 600;
    letter-spacing: -0.02em;
    margin-bottom: 6px;
  }
  .page-header p {
    color: var(--muted);
    font-size: 13px;
    line-height: 1.6;
  }

  /* ── Card ── */
  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 8px;
    overflow: hidden;
  }
  .card-header {
    padding: 12px 18px;
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .card-header .dot {
    width: 8px; height: 8px;
    border-radius: 50%;
    background: var(--accent);
  }
  .card-header span {
    font-size: 12px;
    font-family: var(--mono);
    color: var(--muted);
    text-transform: uppercase;
    letter-spacing: 0.08em;
  }
  .card-body { padding: 20px 18px; }

  /* ── Upload zones ── */
  .upload-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 16px;
  }
  .drop-zone {
    border: 1.5px dashed var(--border);
    border-radius: 6px;
    padding: 24px 16px;
    text-align: center;
    cursor: pointer;
    transition: border-color 0.15s, background 0.15s;
    position: relative;
  }
  .drop-zone:hover, .drop-zone.drag-over {
    border-color: var(--accent);
    background: rgba(47,129,247,0.05);
  }
  .drop-zone.ready {
    border-color: var(--accent2);
    background: rgba(86,211,100,0.04);
  }
  .drop-zone input[type=file] {
    position: absolute; inset: 0;
    opacity: 0; cursor: pointer; width: 100%; height: 100%;
  }
  .drop-icon { font-size: 28px; margin-bottom: 8px; }
  .drop-label {
    font-size: 12px;
    font-weight: 600;
    color: var(--text);
    margin-bottom: 4px;
    font-family: var(--mono);
  }
  .drop-sub {
    font-size: 11px;
    color: var(--muted);
    line-height: 1.5;
  }
  .drop-filename {
    margin-top: 8px;
    font-size: 11px;
    font-family: var(--mono);
    color: var(--accent2);
    word-break: break-all;
  }

  /* ── Month selector ── */
  .month-row {
    display: flex;
    gap: 12px;
    align-items: center;
    flex-wrap: wrap;
  }
  .month-row label {
    font-size: 12px;
    font-family: var(--mono);
    color: var(--muted);
    text-transform: uppercase;
    letter-spacing: 0.07em;
    min-width: 70px;
  }
  select, input[type=number] {
    background: var(--bg);
    border: 1px solid var(--border);
    border-radius: 5px;
    color: var(--text);
    font-family: var(--mono);
    font-size: 13px;
    padding: 7px 10px;
    outline: none;
    cursor: pointer;
    transition: border-color 0.15s;
  }
  select:hover, input[type=number]:hover,
  select:focus, input[type=number]:focus {
    border-color: var(--accent);
  }

  /* ── Action button ── */
  .btn-generate {
    width: 100%;
    padding: 13px;
    background: var(--accent);
    color: #fff;
    font-family: var(--mono);
    font-size: 13px;
    font-weight: 600;
    letter-spacing: 0.05em;
    border: none;
    border-radius: 6px;
    cursor: pointer;
    transition: background 0.15s, transform 0.1s;
  }
  .btn-generate:hover:not(:disabled) {
    background: #388bfd;
    transform: translateY(-1px);
  }
  .btn-generate:disabled {
    background: #30363d;
    color: var(--muted);
    cursor: not-allowed;
    transform: none;
  }

  /* ── Progress ── */
  .progress-area {
    display: none;
  }
  .progress-area.visible { display: block; }
  .progress-bar-track {
    height: 3px;
    background: var(--border);
    border-radius: 2px;
    overflow: hidden;
    margin-bottom: 12px;
  }
  .progress-bar-fill {
    height: 100%;
    background: linear-gradient(90deg, var(--accent), #79c0ff);
    border-radius: 2px;
    width: 0%;
    transition: width 0.4s ease;
  }
  .progress-bar-fill.indeterminate {
    width: 40%;
    animation: slide 1.2s ease-in-out infinite;
  }
  @keyframes slide {
    0%   { transform: translateX(-100%); }
    100% { transform: translateX(350%); }
  }
  .log-lines {
    font-family: var(--mono);
    font-size: 11px;
    color: var(--muted);
    line-height: 1.8;
    max-height: 140px;
    overflow-y: auto;
  }
  .log-lines .ok   { color: var(--accent2); }
  .log-lines .warn { color: var(--warn);    }
  .log-lines .err  { color: var(--danger);  }
  .log-lines .info { color: var(--accent);  }

  /* ── Result ── */
  .result-box {
    display: none;
    padding: 16px;
    border-radius: 6px;
    border: 1px solid var(--accent2);
    background: rgba(86,211,100,0.06);
  }
  .result-box.visible { display: block; }
  .result-box.error {
    border-color: var(--danger);
    background: rgba(248,81,73,0.06);
  }
  .result-title {
    font-size: 13px;
    font-weight: 600;
    font-family: var(--mono);
    margin-bottom: 10px;
  }
  .result-box.error .result-title { color: var(--danger); }
  .result-meta {
    font-size: 12px;
    color: var(--muted);
    font-family: var(--mono);
    line-height: 1.8;
    margin-bottom: 14px;
  }
  .btn-download {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    padding: 9px 18px;
    background: var(--accent2);
    color: var(--bg);
    font-family: var(--mono);
    font-size: 12px;
    font-weight: 600;
    border: none;
    border-radius: 5px;
    cursor: pointer;
    text-decoration: none;
    transition: opacity 0.15s;
  }
  .btn-download:hover { opacity: 0.85; }

  /* ── History ── */
  .history-list {
    display: flex;
    flex-direction: column;
    gap: 0;
  }
  .history-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 10px 18px;
    border-bottom: 1px solid var(--border);
    font-size: 12px;
    font-family: var(--mono);
    transition: background 0.1s;
  }
  .history-item:last-child { border-bottom: none; }
  .history-item:hover { background: rgba(255,255,255,0.02); }
  .history-item .hi-name { color: var(--text); }
  .history-item .hi-time { color: var(--muted); font-size: 11px; }
  .history-item .hi-badge {
    background: rgba(47,129,247,0.15);
    color: var(--accent);
    padding: 2px 8px;
    border-radius: 10px;
    font-size: 10px;
    font-weight: 600;
  }
  .hi-download {
    color: var(--accent2);
    text-decoration: none;
    font-size: 11px;
  }
  .hi-download:hover { text-decoration: underline; }
  .empty-history {
    padding: 20px 18px;
    font-size: 12px;
    color: var(--muted);
    font-family: var(--mono);
    text-align: center;
  }

  /* ── Validation badges ── */
  .validation-area { display: none; }
  .validation-area.visible { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 10px; }
  .val-badge {
    font-family: var(--mono);
    font-size: 10px;
    padding: 3px 10px;
    border-radius: 10px;
    font-weight: 600;
  }
  .val-ok   { background: rgba(86,211,100,0.15); color: var(--accent2); }
  .val-warn { background: rgba(227,179,65,0.15);  color: var(--warn);   }
  .val-err  { background: rgba(248,81,73,0.15);   color: var(--danger); }
</style>
</head>
<body>

<div class="topbar">
  <span class="topbar-logo">&#9632; NEXTIN</span>
  <span class="topbar-divider">/</span>
  <span class="topbar-title">daily-footfall-generator v1.0</span>
</div>

<div class="main">

  <div class="page-header">
    <h1>Daily Footfall Report Generator</h1>
    <p>Upload the raw attendance data. The system will process, map, and generate a fully-formatted Excel report in seconds.</p>
  </div>

  <!-- Upload Card -->
  <div class="card">
    <div class="card-header">
      <div class="dot"></div>
      <span>Input Files</span>
    </div>
    <div class="card-body">
      <div class="upload-grid">
        <!-- File 1 -->
        <div class="drop-zone" id="zone1">
          <input type="file" id="file1" accept=".xls,.xlsx" onchange="onFileSelect(this,'zone1','fname1')">
          <div class="drop-icon">📊</div>
          <div class="drop-label">Raw Attendance Data</div>
          <div class="drop-sub">DHCV daily file<br>.xls / .xlsx</div>
          <div class="drop-filename" id="fname1"></div>
        </div>
      </div>

      <!-- Validation badges -->
      <div class="validation-area" id="validationArea">
        <div class="val-badge val-ok" id="vFile1" style="display:none">✓ Attendance file ready</div>
      </div>
    </div>
  </div>

  <!-- Config Card -->
  <div class="card">
    <div class="card-header">
      <div class="dot" style="background:var(--accent2)"></div>
      <span>Report Configuration</span>
    </div>
    <div class="card-body">
      <div class="month-row">
        <label>Month</label>
        <select id="selMonth">
          <option value="1">January</option><option value="2">February</option>
          <option value="3" selected>March</option><option value="4">April</option>
          <option value="5">May</option><option value="6">June</option>
          <option value="7">July</option><option value="8">August</option>
          <option value="9">September</option><option value="10">October</option>
          <option value="11">November</option><option value="12">December</option>
        </select>
        <label>Year</label>
        <input type="number" id="selYear" value="2026" min="2020" max="2035" style="width:90px">
      </div>
    </div>
  </div>

  <!-- Action + Progress Card -->
  <div class="card">
    <div class="card-body" style="display:flex;flex-direction:column;gap:14px;">
      <button class="btn-generate" id="btnGenerate" onclick="generate()">
        ⚡ Generate Footfall Report
      </button>

      <div class="progress-area" id="progressArea">
        <div class="progress-bar-track">
          <div class="progress-bar-fill indeterminate" id="progressBar"></div>
        </div>
        <div class="log-lines" id="logLines"></div>
      </div>

      <div class="result-box" id="resultBox">
        <div class="result-title" id="resultTitle"></div>
        <div class="result-meta" id="resultMeta"></div>
        <a class="btn-download" id="downloadBtn" href="#" style="display:none">
          ⬇ Download Excel Report
        </a>
      </div>
    </div>
  </div>

  <!-- History Card -->
  <div class="card">
    <div class="card-header">
      <div class="dot" style="background:var(--warn)"></div>
      <span>Generation History</span>
    </div>
    <div id="historyContainer">
      <div class="empty-history">No reports generated yet in this session.</div>
    </div>
  </div>

</div>

<script>
let file1 = null;

function onFileSelect(input, zoneId, fnameId) {
  const file = input.files[0];
  if (!file) return;
  const zone = document.getElementById(zoneId);
  zone.classList.add('ready');
  document.getElementById(fnameId).textContent = file.name;
  file1 = file;
  updateValidation();
}

function updateValidation() {
  const va = document.getElementById('validationArea');
  va.classList.add('visible');
  document.getElementById('vFile1').style.display  = file1 ? 'inline-block' : 'none';
}

// Drag and drop
['zone1'].forEach(id => {
  const el = document.getElementById(id);
  el.addEventListener('dragover', e => { e.preventDefault(); el.classList.add('drag-over'); });
  el.addEventListener('dragleave', () => el.classList.remove('drag-over'));
  el.addEventListener('drop', e => {
    e.preventDefault(); el.classList.remove('drag-over');
    const files = e.dataTransfer.files;
    if (files.length) {
      const input = el.querySelector('input[type=file]');
      const dt = new DataTransfer();
      dt.items.add(files[0]);
      input.files = dt.files;
      onFileSelect(input, id, 'fname1');
    }
  });
});

function log(msg, cls='') {
  const el = document.getElementById('logLines');
  el.innerHTML += `<div class="${cls}">→ ${msg}</div>`;
  el.scrollTop = el.scrollHeight;
}

async function generate() {
  if (!file1) { alert('Please upload the raw attendance file.'); return; }
  const btn = document.getElementById('btnGenerate');
  btn.disabled = true;

  const progressArea = document.getElementById('progressArea');
  const resultBox    = document.getElementById('resultBox');
  progressArea.classList.add('visible');
  resultBox.classList.remove('visible', 'error');
  document.getElementById('logLines').innerHTML = '';
  document.getElementById('downloadBtn').style.display = 'none';

  log('Preparing files for upload...', 'info');

  const fd = new FormData();
  fd.append('raw_file', file1);
  fd.append('month', document.getElementById('selMonth').value);
  fd.append('year',  document.getElementById('selYear').value);

  log(`Attendance file: ${file1.name}`, 'ok');
  log('Sending to processor...', 'info');

  try {
    const resp = await fetch('/generate', { method: 'POST', body: fd });
    const data = await resp.json();

    if (data.success) {
      log('Files parsed successfully.', 'ok');
      log(`Dates found in data: ${data.dates_found}`, 'ok');
      log(`Employees processed: ${data.employees_processed}`, 'ok');
      log(`Total footfall entries: ${data.total_footfall}`, 'ok');
      log('Excel report built ✓', 'ok');

      document.getElementById('progressBar').classList.remove('indeterminate');
      document.getElementById('progressBar').style.width = '100%';

      resultBox.classList.add('visible');
      document.getElementById('resultTitle').textContent = '✓ Report generated successfully';
      document.getElementById('resultMeta').innerHTML =
        `File: <b>${data.filename}</b><br>` +
        `Dates processed: <b>${data.dates_found}</b> &nbsp;|&nbsp; ` +
        `Total footfall: <b>${data.total_footfall}</b> &nbsp;|&nbsp; ` +
        `Generated: <b>${data.timestamp}</b>`;

      const dlBtn = document.getElementById('downloadBtn');
      dlBtn.href = `/download/${data.file_id}`;
      dlBtn.style.display = 'inline-flex';
      dlBtn.setAttribute('download', data.filename);

      updateHistory(data);
    } else {
      log('Error: ' + data.error, 'err');
      resultBox.classList.add('visible', 'error');
      document.getElementById('resultTitle').textContent = '✗ Processing failed';
      document.getElementById('resultMeta').textContent  = data.error;
    }
  } catch (e) {
    log('Network error: ' + e.message, 'err');
    resultBox.classList.add('visible', 'error');
    document.getElementById('resultTitle').textContent = '✗ Request failed';
    document.getElementById('resultMeta').textContent  = e.message;
  }

  btn.disabled = false;
}

function updateHistory(data) {
  fetch('/history').then(r => r.json()).then(items => {
    const container = document.getElementById('historyContainer');
    if (!items.length) {
      container.innerHTML = '<div class="empty-history">No history yet.</div>';
      return;
    }
    container.innerHTML = '<div class="history-list">' +
      items.slice().reverse().map(item => `
        <div class="history-item">
          <div>
            <div class="hi-name">${item.filename}</div>
            <div class="hi-time">${item.timestamp} &nbsp;·&nbsp; ${item.dates_found} days &nbsp;·&nbsp; ${item.total_footfall} total</div>
          </div>
          <div style="display:flex;align-items:center;gap:12px">
            <span class="hi-badge">xlsx</span>
            <a class="hi-download" href="/download/${item.file_id}" download="${item.filename}">Download</a>
          </div>
        </div>`).join('') +
      '</div>';
  });
}

// Load history on start
updateHistory({});
</script>
</body>
</html>
"""


@app.route('/')
def index():
    return render_template_string(HTML)


@app.route('/generate', methods=['POST'])
def generate():
    try:
        month = int(request.form.get('month', 3))
        year  = int(request.form.get('year', 2026))

        raw_file  = request.files.get('raw_file')

        if not raw_file:
            return jsonify({'success': False, 'error': 'Raw attendance file is required.'})

        # Validate extensions
        def allowed(f):
            return f.filename.rsplit('.', 1)[-1].lower() in ('xls', 'xlsx')

        if not allowed(raw_file):
            return jsonify({'success': False, 'error': 'Raw file must be .xls or .xlsx'})

        # Save uploads
        raw_path = os.path.join(UPLOAD_FOLDER, f'raw_{uuid.uuid4().hex}.{raw_file.filename.rsplit(".",1)[-1]}')
        raw_file.save(raw_path)

        # Parse — close ExcelFile objects explicitly so Windows releases the file lock
        raw_xl = read_xls_or_xlsx(raw_path)
        try:
            raw_df = parse_raw_attendance(raw_xl)
        finally:
            raw_xl.close()

        # Compute
        footfall_data, dates = compute_footfall(raw_df)

        if not dates:
            return jsonify({'success': False, 'error': 'No "Present" records found after applying filters. Check the Remarks column values.'})

        total_footfall = sum(
            footfall_data[d].get('Total Footfall', 0) for d in dates
        )

        # Build Excel
        wb = build_excel(footfall_data, dates, year, month)

        import calendar
        month_name = calendar.month_abbr[month]
        filename = f'Daily_Footfall_{month_name}_{year}.xlsx'
        file_id  = uuid.uuid4().hex
        out_path = os.path.join(OUTPUT_FOLDER, f'{file_id}.xlsx')
        wb.save(out_path)

        timestamp = datetime.now().strftime('%d %b %Y, %H:%M')

        # Log entry
        log_entry = {
            'file_id':            file_id,
            'filename':           filename,
            'timestamp':          timestamp,
            'dates_found':        len(dates),
            'employees_processed':int(raw_df.shape[0]),
            'total_footfall':     int(total_footfall),
        }
        entries = load_log()
        entries.append(log_entry)
        save_log(entries)

        # Cleanup uploads (ignore errors — Windows may still hold the handle briefly)
        try:
            os.remove(raw_path)
        except OSError:
            pass

        return jsonify({
            'success': True,
            **log_entry
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)})


@app.route('/download/<file_id>')
def download(file_id):
    # Sanitize
    if not file_id.replace('-', '').replace('_', '').isalnum():
        return 'Invalid', 400
    path = os.path.join(OUTPUT_FOLDER, f'{file_id}.xlsx')
    if not os.path.exists(path):
        return 'File not found', 404
    entries = load_log()
    filename = next((e['filename'] for e in entries if e['file_id'] == file_id), 'report.xlsx')
    return send_file(path, as_attachment=True, download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/history')
def history():
    return jsonify(load_log())


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5050, debug=False)