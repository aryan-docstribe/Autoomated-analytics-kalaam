"""
Doctor-wise Appointment Engagement Breakdown — IPD & OPD
Parmanand Hospital - May 2026

Two sheets: IPD (ip_admission action_type / workflow_type=ipd) and OPD (workflow_type=opd).
Uses call_history exactly like daily_analytics.py patient engagement section.
"""

import os
import re
import psycopg2
import pandas as pd
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

load_dotenv()

START_DATE  = date(2026, 5, 1)
END_DATE    = date(2026, 5, 31)
OUTPUT_FILE = (
    f"Parmanand_Doctor_Appointments_IPD_OPD_"
    f"{START_DATE.strftime('%d-%b-%Y')}_to_{END_DATE.strftime('%d-%b-%Y')}.xlsx"
)

COLORS = {
    'header_bg':    '1F4E78',
    'header_fg':    'FFFFFF',
    'subheader_bg': '2E75B6',
    'row_alt':      'EBF3FB',
    'row_white':    'FFFFFF',
    'green':        '70AD47',
    'yellow':       'FFC000',
    'orange':       'E36C09',
    'red':          'C00000',
    'total_bg':     'D6E4F5',
    'total_fg':     '1F4E78',
    'border':       'BFBFBF',
}

COLUMNS    = ['Doctor', 'Total', 'Visited', 'Visit %', 'Booking', 'Bkg %', 'Follow Up', 'FU %', 'Not Interested', 'NI %']
COL_WIDTHS = [28, 9, 10, 9, 10, 9, 12, 9, 16, 9]

# ── DB ────────────────────────────────────────────────────────────────────────

def get_conn():
    return psycopg2.connect(
        host=os.getenv('DB_HOST'),
        port=os.getenv('DB_PORT', '5432'),
        dbname=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'),
        password=os.getenv('DB_PASSWORD'),
    )

# ── Doctor name normalisation ─────────────────────────────────────────────────

_CANON = {
    'shekhar srivastav':   'Dr. Shekhar Srivastava',
    'shekhar srivastava':  'Dr. Shekhar Srivastava',
    'anuj jain':           'Dr. Anuj Jain',
    'nikhil verma':        'Dr. Nikhil Verma',
    'biswarup sen':        'Dr. Biswarup Sen',
    'dhruv nayan kundra':  'Dr. Dhruv Kundra',
    'dhruv kundra':        'Dr. Dhruv Kundra',
    'ankit varshney':      'Dr. Ankit Varshney',
    'bk singh':            'Dr. BK Singh',
    'b.k. singh':          'Dr. BK Singh',
    'deepansh gupta':      'Dr. Deepansh Gupta',
    'deepankar verma':     'Dr. Deepankar Verma',
    'vivek kumar chhimpa': 'Dr. Vivek Kumar Chhimpa',
    'vivek kumar chimpa':  'Dr. Vivek Kumar Chhimpa',
    'amit kumar shridhar': 'Dr. Amit Kumar Shridhar',
    'jogendra singh':      'Dr. Jogendra Singh',
    'mudit gupta':         'Dr. Mudit Gupta',
    'varun thareja':       'Dr. Varun Thareja',
    'manish srivastava':   'Dr. Manish Srivastava',
    'mayank goyal':        'Dr. Mayank Goyal',
    'nafisa parveen':      'Dr. Nafisa Parveen',
    'kumar saurav':        'Kumar Saurav',
}

def canonicalize(name):
    if not name:
        return 'Unknown'
    cleaned = re.sub(r'\bdr\.?\s*', '', name.strip(), flags=re.IGNORECASE).strip().lower()
    for key, canon in _CANON.items():
        if key in cleaned or cleaned in key:
            return canon
    return 'Dr. ' + name.strip().title().replace('Dr. ', '').replace('Dr ', '')

# ── Fetch ─────────────────────────────────────────────────────────────────────

QUERY = """
SELECT
    va.workflow_type,
    pv.doctor_name,
    ch.patient_id,
    ch.call_reason
FROM public.call_history ch
LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'
LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
  AND va.workflow_type IN ('ipd', 'opd')
  AND pv.doctor_name IS NOT NULL
"""

def fetch_data():
    conn = get_conn()
    try:
        df = pd.read_sql(QUERY, conn, params=(START_DATE, END_DATE))
    finally:
        conn.close()
    df['doctor_name'] = df['doctor_name'].apply(canonicalize)
    return df

# ── Aggregate ─────────────────────────────────────────────────────────────────

priority = {'visited': 5, 'booking': 4, 'not_interested': 3, 'follow_up': 2, 'couldnt_reach': 1}

def aggregate(df):
    df = df.copy()
    df['priority'] = df['call_reason'].map(priority).fillna(0)
    best = (df.sort_values('priority', ascending=False)
              .drop_duplicates(subset=['doctor_name', 'patient_id']))

    rows = []
    for doctor, g in best.groupby('doctor_name'):
        total     = g['patient_id'].nunique()
        visited   = (g['call_reason'] == 'visited').sum()
        booking   = (g['call_reason'] == 'booking').sum()
        follow_up = (g['call_reason'] == 'follow_up').sum()
        not_int   = (g['call_reason'] == 'not_interested').sum()
        rows.append({
            'Doctor':         doctor,
            'Total':          total,
            'Visited':        visited,
            'Visit %':        f"{round(visited/total*100)}%" if total else '0%',
            'Booking':        booking,
            'Bkg %':          f"{round(booking/total*100)}%" if total else '0%',
            'Follow Up':      follow_up,
            'FU %':           f"{round(follow_up/total*100)}%" if total else '0%',
            'Not Interested': not_int,
            'NI %':           f"{round(not_int/total*100)}%" if total else '0%',
        })

    result = pd.DataFrame(rows).sort_values('Total', ascending=False).reset_index(drop=True)

    t = result['Total'].sum()
    v = result['Visited'].sum()
    b = result['Booking'].sum()
    f = result['Follow Up'].sum()
    n = result['Not Interested'].sum()
    grand = {
        'Doctor':         'Grand Total',
        'Total':          t,
        'Visited':        v,
        'Visit %':        f"{round(v/t*100)}%" if t else '0%',
        'Booking':        b,
        'Bkg %':          f"{round(b/t*100)}%" if t else '0%',
        'Follow Up':      f,
        'FU %':           f"{round(f/t*100)}%" if t else '0%',
        'Not Interested': n,
        'NI %':           f"{round(n/t*100)}%" if t else '0%',
    }
    return pd.concat([result, pd.DataFrame([grand])], ignore_index=True)

# ── Excel helpers ─────────────────────────────────────────────────────────────

def hex_fill(code):
    return PatternFill('solid', fgColor=code)

def thin_border():
    s = Side(style='thin', color=COLORS['border'])
    return Border(left=s, right=s, top=s, bottom=s)

def visit_pct_fill(val_str):
    try:
        v = int(val_str.replace('%', ''))
    except Exception:
        return None
    if v >= 50:  return hex_fill(COLORS['green'])
    if v >= 35:  return hex_fill(COLORS['yellow'])
    if v >= 20:  return hex_fill(COLORS['orange'])
    return hex_fill(COLORS['red'])

def ni_pct_fill(val_str):
    try:
        v = int(val_str.replace('%', ''))
    except Exception:
        return None
    if v >= 35:  return hex_fill(COLORS['red'])
    if v >= 25:  return hex_fill(COLORS['orange'])
    if v >= 15:  return hex_fill(COLORS['yellow'])
    return hex_fill(COLORS['green'])

# ── Write one sheet ───────────────────────────────────────────────────────────

def write_sheet(wb, df, sheet_title, tab_label):
    ws = wb.create_sheet(tab_label)

    # Title row
    ws.merge_cells(f'A1:{get_column_letter(len(COLUMNS))}1')
    tc = ws['A1']
    tc.value     = sheet_title
    tc.font      = Font(name='Calibri', bold=True, size=14, color=COLORS['header_fg'])
    tc.fill      = hex_fill(COLORS['header_bg'])
    tc.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 32

    ws.row_dimensions[2].height = 6

    # Column headers
    for c_idx, col in enumerate(COLUMNS, 1):
        cell = ws.cell(row=3, column=c_idx, value=col)
        cell.font      = Font(name='Calibri', bold=True, size=11, color=COLORS['header_fg'])
        cell.fill      = hex_fill(COLORS['subheader_bg'])
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border    = thin_border()
    ws.row_dimensions[3].height = 28

    # Data rows
    for r_idx, row in df.iterrows():
        excel_row = r_idx + 4
        is_total  = row['Doctor'] == 'Grand Total'
        is_alt    = r_idx % 2 == 1

        base_fill = (hex_fill(COLORS['total_bg']) if is_total else
                     hex_fill(COLORS['row_alt'])  if is_alt  else
                     hex_fill(COLORS['row_white']))

        for c_idx, col in enumerate(COLUMNS, 1):
            val  = row[col]
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.border    = thin_border()
            cell.alignment = Alignment(horizontal='left' if c_idx == 1 else 'center',
                                       vertical='center', wrap_text=True)

            if col == 'Visit %':
                fill = visit_pct_fill(str(val))
                cell.fill = fill or base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total,
                                 color='FFFFFF' if fill else (COLORS['total_fg'] if is_total else '000000'))
            elif col == 'NI %':
                fill = ni_pct_fill(str(val))
                cell.fill = fill or base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total,
                                 color='FFFFFF' if fill else (COLORS['total_fg'] if is_total else '000000'))
            elif col == 'Bkg %':
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total, color='00B0F0')
            elif col == 'FU %':
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total, color='E36C09')
            elif col == 'Visited':
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total, color='00B050')
            elif col == 'Booking':
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total, color='00B0F0')
            elif col == 'Follow Up':
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total, color='E36C09')
            elif col == 'Not Interested':
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total, color='C00000')
            else:
                cell.fill = base_fill
                cell.font = Font(name='Calibri', size=11, bold=is_total,
                                 color=COLORS['total_fg'] if is_total else '000000')

        ws.row_dimensions[excel_row].height = 22

    for c_idx, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = 'B4'

# ── Main ──────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    print(f"Fetching data: {START_DATE} to {END_DATE}")
    df_raw = fetch_data()
    print(f"Total rows: {len(df_raw)}")
    print(f"IPD rows  : {len(df_raw[df_raw['workflow_type']=='ipd'])}")
    print(f"OPD rows  : {len(df_raw[df_raw['workflow_type']=='opd'])}")
    print()

    df_ipd = aggregate(df_raw[df_raw['workflow_type'] == 'ipd'])
    df_opd = aggregate(df_raw[df_raw['workflow_type'] == 'opd'])

    print("=== IPD ===")
    print(df_ipd.to_string(index=False))
    print()
    print("=== OPD ===")
    print(df_opd.to_string(index=False))
    print()

    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    write_sheet(
        wb, df_ipd,
        'Doctor-wise  |  IPD Appointment Engagement  |  May 2026',
        'IPD — Doctor-wise',
    )
    write_sheet(
        wb, df_opd,
        'Doctor-wise  |  OPD Appointment Engagement  |  May 2026',
        'OPD — Doctor-wise',
    )

    wb.save(OUTPUT_FILE)
    print(f"Saved: {OUTPUT_FILE}")
