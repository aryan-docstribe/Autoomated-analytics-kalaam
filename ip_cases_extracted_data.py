"""
Reads 'IP Cases Continental For prompt testing.xlsx', maps each patient_id to
the DB, pulls the extracted_data from the prescription linked to their
ip_admission (ipd) visit_action, and writes a new Excel with an added
'extracted_data' column containing the full JSON.

Selection rule for extracted_data:
  - Join: visits_actions (action_type='ip_admission', workflow_type='ipd')
          → patient_visits → prescriptions
  - If a patient has multiple ip_admission tasks (multiple visits), pick the one
    from the most recent visit_date.
  - Fallback: if no ip_admission task found, try any prescription on any visit
    for that patient that has a non-null extracted_data, again most recent.
"""

import os
import re
import json
import psycopg2
import psycopg2.extras
import pandas as pd
from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

INPUT_FILE  = "IP Cases Continental For prompt testing.xlsx"
OUTPUT_FILE = "IP_Cases_With_Extracted_Data.xlsx"


# ── DB ────────────────────────────────────────────────────────────────────────

def get_db_connection():
    import socket
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"DB not reachable: {e}") from e
    kw = dict(host=host, database=os.getenv('DB_NAME'),
              user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
              port=port, connect_timeout=timeout)
    if sslmode:
        kw['sslmode'] = sslmode
    return psycopg2.connect(**kw)


# ── Parse input Excel ─────────────────────────────────────────────────────────

def parse_input_excel(path):
    """Return list of dicts: patient_id, client_uhid, doctor, department."""
    df_raw = pd.read_excel(path, header=None)
    uuid_re = re.compile(r'^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$', re.I)
    patients = []
    for _, row in df_raw.iterrows():
        val = str(row[0]).strip() if pd.notna(row[0]) else ''
        if uuid_re.match(val):
            patients.append({
                'patient_id':  val,
                'client_uhid': str(row[1]).strip() if pd.notna(row[1]) else '',
                'doctor':      str(row[2]).strip() if pd.notna(row[2]) else '',
                'department':  str(row[3]).strip() if pd.notna(row[3]) else '',
            })
    return patients


# ── Fetch extracted_data from DB ──────────────────────────────────────────────

FETCH_SQL = """
WITH ip_prescriptions AS (
    -- Priority 1: prescription linked via an ip_admission (ipd) visits_action
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id::text                  AS patient_id,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.extraction_method,
        'ip_admission_task'                  AS source
    FROM visits_actions va
    JOIN patient_visits pv ON pv.id = va.visit_id
    JOIN prescriptions  pr ON pr.id = pv.prescription_id
    WHERE va.patient_id = ANY(%s::uuid[])
      AND va.action_type   = 'ip_admission'
      AND va.workflow_type = 'ipd'
      AND pr.extracted_data IS NOT NULL
    ORDER BY va.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
),
fallback_prescriptions AS (
    -- Fallback: most recent prescription for the patient with extracted_data
    SELECT DISTINCT ON (pv.patient_id)
        pv.patient_id::text                  AS patient_id,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.extraction_method,
        'fallback_latest_prescription'       AS source
    FROM patient_visits pv
    JOIN prescriptions pr ON pr.id = pv.prescription_id
    WHERE pv.patient_id = ANY(%s::uuid[])
      AND pr.extracted_data IS NOT NULL
    ORDER BY pv.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
)
SELECT
    COALESCE(ip.patient_id,  fb.patient_id)          AS patient_id,
    COALESCE(ip.extracted_data, fb.extracted_data)   AS extracted_data,
    COALESCE(ip.ip_admission_advised, fb.ip_admission_advised) AS ip_admission_advised,
    COALESCE(ip.extraction_method, fb.extraction_method)       AS extraction_method,
    COALESCE(ip.source, fb.source)                   AS source
FROM fallback_prescriptions fb
LEFT JOIN ip_prescriptions ip USING (patient_id)
ORDER BY patient_id;
"""


def fetch_extracted_data(patient_ids):
    """Returns dict: patient_id -> {extracted_data, ip_admission_advised, extraction_method, source}"""
    result = {}
    with get_db_connection() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(FETCH_SQL, (patient_ids, patient_ids))
            for row in cur.fetchall():
                pid = row['patient_id']
                result[pid] = {
                    'extracted_data':       row['extracted_data'],
                    'ip_admission_advised': row['ip_admission_advised'],
                    'extraction_method':    row['extraction_method'],
                    'source':               row['source'],
                }
    return result


# ── Style helper ──────────────────────────────────────────────────────────────

COLORS = {
    'dark_blue':  '1F4E78',
    'light_blue': 'D6E4F5',
    'header_bg':  '2E75B6',
    'white':      'FFFFFF',
    'black':      '000000',
    'gray':       'D9D9D9',
    'row_alt':    'F2F7FF',
    'found_bg':   'E2EFDA',
    'missing_bg': 'FCE4D6',
    'green':      '70AD47',
    'orange':     'FFC000',
    'dept_band':  '305496',
}


def cell_style(cell, bg=None, fc='000000', bold=False, ah='left', wrap=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=wrap)
    thin = Side(style='thin')
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


# ── Build output Excel ────────────────────────────────────────────────────────

def build_excel(patients, extracted_map, output_path):
    from openpyxl import Workbook
    wb = Workbook()

    # ── Sheet 1: Full data with extracted_data column ────────────────────────
    ws = wb.active
    ws.title = "IP Cases + Extracted Data"

    headers = ['Patient ID', 'Client UHID', 'Doctor', 'Department',
               'IP Admission Advised', 'Extraction Method', 'Source', 'extracted_data (JSON)']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = "IP Cases Continental — With Extracted Data"
    cell_style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 30

    # Header row
    for ci, h in enumerate(headers, 1):
        cell_style(ws.cell(row=2, column=ci, value=h),
                   bg=COLORS['header_bg'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 28

    # Column widths
    col_widths = [38, 16, 30, 22, 20, 22, 30, 100]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Track stats
    found = 0
    missing = 0
    dept_order = []
    seen_depts = set()
    for p in patients:
        if p['department'] not in seen_depts:
            dept_order.append(p['department'])
            seen_depts.add(p['department'])

    row = 3
    current_dept = None

    for p in patients:
        pid = p['patient_id']
        dept = p['department']

        # Department band row
        if dept != current_dept:
            current_dept = dept
            ws.merge_cells(f'A{row}:{last_col}{row}')
            ws[f'A{row}'] = f"  {dept.upper()}"
            cell_style(ws[f'A{row}'], bg=COLORS['dept_band'], fc=COLORS['white'],
                       bold=True, ah='left', size=12)
            ws.row_dimensions[row].height = 24
            row += 1

        # Data
        info = extracted_map.get(pid)
        has_data = info is not None and info.get('extracted_data') is not None

        if has_data:
            found += 1
            row_bg = COLORS['row_alt']
            ext_json = json.dumps(info['extracted_data'], ensure_ascii=False, indent=2)
            ip_adv    = str(info['ip_admission_advised']) if info['ip_admission_advised'] is not None else ''
            ext_meth  = info['extraction_method'] or ''
            source    = info['source'] or ''
        else:
            missing += 1
            row_bg = COLORS['missing_bg']
            ext_json  = 'NOT FOUND'
            ip_adv    = ''
            ext_meth  = ''
            source    = 'no_prescription_found'

        vals = [pid, p['client_uhid'], p['doctor'], dept,
                ip_adv, ext_meth, source, ext_json]

        for ci, val in enumerate(vals, 1):
            cell = ws.cell(row=row, column=ci, value=val)
            cell_style(cell, bg=row_bg, ah='left')

        ws.row_dimensions[row].height = 18
        row += 1

    # Summary footer
    row += 1
    ws.merge_cells(f'A{row}:{last_col}{row}')
    ws[f'A{row}'] = (f"Total: {len(patients)} patients  |  "
                     f"Extracted data found: {found}  |  "
                     f"Not found: {missing}")
    cell_style(ws[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'],
               bold=True, ah='center', size=12)
    ws.row_dimensions[row].height = 24

    ws.freeze_panes = 'A3'

    # ── Sheet 2: Summary stats ───────────────────────────────────────────────
    ws2 = wb.create_sheet("Coverage Summary")

    ws2.merge_cells('A1:D1')
    ws2['A1'] = "Coverage Summary by Department"
    cell_style(ws2['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'],
               bold=True, ah='center', size=13)
    ws2.row_dimensions[1].height = 28

    sum_headers = ['Department', 'Total Patients', 'Extracted Data Found', 'Missing']
    for ci, h in enumerate(sum_headers, 1):
        cell_style(ws2.cell(row=2, column=ci, value=h),
                   bg=COLORS['header_bg'], fc=COLORS['white'], bold=True, ah='center')
    ws2.row_dimensions[2].height = 24

    dept_stats = {}
    for p in patients:
        d = p['department']
        dept_stats.setdefault(d, {'total': 0, 'found': 0})
        dept_stats[d]['total'] += 1
        pid = p['patient_id']
        info = extracted_map.get(pid)
        if info and info.get('extracted_data') is not None:
            dept_stats[d]['found'] += 1

    for ci, w in enumerate([25, 18, 22, 16], 1):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    sr = 3
    for dept in dept_order:
        st = dept_stats[dept]
        miss = st['total'] - st['found']
        bg = COLORS['found_bg'] if miss == 0 else COLORS['missing_bg']
        for ci, val in enumerate([dept, st['total'], st['found'], miss], 1):
            cell_style(ws2.cell(row=sr, column=ci, value=val), bg=bg, ah='center')
        sr += 1

    # Totals
    for ci, val in enumerate(['TOTAL', len(patients), found, missing], 1):
        cell_style(ws2.cell(row=sr, column=ci, value=val),
                   bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=12)
    ws2.row_dimensions[sr].height = 22
    ws2.freeze_panes = 'A3'

    wb.save(output_path)
    print(f"Saved: {output_path}")
    print(f"  Total patients : {len(patients)}")
    print(f"  Extracted found: {found}")
    print(f"  Missing        : {missing}")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    print(f"Reading {INPUT_FILE}...")
    patients = parse_input_excel(INPUT_FILE)
    print(f"  {len(patients)} patients across {len({p['department'] for p in patients})} departments")

    patient_ids = [p['patient_id'] for p in patients]

    print("Fetching extracted_data from DB...")
    extracted_map = fetch_extracted_data(patient_ids)
    print(f"  DB returned data for {len(extracted_map)} patients")

    build_excel(patients, extracted_map, OUTPUT_FILE)


if __name__ == "__main__":
    main()
