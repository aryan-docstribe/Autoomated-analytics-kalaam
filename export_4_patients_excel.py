import os, json, psycopg2, psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv(dotenv_path=".env")

PATIENT_IDS = [
    'f09e6da0-b8d6-4734-981d-64883d913bb5',
    '762102f8-782e-4c3e-8c86-e231949d1a90',
    '4fa47226-6152-4fa2-96ff-4c0268c48e89',
    'd399d1ae-9508-4ac5-9d55-2c35c9bfced1',
]

OUTPUT_FILE = "4_Patients_Extracted_Data.xlsx"

SQL = """
WITH ip_prescriptions AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id::text AS patient_id,
        p.client_uhid,
        p.name              AS patient_name,
        pv.doctor_name,
        pv.department,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.extraction_method,
        'ip_admission_task' AS source
    FROM visits_actions va
    JOIN patient_visits pv ON pv.id  = va.visit_id
    JOIN prescriptions  pr ON pr.id  = pv.prescription_id
    JOIN patients        p ON  p.id  = va.patient_id
    WHERE va.patient_id  = ANY(%s::uuid[])
      AND va.action_type   = 'ip_admission'
      AND va.workflow_type = 'ipd'
      AND pr.extracted_data IS NOT NULL
    ORDER BY va.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
),
fallback AS (
    SELECT DISTINCT ON (pv.patient_id)
        pv.patient_id::text AS patient_id,
        p.client_uhid,
        p.name              AS patient_name,
        pv.doctor_name,
        pv.department,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.extraction_method,
        'fallback_latest_prescription' AS source
    FROM patient_visits pv
    JOIN prescriptions pr ON pr.id = pv.prescription_id
    JOIN patients       p ON  p.id = pv.patient_id
    WHERE pv.patient_id = ANY(%s::uuid[])
      AND pr.extracted_data IS NOT NULL
    ORDER BY pv.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
)
SELECT
    COALESCE(ip.patient_id,           fb.patient_id)          AS patient_id,
    COALESCE(ip.client_uhid,          fb.client_uhid)         AS client_uhid,
    COALESCE(ip.patient_name,         fb.patient_name)        AS patient_name,
    COALESCE(ip.doctor_name,          fb.doctor_name)         AS doctor_name,
    COALESCE(ip.department,           fb.department)          AS department,
    COALESCE(ip.extracted_data,       fb.extracted_data)      AS extracted_data,
    COALESCE(ip.ip_admission_advised, fb.ip_admission_advised)AS ip_admission_advised,
    COALESCE(ip.extraction_method,    fb.extraction_method)   AS extraction_method,
    COALESCE(ip.source,               fb.source)              AS source
FROM fallback fb
LEFT JOIN ip_prescriptions ip USING (patient_id)
ORDER BY patient_id;
"""

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'),
    database=os.getenv('DB_NAME'),
    user=os.getenv('DB_USER'),
    password=os.getenv('DB_PASSWORD'),
    port=os.getenv('DB_PORT', '5432'),
)
with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
    cur.execute(SQL, (PATIENT_IDS, PATIENT_IDS))
    rows = cur.fetchall()
conn.close()
print(f"Fetched {len(rows)} row(s) from DB")

# ── Excel ─────────────────────────────────────────────────────────────────────

COLORS = {
    'dark_blue':  '1F4E78',
    'header_bg':  '2E75B6',
    'white':      'FFFFFF',
    'black':      '000000',
    'row_alt':    'F2F7FF',
    'missing_bg': 'FCE4D6',
}

def thin_border():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def cell_style(cell, bg=None, fc='000000', bold=False, ah='left', wrap=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=wrap)
    cell.border = thin_border()

wb = Workbook()
ws = wb.active
ws.title = "Patient Extracted Data"

HEADERS = [
    'Patient ID', 'Client UHID', 'Patient Name',
    'Doctor', 'Department',
    'IP Admission Advised', 'Extraction Method', 'Source',
    'extracted_data (JSON)',
]
n_cols = len(HEADERS)
last_col = get_column_letter(n_cols)

# Title row
ws.merge_cells(f'A1:{last_col}1')
ws['A1'] = "Continental Pilot — Patient Extracted Data"
cell_style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'],
           bold=True, ah='center', size=13)
ws.row_dimensions[1].height = 30

# Header row
for ci, h in enumerate(HEADERS, 1):
    cell_style(ws.cell(row=2, column=ci, value=h),
               bg=COLORS['header_bg'], fc=COLORS['white'], bold=True, ah='center')
ws.row_dimensions[2].height = 26

# Column widths
COL_WIDTHS = [38, 16, 28, 32, 26, 20, 22, 30, 120]
for i, w in enumerate(COL_WIDTHS, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# Data rows
for ri, row in enumerate(rows, start=3):
    bg = COLORS['row_alt'] if ri % 2 == 0 else COLORS['white']
    ed = row['extracted_data']
    has_data = ed is not None

    if not has_data:
        bg = COLORS['missing_bg']

    vals = [
        row['patient_id'],
        row['client_uhid'],
        row['patient_name'],
        row['doctor_name'],
        row['department'],
        str(row['ip_admission_advised']) if row['ip_admission_advised'] is not None else '',
        row['extraction_method'] or '',
        row['source'] or '',
        json.dumps(ed, ensure_ascii=False, indent=2) if has_data else 'NOT FOUND',
    ]
    for ci, val in enumerate(vals, 1):
        cell = ws.cell(row=ri, column=ci, value=val)
        cell_style(cell, bg=bg, ah='left')
    ws.row_dimensions[ri].height = 18

ws.freeze_panes = 'A3'
wb.save(OUTPUT_FILE)
print(f"Saved: {OUTPUT_FILE}")
