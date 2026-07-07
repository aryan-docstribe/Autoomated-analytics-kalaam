"""
Export NEW bucket patients — Continental Pilot DB

Filters:
  - patients.status = 'new'  (or workflow_status = 'new')
  - LIMIT 200

Columns:
  Patient ID | Patient Name | Department | Doctor Name | Visit Date | Remarks
"""

import os
import socket
import psycopg2
import psycopg2.extras
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()


# ── DB connection ──────────────────────────────────────────────────────────────

def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        with socket.create_connection((host, int(port)), timeout=connect_timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"DB not reachable: host={host}, port={port}: {e}") from e
    conn_kwargs = {
        'host': host,
        'database': os.getenv('DB_NAME'),
        'user': os.getenv('DB_USER'),
        'password': os.getenv('DB_PASSWORD'),
        'port': port,
        'connect_timeout': connect_timeout,
    }
    if sslmode:
        conn_kwargs['sslmode'] = sslmode
    return psycopg2.connect(**conn_kwargs)


# ── Query ──────────────────────────────────────────────────────────────────────

SQL = """
WITH latest_visit AS (
    SELECT DISTINCT ON (patient_id)
        patient_id,
        doctor_name,
        department,
        visit_date
    FROM public.patient_visits
    ORDER BY patient_id, visit_date DESC NULLS LAST
),
latest_call AS (
    SELECT DISTINCT ON (patient_id)
        patient_id,
        remarks
    FROM public.call_history
    ORDER BY patient_id, created_at DESC NULLS LAST
)
SELECT
    COALESCE(p.client_uhid, p.uhid, p.id::text)    AS patient_id,
    p.name                                          AS patient_name,
    COALESCE(lv.department, '')                     AS department,
    COALESCE(lv.doctor_name, '')                    AS doctor_name,
    lv.visit_date,
    COALESCE(p.phone, '')                           AS phone,
    COALESCE(lc.remarks, '')                        AS remarks
FROM public.patients p
LEFT JOIN latest_visit lv ON lv.patient_id = p.id
LEFT JOIN latest_call  lc ON lc.patient_id = p.id
WHERE p.workflow_status = 'new'
  AND lv.visit_date >= '2026-06-10'
  AND lv.visit_date <  '2026-06-21'
ORDER BY lv.visit_date DESC NULLS LAST, p.name ASC;
"""


# ── Excel styling ──────────────────────────────────────────────────────────────

HEADER_BG    = '1F3864'
HEADER_FC    = 'FFFFFF'
ALT_BG       = 'E8EEFF'
BORDER_COLOR = 'B0B0B0'

HEADERS = [
    'Patient ID',
    'Patient Name',
    'Department',
    'Doctor Name',
    'Visit Date',
    'Phone',
    'Remarks',
]

COL_WIDTHS = [20, 28, 24, 28, 16, 16, 50]


def thin_border():
    s = Side(style='thin', color=BORDER_COLOR)
    return Border(left=s, right=s, top=s, bottom=s)


def header_cell(cell, value):
    cell.value = value
    cell.font = Font(name='Calibri', bold=True, size=11, color=HEADER_FC)
    cell.fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type='solid')
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = thin_border()


def data_cell(cell, value, alt=False, halign='left'):
    cell.value = value
    bg = ALT_BG if alt else 'FFFFFF'
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=10)
    cell.alignment = Alignment(horizontal=halign, vertical='center', wrap_text=True)
    cell.border = thin_border()


def fmt_date(val):
    if val is None:
        return ''
    if hasattr(val, 'strftime'):
        return val.strftime('%d-%b-%Y')
    return str(val)


# ── Main ───────────────────────────────────────────────────────────────────────

def run():
    print("Connecting to DB…")
    conn = get_db_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            print("Running query…")
            cur.execute(SQL)
            rows = cur.fetchall()
    finally:
        conn.close()

    print(f"Fetched {len(rows)} patients (status=new, workflow_status=new).")

    wb = Workbook()
    ws = wb.active
    ws.title = 'New Status Patients'
    ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 32

    # Title row
    ws.insert_rows(1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))
    title_cell = ws['A1']
    title_cell.value = (
        f"New Status Patients — All Records | "
        f"Generated: {datetime.now().strftime('%d-%b-%Y %H:%M')}"
    )
    title_cell.font = Font(name='Calibri', bold=True, size=12, color=HEADER_FC)
    title_cell.fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type='solid')
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    # Header row
    for col_idx, (hdr, width) in enumerate(zip(HEADERS, COL_WIDTHS), start=1):
        header_cell(ws.cell(row=2, column=col_idx), hdr)
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[2].height = 28

    # Data rows
    haligns = ['center', 'left', 'left', 'left', 'center', 'center', 'left']
    for row_idx, r in enumerate(rows, start=3):
        alt = (row_idx % 2 == 0)
        values = [
            r['patient_id'] or '',
            r['patient_name'] or '',
            r['department'] or '',
            r['doctor_name'] or '',
            fmt_date(r['visit_date']),
            r['phone'] or '',
            r['remarks'] or '',
        ]
        for col_idx, (val, halign) in enumerate(zip(values, haligns), start=1):
            data_cell(ws.cell(row=row_idx, column=col_idx), val, alt=alt, halign=halign)
        ws.row_dimensions[row_idx].height = 18

    ws.freeze_panes = 'A3'
    ws.auto_filter.ref = f"A2:{get_column_letter(len(HEADERS))}{max(2, len(rows) + 2)}"

    out_file = f"New_Status_Patients_{datetime.now().strftime('%d-%b-%Y_%H%M%S')}.xlsx"
    wb.save(out_file)
    print(f"Saved: {out_file}")


if __name__ == '__main__':
    run()
