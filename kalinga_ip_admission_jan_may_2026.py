"""
Kalinga-Pilot — IP Admission Tasks (Jan–May 2026)
==================================================
Exports all patients who have an ip_admission task where the advised date
(visits_actions.created_at converted to IST) falls between 01-Jan-2026
and 31-May-2026.

Columns exported:
  Client UHID | Patient Name | Phone | Patient ID | Is Active |
  Doctor Name | Department | Visit Date | Advised Date |
  Task Type | Workflow Status | Workflow Secondary Status |
  Workflow Secondary Sub-Status
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import date
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

START_DATE = date(2026, 1, 1)
END_DATE   = date(2026, 5, 31)


# ── DB ────────────────────────────────────────────────────────────────────────

def get_db_connection():
    host    = os.getenv('DB_HOST', 'localhost')
    port    = os.getenv('DB_PORT', '5432')
    timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"Cannot reach {host}:{port} — {e}") from e
    kw = dict(
        host=host,
        database=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'),
        password=os.getenv('DB_PASSWORD'),
        port=port,
        connect_timeout=timeout,
    )
    if sslmode:
        kw['sslmode'] = sslmode
    return psycopg2.connect(**kw)


# ── Query ─────────────────────────────────────────────────────────────────────

SQL = """
SELECT
    p.client_uhid                                                           AS "Client UHID",
    p.name                                                                  AS "Patient Name",
    p.phone                                                                 AS "Phone",
    p.id::text                                                              AS "Patient ID",
    p.is_active                                                             AS "Is Active",
    COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                   AS "Doctor Name",
    COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                   AS "Department",
    (pv.visit_date  AT TIME ZONE 'Asia/Kolkata')::date                      AS "Visit Date",
    (va.created_at  AT TIME ZONE 'Asia/Kolkata')::date                      AS "Advised Date",
    va.action_type                                                           AS "Task Type",
    va.workflow_status                                                       AS "Workflow Status",
    COALESCE(va.workflow_secondary_status, '')                               AS "Workflow Secondary Status",
    COALESCE(va.workflow_secondary_sub_status, '')                           AS "Workflow Secondary Sub-Status",
    va.follow_up_date::date                                                  AS "Follow Up Date"
FROM public.visits_actions va
JOIN public.patients      p  ON p.id  = va.patient_id
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
WHERE va.action_type = 'ip_admission'
  AND (va.created_at AT TIME ZONE 'Asia/Kolkata')::date
        BETWEEN %(start_date)s AND %(end_date)s
ORDER BY
    (va.created_at AT TIME ZONE 'Asia/Kolkata')::date DESC,
    p.client_uhid,
    p.name;
"""


# ── Excel ─────────────────────────────────────────────────────────────────────

COLORS = {
    'title_bg':  '1F3864',
    'header_bg': '4472C4',
    'alt_row':   'F2F2F2',
    'white':     'FFFFFF',
}

thin       = Side(style='thin')
STD_BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

HEADERS = [
    'Client UHID',
    'Patient Name',
    'Phone',
    'Patient ID',
    'Is Active',
    'Doctor Name',
    'Department',
    'Visit Date',
    'Advised Date',
    'Task Type',
    'Workflow Status',
    'Workflow Secondary Status',
    'Workflow Secondary Sub-Status',
    'Follow Up Date',
]


def _cell(ws, row, col, value='', bg=None, bold=False, fc='000000', ah='left'):
    c = ws.cell(row=row, column=col, value=value)
    if bg:
        c.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    c.font      = Font(name='Calibri', size=11, bold=bold, color=fc)
    c.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=False)
    c.border    = STD_BORDER
    return c


def _auto_width(ws, col_count):
    for col in range(1, col_count + 1):
        max_len = 0
        for row in ws.iter_rows(min_col=col, max_col=col, values_only=False):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col)].width = min(max_len + 4, 50)


def build_excel(df: pd.DataFrame) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "IP Admission Jan-May 2026"

    n_cols   = len(HEADERS)
    last_col = get_column_letter(n_cols)

    # Title row
    ws.merge_cells(f'A1:{last_col}1')
    c = ws.cell(
        row=1, column=1,
        value=(
            f"Kalinga-Pilot  —  IP Admission Tasks  "
            f"(01 Jan 2026 – 31 May 2026)  |  Total: {len(df)}"
        ),
    )
    c.font      = Font(name='Calibri', size=13, bold=True, color=COLORS['white'])
    c.fill      = PatternFill(start_color=COLORS['title_bg'],
                              end_color=COLORS['title_bg'], fill_type='solid')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    # Header row
    for ci, h in enumerate(HEADERS, 1):
        _cell(ws, 2, ci, h, bg=COLORS['header_bg'],
              bold=True, fc=COLORS['white'], ah='center')
    ws.row_dimensions[2].height = 28

    # Data rows
    col_keys = [
        'Client UHID', 'Patient Name', 'Phone', 'Patient ID', 'Is Active',
        'Doctor Name', 'Department', 'Visit Date', 'Advised Date',
        'Task Type', 'Workflow Status', 'Workflow Secondary Status',
        'Workflow Secondary Sub-Status', 'Follow Up Date',
    ]
    center_cols = {5, 8, 9, 10, 11, 12, 13, 14}
    for i, (_, row) in enumerate(df.iterrows(), start=3):
        bg = COLORS['alt_row'] if i % 2 == 0 else None
        for ci, key in enumerate(col_keys, 1):
            v  = str(row[key]) if row[key] is not None and str(row[key]) != 'None' else ''
            ah = 'center' if ci in center_cols else 'left'
            _cell(ws, i, ci, v, bg=bg, ah=ah)

    _auto_width(ws, n_cols)
    ws.freeze_panes = 'A3'
    return wb


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    print(
        f"\nFetching IP admission tasks advised between "
        f"{START_DATE.strftime('%d %b %Y')} and {END_DATE.strftime('%d %b %Y')} "
        f"from kalinga-pilot …\n"
    )

    with get_db_connection() as conn:
        df = pd.read_sql(SQL, conn, params={
            'start_date': START_DATE,
            'end_date':   END_DATE,
        })

    print(f"  Total records found : {len(df)}")

    if df.empty:
        print("No records found. No file written.")
        return

    wb  = build_excel(df)
    out = "Kalinga_IP_Admission_01-Jan-2026_to_31-May-2026.xlsx"
    wb.save(out)
    print(f"\n  Saved: {out}\n")


if __name__ == '__main__':
    main()
