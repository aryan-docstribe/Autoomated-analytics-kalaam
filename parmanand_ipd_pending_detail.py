"""
Parmanand — IPD Pending Patients Detail Export
===============================================
Fetches all individual patients in the IPD pending bucket (same logic as
the ipd_pending CTE in the dashboard query) and exports a patient-level
Excel with:
  Client UHID | Patient Name | Phone | Patient ID | Doctor Name |
  Department  | Workflow Status | Workflow Secondary Sub-Status
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, date
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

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
    kw = dict(host=host, database=os.getenv('DB_NAME'),
              user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
              port=port, connect_timeout=timeout)
    if sslmode:
        kw['sslmode'] = sslmode
    return psycopg2.connect(**kw)


# ── Query ─────────────────────────────────────────────────────────────────────

IPD_DETAIL_SQL = """
WITH end_date AS (SELECT %(end_date)s::date AS d),
pending_actions AS (
    SELECT
        va.patient_id,
        va.visit_id,
        va.workflow_status,
        va.workflow_secondary_sub_status,
        va.created_at,
        ROW_NUMBER() OVER (
            PARTITION BY va.patient_id
            ORDER BY va.created_at DESC
        ) AS rn
    FROM public.visits_actions va, end_date
    WHERE va.action_type = 'ip_admission'
      AND va.workflow_status NOT IN ('not_advised', 'not_interested')
      AND COALESCE(va.workflow_secondary_sub_status, '') != 'closed_inquiry'
      AND va.agent_id IS NOT NULL
      AND (
          (va.workflow_status = 'new' AND va.workflow_secondary_status = 'new'
           AND (va.created_at AT TIME ZONE 'Asia/Kolkata')::date <= end_date.d - INTERVAL '2 days')
          OR
          (va.workflow_status IN ('follow_up','booking','insurance_loan_pending',
                                   'waiting_for_doctor_reports','second_opinion','cost_help')
           AND va.follow_up_date IS NOT NULL
           AND va.follow_up_date <= end_date.d - INTERVAL '1 day')
          OR
          (va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach'
           AND va.follow_up_date IS NOT NULL
           AND va.follow_up_date <= end_date.d - INTERVAL '1 day')
      )
),
deduped AS (
    SELECT * FROM pending_actions WHERE rn = 1
)
SELECT DISTINCT ON (p.client_uhid)
    p.client_uhid,
    p.name                                                                      AS patient_name,
    p.phone,
    p.id::text                                                                  AS patient_id,
    COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                       AS doctor_name,
    COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                       AS department,
    (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date                           AS visit_date,
    pa.workflow_status,
    COALESCE(pa.workflow_secondary_sub_status, '')                               AS workflow_secondary_sub_status
FROM deduped pa
JOIN public.patients p ON p.id = pa.patient_id AND p.is_active = TRUE
LEFT JOIN public.patient_visits pv ON pv.id = pa.visit_id
ORDER BY p.client_uhid, department, doctor_name, p.name;
"""


# ── Excel ─────────────────────────────────────────────────────────────────────

COLORS = {
    'title_bg':  '1F3864',
    'header_bg': '4472C4',
    'alt_row':   'F2F2F2',
    'white':     'FFFFFF',
    'black':     '000000',
}

thin       = Side(style='thin')
STD_BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

HEADERS = [
    'Client UHID',
    'Patient Name',
    'Phone',
    'Patient ID',
    'Doctor Name',
    'Department',
    'Visit Date',
    'Workflow Status',
    'Workflow Secondary Sub-Status',
]


def _cell(ws, row, col, value='', bg=None, bold=False, fc='000000', ah='left'):
    c = ws.cell(row=row, column=col, value=value)
    if bg:
        c.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    c.font      = Font(name='Calibri', size=11, bold=bold, color=fc)
    c.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=True)
    c.border    = STD_BORDER
    return c


def _auto_width(ws, col_count):
    for col in range(1, col_count + 1):
        max_len = 0
        for row in ws.iter_rows(min_col=col, max_col=col, values_only=False):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col)].width = min(max_len + 4, 45)


def build_excel(df: pd.DataFrame, end_date: date) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "IPD Pending Patients"

    n_cols   = len(HEADERS)
    last_col = get_column_letter(n_cols)

    # Title row
    ws.merge_cells(f'A1:{last_col}1')
    c = ws.cell(row=1, column=1,
                value=f"IPD Pending Patients  —  as of {end_date.strftime('%d %b %Y')}  "
                      f"(Total: {len(df)})")
    c.font      = Font(name='Calibri', size=13, bold=True, color=COLORS['white'])
    c.fill      = PatternFill(start_color=COLORS['title_bg'],
                              end_color=COLORS['title_bg'], fill_type='solid')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    # Header row
    for ci, h in enumerate(HEADERS, 1):
        _cell(ws, 2, ci, h, bg=COLORS['header_bg'], bold=True,
              fc=COLORS['white'], ah='center')
    ws.row_dimensions[2].height = 28

    # Data rows
    for i, row in enumerate(df.itertuples(index=False), start=3):
        bg = COLORS['alt_row'] if i % 2 == 0 else None
        visit_date_val = str(row.visit_date) if row.visit_date else ''
        _cell(ws, i, 1, str(row.client_uhid or ''), bg=bg)
        _cell(ws, i, 2, str(row.patient_name or ''), bg=bg)
        _cell(ws, i, 3, str(row.phone or ''), bg=bg)
        _cell(ws, i, 4, str(row.patient_id or ''), bg=bg)
        _cell(ws, i, 5, str(row.doctor_name or ''), bg=bg)
        _cell(ws, i, 6, str(row.department or ''), bg=bg)
        _cell(ws, i, 7, visit_date_val, bg=bg, ah='center')
        _cell(ws, i, 8, str(row.workflow_status or ''), bg=bg, ah='center')
        _cell(ws, i, 9, str(row.workflow_secondary_sub_status or ''), bg=bg, ah='center')

    _auto_width(ws, n_cols)
    ws.freeze_panes = 'A3'
    return wb


# ── Main ──────────────────────────────────────────────────────────────────────

def get_date_input() -> date:
    while True:
        try:
            s = input("Enter END date (DD-MM-YYYY) [default: today]: ").strip()
            if not s:
                return date.today()
            return datetime.strptime(s, "%d-%m-%Y").date()
        except ValueError:
            print("Invalid format. Use DD-MM-YYYY.\n")


def main():
    end_date = get_date_input()
    print(f"\nFetching IPD pending patients as of {end_date.strftime('%d-%m-%Y')} ...\n")

    with get_db_connection() as conn:
        df = pd.read_sql(IPD_DETAIL_SQL, conn, params={'end_date': end_date})

    print(f"  Total IPD pending patients : {len(df)}")

    if df.empty:
        print("No pending IPD patients found. No file written.")
        return

    wb  = build_excel(df, end_date)
    out = f"Parmanand_IPD_Pending_{end_date.strftime('%d-%m-%Y')}.xlsx"
    wb.save(out)
    print(f"\nSaved: {out}")


if __name__ == '__main__':
    main()
