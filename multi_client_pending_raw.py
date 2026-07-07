"""
Multi-Client — Pending Raw Patient Export (IPD + Physio + OPD)
==============================================================
Runs the exact same pending logic as the dashboard summary query but
returns one row per unique patient per task type.

Sheets:
  1. IPD Pending
  2. Physio Pending
  3. OPD Pending

Pending bucket logic (mirrors the CTE in the original query):

  IPD (action_type = 'ip_admission'):
    new-new   : workflow_status='new', secondary='new',
                created_at <= end_date - 2 days
    follow-up : status IN (follow_up, booking, …), follow_up_date <= end_date - 1 day
    cant-reach: status='new', secondary='couldnt_reach', follow_up_date <= end_date - 1 day

  Physio (action_type = 'physiotherapy'):
    new-new   : same as above but created_at < end_date - 1 day  (strictly less)
    follow-up / cant-reach: same as IPD

  OPD (action_type NOT IN ('ip_admission', 'physiotherapy')):
    new-new   : created_at < end_date - 1 day  (strictly less)
    follow-up / cant-reach: same as IPD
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


# ── Queries ───────────────────────────────────────────────────────────────────

# IPD: new-new uses <= end_date - 2 days  (interval '2 days')
IPD_SQL = """
WITH end_date AS (SELECT %(end_date)s::date AS d),
pending AS (
    SELECT DISTINCT ON (p.client_uhid)
        p.client_uhid,
        p.name                                                                    AS patient_name,
        p.phone,
        p.id::text                                                                AS patient_id,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                     AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                     AS department,
        (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date                         AS visit_date,
        va.action_type,
        va.workflow_status,
        va.workflow_secondary_status,
        va.workflow_secondary_sub_status,
        va.follow_up_date,
        (va.created_at AT TIME ZONE 'Asia/Kolkata')::date                         AS created_date_ist,
        TRIM(CONCAT(COALESCE(u.first_name,''), ' ', COALESCE(u.last_name,'')))    AS agent_name,
        LOWER(COALESCE(u.email, ''))                                               AS agent_email,
        CASE
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'new'
                THEN 'new_new'
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach'
                THEN 'couldnt_reach'
            ELSE 'follow_up'
        END                                                                        AS pending_bucket
    FROM public.visits_actions va
    JOIN public.patients p ON p.id = va.patient_id AND p.is_active = TRUE
    LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
    LEFT JOIN public.users u ON u.id = va.agent_id,
    end_date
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
    ORDER BY p.client_uhid, department, doctor_name
)
SELECT * FROM pending ORDER BY department, doctor_name, patient_name;
"""

# Physio: new-new uses < end_date - 1 day  (strictly less, interval '1 day')
PHYSIO_SQL = """
WITH end_date AS (SELECT %(end_date)s::date AS d),
pending AS (
    SELECT DISTINCT ON (p.client_uhid)
        p.client_uhid,
        p.name                                                                    AS patient_name,
        p.phone,
        p.id::text                                                                AS patient_id,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                     AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                     AS department,
        (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date                         AS visit_date,
        va.action_type,
        va.workflow_status,
        va.workflow_secondary_status,
        va.workflow_secondary_sub_status,
        va.follow_up_date,
        (va.created_at AT TIME ZONE 'Asia/Kolkata')::date                         AS created_date_ist,
        TRIM(CONCAT(COALESCE(u.first_name,''), ' ', COALESCE(u.last_name,'')))    AS agent_name,
        LOWER(COALESCE(u.email, ''))                                               AS agent_email,
        CASE
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'new'
                THEN 'new_new'
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach'
                THEN 'couldnt_reach'
            ELSE 'follow_up'
        END                                                                        AS pending_bucket
    FROM public.visits_actions va
    JOIN public.patients p ON p.id = va.patient_id AND p.is_active = TRUE
    LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
    LEFT JOIN public.users u ON u.id = va.agent_id,
    end_date
    WHERE va.action_type = 'physiotherapy'
      AND va.workflow_status NOT IN ('not_advised', 'not_interested')
      AND COALESCE(va.workflow_secondary_sub_status, '') != 'closed_inquiry'
      AND va.agent_id IS NOT NULL
      AND (
          (va.workflow_status = 'new' AND va.workflow_secondary_status = 'new'
           AND (va.created_at AT TIME ZONE 'Asia/Kolkata')::date < end_date.d - INTERVAL '1 day')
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
    ORDER BY p.client_uhid, department, doctor_name
)
SELECT * FROM pending ORDER BY department, doctor_name, patient_name;
"""

# OPD: all action_types except ip_admission and physiotherapy
# new-new uses < end_date - 1 day (strictly less)
OPD_SQL = """
WITH end_date AS (SELECT %(end_date)s::date AS d),
pending AS (
    SELECT DISTINCT ON (p.client_uhid)
        p.client_uhid,
        p.name                                                                    AS patient_name,
        p.phone,
        p.id::text                                                                AS patient_id,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                     AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                     AS department,
        (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date                         AS visit_date,
        va.action_type,
        va.workflow_status,
        va.workflow_secondary_status,
        va.workflow_secondary_sub_status,
        va.follow_up_date,
        (va.created_at AT TIME ZONE 'Asia/Kolkata')::date                         AS created_date_ist,
        TRIM(CONCAT(COALESCE(u.first_name,''), ' ', COALESCE(u.last_name,'')))    AS agent_name,
        LOWER(COALESCE(u.email, ''))                                               AS agent_email,
        CASE
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'new'
                THEN 'new_new'
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach'
                THEN 'couldnt_reach'
            ELSE 'follow_up'
        END                                                                        AS pending_bucket
    FROM public.visits_actions va
    JOIN public.patients p ON p.id = va.patient_id AND p.is_active = TRUE
    LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
    LEFT JOIN public.users u ON u.id = va.agent_id,
    end_date
    WHERE va.action_type NOT IN ('ip_admission', 'physiotherapy')
      AND va.workflow_status NOT IN ('not_advised', 'not_interested')
      AND COALESCE(va.workflow_secondary_sub_status, '') != 'closed_inquiry'
      AND va.agent_id IS NOT NULL
      AND (
          (va.workflow_status = 'new' AND va.workflow_secondary_status = 'new'
           AND (va.created_at AT TIME ZONE 'Asia/Kolkata')::date < end_date.d - INTERVAL '1 day')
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
    ORDER BY p.client_uhid, department, doctor_name
)
SELECT * FROM pending ORDER BY department, doctor_name, patient_name;
"""


# ── Excel helpers ─────────────────────────────────────────────────────────────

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
    'Action Type',
    'Workflow Status',
    'Workflow Secondary Status',
    'Workflow Sub-Status',
    'Follow-up Date',
    'Created Date (IST)',
    'Agent Name',
    'Agent Email',
    'Pending Bucket',
]

COL_FIELDS = [
    'client_uhid', 'patient_name', 'phone', 'patient_id',
    'doctor_name', 'department', 'visit_date', 'action_type',
    'workflow_status', 'workflow_secondary_status',
    'workflow_secondary_sub_status', 'follow_up_date',
    'created_date_ist', 'agent_name', 'agent_email', 'pending_bucket',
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


def build_sheet(wb: Workbook, sheet_name: str, df: pd.DataFrame, end_date: date):
    ws = wb.create_sheet(sheet_name)
    n_cols   = len(HEADERS)
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    c = ws.cell(row=1, column=1,
                value=f"{sheet_name}  —  as of {end_date.strftime('%d %b %Y')}  (Total: {len(df)})")
    c.font      = Font(name='Calibri', size=13, bold=True, color=COLORS['white'])
    c.fill      = PatternFill(start_color=COLORS['title_bg'],
                              end_color=COLORS['title_bg'], fill_type='solid')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    # Headers
    for ci, h in enumerate(HEADERS, 1):
        _cell(ws, 2, ci, h, bg=COLORS['header_bg'], bold=True, fc=COLORS['white'], ah='center')
    ws.row_dimensions[2].height = 28

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        _cell(ws, 3, 1, "No pending patients found.", bg='FCE4D6', bold=True)
        _auto_width(ws, n_cols)
        ws.freeze_panes = 'A3'
        return

    for i, row in enumerate(df.itertuples(index=False), start=3):
        bg = COLORS['alt_row'] if i % 2 == 0 else None
        for ci, field in enumerate(COL_FIELDS, 1):
            val = getattr(row, field, '')
            val = '' if val is None or (isinstance(val, float) and str(val) == 'nan') else val
            # date objects: render as string
            if hasattr(val, 'strftime'):
                val = str(val)
            align = 'center' if field in (
                'visit_date', 'follow_up_date', 'created_date_ist',
                'workflow_status', 'workflow_secondary_status',
                'workflow_secondary_sub_status', 'pending_bucket', 'action_type'
            ) else 'left'
            _cell(ws, i, ci, val, bg=bg, ah=align)

    _auto_width(ws, n_cols)
    ws.freeze_panes = 'A3'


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
    print(f"\nFetching pending patients as of {end_date.strftime('%d-%m-%Y')} ...\n")

    with get_db_connection() as conn:
        ipd_df    = pd.read_sql(IPD_SQL,    conn, params={'end_date': end_date})
        physio_df = pd.read_sql(PHYSIO_SQL, conn, params={'end_date': end_date})
        opd_df    = pd.read_sql(OPD_SQL,    conn, params={'end_date': end_date})

    print(f"  IPD    pending : {len(ipd_df)}")
    print(f"  Physio pending : {len(physio_df)}")
    print(f"  OPD    pending : {len(opd_df)}")

    wb = Workbook()
    wb.remove(wb.active)

    build_sheet(wb, "IPD Pending",    ipd_df,    end_date)
    build_sheet(wb, "Physio Pending", physio_df, end_date)
    build_sheet(wb, "OPD Pending",    opd_df,    end_date)

    out = f"All_Pending_Raw_{end_date.strftime('%d-%m-%Y')}.xlsx"
    wb.save(out)
    print(f"\nSaved: {out}")


if __name__ == '__main__':
    main()
