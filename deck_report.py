r"""
Deck Report Generator
=====================
Generates a date-filtered Excel deck (date range chosen by the user) with:

  Sheet 1 : Opportunities Captured          (visit-level tasks, is_active=true,
                                              count by every available task_type)
  Sheet 2 : Prescription Upload Trend        (day-wise total uploads)
  Sheet 3 : User-wise Prescription Trend     (uploader x day pivot)
  Sheet 4 : Outreach Trend                   (day-wise total outreaches +
                                              counsellor x day pivot)
  Sheet 5 : IP Admission Opportunities       (IPD Opportunities funnel,
                                              final_status counts, is_active=true)
  Sheet 6+: Not Interested - <Action>        (one per action type: IPD,
                                              Procedure, Radiology, Lab Test,
                                              Follow Up) with
                                              UHID / Name / Doctor / Department / Remarks
  Last    : Not Interested Patients          (overall NI list)

All date handling uses IST date ranges converted to UTC for the timestamptz
columns, mirroring daily_analytics.py.
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, timedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.trendline import Trendline
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.utils import get_column_letter

load_dotenv()

# ---------------------------------------------------------------------------
# Color scheme (kept identical to daily_analytics.py for visual consistency)
# ---------------------------------------------------------------------------
COLORS = {
    'dark_blue': '1F4E78',
    'light_blue': 'D6E4F5',
    'light_blue_2': 'B4C7E7',
    'light_green': 'C6E0B4',
    'green': '70AD47',
    'dark_green': '548235',
    'red': 'C00000',
    'orange': 'FFC000',
    'white': 'FFFFFF',
    'black': '000000',
    'gray': 'D9D9D9',
    'peach': 'FCE4D6',
    'yellow': 'FFF2CC',
}

# Action type -> display name
TASK_TYPE_MAPPING = {
    'ip_admission': 'IP Admission',
    'obstetrics': 'Obstetrics',
    'radiology_test': 'Radiology',
    'lab_test': 'Lab tests',
    'follow_up': 'OPD Follow up',
    'referral': 'Referral',
    'medication': 'Medication',
    'procedure': 'Procedure',
    'vaccination': 'Vaccination',
    'physiotherapy': 'Physiotherapy',
}

# Per-action funnel + Not-Interested sheets, in deck order. Each entry drives
# one Opportunities funnel sheet immediately followed by its NI list sheet.
#   action_type    : visits_actions.action_type to filter on
#   label          : short label used in sheet names / NI title
#   funnel_title    : header text on the funnel sheet
#   visited_label   : row label for the 'visited' count on the funnel
#   conversion_label: the green conversion row label
ACTION_FUNNELS = [
    {
        'action_type': 'ip_admission',
        'label': 'IPD',
        'funnel_title': 'IPD Opportunities',
        'visited_label': 'Admitted',
        'conversion_label': 'Conversion (Admitted / Connected)',
    },
    {
        'action_type': 'procedure',
        'label': 'Procedure',
        'funnel_title': 'Procedure Opportunities',
        'visited_label': 'Visited after Bookings',
        'conversion_label': 'Conversion (Visited / Connected)',
    },
    {
        'action_type': 'radiology_test',
        'label': 'Radiology',
        'funnel_title': 'Radiology Opportunities',
        'visited_label': 'Completed',
        'conversion_label': 'Conversion (Completed / Connected)',
    },
    {
        'action_type': 'lab_test',
        'label': 'Lab Test',
        'funnel_title': 'Lab Test Opportunities',
        'visited_label': 'Completed',
        'conversion_label': 'Conversion (Completed / Connected)',
    },
    {
        'action_type': 'follow_up',
        'label': 'Follow Up',
        'funnel_title': 'OPD Follow Up Opportunities',
        'visited_label': 'Visited after Bookings',
        'conversion_label': 'Conversion (Visited / Connected)',
    },
]


# ===========================================================================
# DB CONNECTION
# ===========================================================================
def get_db_connection():
    """Create and return database connection."""
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        try:
            with socket.create_connection((host, int(port)), timeout=connect_timeout):
                pass
        except OSError as socket_error:
            raise ConnectionError(
                "Database server is not reachable over TCP. "
                f"host={host}, port={port}, timeout={connect_timeout}s. "
                f"Original socket error: {socket_error}"
            ) from socket_error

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
    except Exception as e:
        print(f"Error connecting to database (host={host}, port={port}): {e}")
        raise


def get_date_input():
    """Prompt for START and END date (date-only filter; all centers)."""
    while True:
        try:
            start_str = input("Enter START date (DD-MM-YYYY): ")
            start_date = datetime.strptime(start_str, "%d-%m-%Y").date()
            end_str = input("Enter END date (DD-MM-YYYY): ")
            end_date = datetime.strptime(end_str, "%d-%m-%Y").date()
            if start_date > end_date:
                print("Start date cannot be after end date. Try again.\n")
                continue
            print(f"\nFetching data from {start_date.strftime('%d-%m-%Y')} "
                  f"to {end_date.strftime('%d-%m-%Y')} (all centers)\n")
            return start_date, end_date
        except ValueError:
            print("Invalid date format. Please use DD-MM-YYYY format.\n")


def _ist_window(start_date, end_date):
    """Return (start_dt, end_dt) strings for an IST window, end exclusive."""
    start_dt = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
    end_dt = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
    return start_dt, end_dt


def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False,
                     align_h='left', align_v='center', border=True):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    if border:
        thin = Side(style='thin')
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _pct_int(numerator, denominator):
    if not denominator:
        return 0
    return int(((numerator / denominator) * 100) + 0.5)


# ===========================================================================
# DATA FETCHING
# ===========================================================================
def fetch_opportunities_captured(start_date, end_date):
    """Visit-level distinct tasks (is_active = true), counted by task_type.

    Mirrors the user-provided query: visit-level DISTINCT ON (visit_id,
    task_type), excludes not_advised, filters by IST visit_date window, keeps
    only active patients, then counts rows per task_type.
    """
    conn = None
    try:
        conn = get_db_connection()
        start_dt, end_dt = _ist_window(start_date, end_date)
        query = """
        WITH base AS (
            SELECT
                va.visit_id,
                va.patient_id,
                va.action_type AS task_type,
                CASE
                    WHEN va.workflow_status = 'visited' THEN 1
                    WHEN va.workflow_status = 'booking' THEN 2
                    WHEN va.workflow_status = 'cost_help' THEN 3
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 4
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 5
                    WHEN va.workflow_status = 'fitness_awaited' THEN 6
                    WHEN va.workflow_status = 'on_medications' THEN 7
                    WHEN va.workflow_status = 'second_opinion' THEN 8
                    WHEN va.workflow_status = 'follow_up' THEN 9
                    WHEN va.workflow_status = 'not_interested' THEN 10
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
                    ELSE 12
                END AS priority,
                va.created_at
            FROM public.visits_actions va
            INNER JOIN public.patient_visits pv
                ON va.visit_id = pv.id
            WHERE va.action_type IN (
                'ip_admission', 'obstetrics', 'radiology_test', 'lab_test',
                'follow_up', 'referral', 'medication', 'procedure', 'vaccination'
            )
            AND va.workflow_status <> 'not_advised'
            AND pv.visit_date >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND pv.visit_date < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
        ),
        visit_level_tasks AS (
            SELECT DISTINCT ON (b.visit_id, b.task_type)
                b.visit_id,
                b.patient_id,
                b.task_type
            FROM base b
            ORDER BY
                b.visit_id,
                b.task_type,
                b.priority,
                b.created_at DESC
        )
        SELECT
            t.task_type,
            COUNT(*) AS count
        FROM visit_level_tasks t
        LEFT JOIN public.patients p
               ON t.patient_id = p.id
        WHERE p.is_active = true
        GROUP BY t.task_type
        ORDER BY t.task_type;
        """
        return pd.read_sql(query, conn, params=(start_dt, end_dt))
    finally:
        if conn:
            conn.close()


def fetch_action_opportunities_funnel(start_date, end_date, action_type):
    """Visit-level tasks of one action type (is_active=true) with status, for
    that action's Opportunities funnel sheet. Returns one row per visit-level
    task (column: status)."""
    conn = None
    try:
        conn = get_db_connection()
        start_dt, end_dt = _ist_window(start_date, end_date)
        query = """
        WITH base AS (
            SELECT
                va.visit_id,
                va.patient_id,
                va.action_type AS task_type,
                CASE
                    WHEN va.workflow_status = 'visited' THEN 'visited'
                    WHEN va.workflow_status = 'booking' THEN 'booking'
                    WHEN va.workflow_status = 'cost_help' THEN 'cost_help'
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 'insurance_loan_pending'
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 'waiting_for_doctor_reports'
                    WHEN va.workflow_status = 'fitness_awaited' THEN 'fitness_awaited'
                    WHEN va.workflow_status = 'on_medications' THEN 'on_medications'
                    WHEN va.workflow_status = 'second_opinion' THEN 'second_opinion'
                    WHEN va.workflow_status = 'follow_up' THEN 'follow_up'
                    WHEN va.workflow_status = 'not_interested' THEN 'not_interested'
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach' THEN 'not_connected'
                    ELSE 'pending'
                END AS status,
                CASE
                    WHEN va.workflow_status = 'visited' THEN 1
                    WHEN va.workflow_status = 'booking' THEN 2
                    WHEN va.workflow_status = 'cost_help' THEN 3
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 4
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 5
                    WHEN va.workflow_status = 'fitness_awaited' THEN 6
                    WHEN va.workflow_status = 'on_medications' THEN 7
                    WHEN va.workflow_status = 'second_opinion' THEN 8
                    WHEN va.workflow_status = 'follow_up' THEN 9
                    WHEN va.workflow_status = 'not_interested' THEN 10
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
                    ELSE 12
                END AS priority,
                va.created_at
            FROM public.visits_actions va
            INNER JOIN public.patient_visits pv
                ON va.visit_id = pv.id
            WHERE va.action_type = %s
            AND va.workflow_status <> 'not_advised'
            AND pv.visit_date >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND pv.visit_date < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
        ),
        visit_level_tasks AS (
            SELECT DISTINCT ON (b.visit_id, b.task_type)
                b.visit_id,
                b.patient_id,
                b.task_type,
                b.status
            FROM base b
            ORDER BY
                b.visit_id,
                b.task_type,
                b.priority,
                b.created_at DESC
        )
        SELECT
            t.status
        FROM visit_level_tasks t
        LEFT JOIN public.patients p
               ON t.patient_id = p.id
        WHERE p.is_active = true;
        """
        return pd.read_sql(query, conn, params=(action_type, start_dt, end_dt))
    finally:
        if conn:
            conn.close()


def fetch_daily_prescription_count(start_date, end_date):
    """Day-wise distinct prescription uploads (IST date)."""
    conn = None
    try:
        conn = get_db_connection()
        start_dt, end_dt = _ist_window(start_date, end_date)
        query = """
            SELECT
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date AS prescription_date,
                COUNT(DISTINCT p.id) AS unique_count
            FROM public.prescriptions p
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            GROUP BY (p.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ORDER BY (p.created_at AT TIME ZONE 'Asia/Kolkata')::date ASC;
        """
        return pd.read_sql(query, conn, params=(start_dt, end_dt))
    finally:
        if conn:
            conn.close()


def fetch_uploader_daywise(start_date, end_date):
    """User x day prescription upload counts (uploader from users.first_name)."""
    conn = None
    try:
        conn = get_db_connection()
        start_dt, end_dt = _ist_window(start_date, end_date)
        query = """
            SELECT
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date AS upload_date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown') AS uploader,
                COUNT(DISTINCT p.id) AS prescriptions_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.uploaded_by IS NOT NULL
            GROUP BY
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown')
            ORDER BY upload_date ASC, uploader ASC;
        """
        return pd.read_sql(query, conn, params=(start_dt, end_dt))
    finally:
        if conn:
            conn.close()


def fetch_outreach_daywise(start_date, end_date):
    """Day-wise total outreaches (distinct patients) and counsellor x day
    outreach counts, from call_history. Returns (daily_df, counsellor_day_df)."""
    conn = None
    try:
        conn = get_db_connection()
        daily_query = """
            SELECT
                (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
                COUNT(DISTINCT ch.patient_id) AS outreach
            FROM public.call_history ch
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
            GROUP BY (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ORDER BY (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date ASC;
        """
        counsellor_query = """
            SELECT
                (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), u.email, 'Unknown') AS counsellor,
                COUNT(DISTINCT ch.patient_id) AS outreach
            FROM public.call_history ch
            LEFT JOIN public.users u
                ON u.id = ch.created_by_id
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
            GROUP BY
                (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), u.email, 'Unknown')
            ORDER BY call_date ASC, counsellor ASC;
        """
        daily_df = pd.read_sql(daily_query, conn, params=(start_date, end_date))
        counsellor_df = pd.read_sql(counsellor_query, conn, params=(start_date, end_date))
        return daily_df, counsellor_df
    finally:
        if conn:
            conn.close()


def fetch_not_interested_actions(start_date, end_date):
    """Not-interested rows at the (visit, action) grain, sourced from the
    SAME opportunities set as the funnel 'Closed' count.

    Source of truth = public.visits_actions where workflow_status =
    'not_interested', visit-level DISTINCT ON (visit_id, action_type),
    is_active = true, within the IST visit_date window — i.e. exactly the
    rows the funnel counts as 'Closed' for each action type. So the per-action
    NI list length equals that action's 'Closed' number.

    Doctor / department come from THAT action's own patient_visit. The
    free-text remark is pulled from the patient's latest NI call in
    call_history (visits_actions has no remarks column) for context.

    Returns one row per (visit, action_type) with columns:
        uhid, patient_name, doctor, department, marked_by, remarks, task_type
    """
    conn = None
    try:
        conn = get_db_connection()
        start_dt, end_dt = _ist_window(start_date, end_date)
        query = """
        WITH base AS (
            SELECT
                va.visit_id,
                va.patient_id,
                va.action_type AS task_type,
                va.agent_id,
                va.created_at,
                ROW_NUMBER() OVER (
                    PARTITION BY va.visit_id, va.action_type
                    ORDER BY va.created_at DESC
                ) AS rn
            FROM public.visits_actions va
            INNER JOIN public.patient_visits pv
                ON va.visit_id = pv.id
            WHERE va.action_type IN (
                'ip_admission', 'procedure', 'radiology_test', 'lab_test', 'follow_up'
            )
            AND va.workflow_status = 'not_interested'
            AND pv.visit_date >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND pv.visit_date < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
        ),
        closed_actions AS (
            SELECT visit_id, patient_id, task_type, agent_id
            FROM base
            WHERE rn = 1
        )
        SELECT
            p.client_uhid                                                AS uhid,
            p.name                                                       AS patient_name,
            COALESCE(NULLIF(TRIM(pv.doctor_name), ''), '')               AS doctor,
            COALESCE(NULLIF(TRIM(pv.department), ''), '')                AS department,
            COALESCE(NULLIF(TRIM(u.first_name), ''), u.email, 'Unknown') AS marked_by,
            COALESCE(ni.remarks, '')                                     AS remarks,
            ca.task_type                                                 AS task_type
        FROM closed_actions ca
        LEFT JOIN public.patients p
               ON p.id = ca.patient_id
        LEFT JOIN public.patient_visits pv
               ON pv.id = ca.visit_id
        LEFT JOIN public.users u
               ON u.id = ca.agent_id
        LEFT JOIN LATERAL (
            -- Latest NI call remark for this patient (for free-text context).
            SELECT ch.remarks
            FROM public.call_history ch
            WHERE ch.patient_id = ca.patient_id
              AND ch.call_reason = 'not_interested'
              AND NULLIF(TRIM(ch.remarks), '') IS NOT NULL
            ORDER BY ch.created_at DESC
            LIMIT 1
        ) ni ON true
        WHERE p.is_active = true
        ORDER BY p.name;
        """
        return pd.read_sql(query, conn, params=(start_dt, end_dt))
    except Exception as e:
        print(f"Error fetching not-interested actions: {e}")
        return pd.DataFrame(columns=['uhid', 'patient_name', 'doctor', 'department',
                                     'marked_by', 'remarks', 'task_type'])
    finally:
        if conn:
            conn.close()


# ===========================================================================
# SHEET BUILDERS
# ===========================================================================
def create_opportunities_sheet(wb, df, start_date, end_date):
    """Sheet 1: Opportunities Captured — count by every available task_type."""
    ws = wb.create_sheet("Opportunities Captured")

    ws.merge_cells('A1:C1')
    ws['A1'] = (f"Opportunities Captured "
                f"({start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')})")
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center')
    ws.row_dimensions[1].height = 25

    ws['A2'] = 'Actionables'
    ws['B2'] = 'Count'
    ws['C2'] = 'Distribution'
    for col in ['A2', 'B2', 'C2']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    total = int(df['count'].sum()) if not df.empty else 0

    row = 3
    for _, r in df.iterrows():
        task_type = r['task_type']
        count = int(r['count'])
        ws[f'A{row}'] = TASK_TYPE_MAPPING.get(task_type, task_type)
        ws[f'B{row}'] = count
        ws[f'C{row}'] = f"{_pct_int(count, total)}%"
        apply_cell_style(ws[f'A{row}'], align_h='left')
        apply_cell_style(ws[f'B{row}'], align_h='center')
        apply_cell_style(ws[f'C{row}'], align_h='center')
        row += 1

    ws[f'A{row}'] = 'Total Opportunities'
    ws[f'B{row}'] = total
    ws[f'C{row}'] = '100%'
    for col in ['A', 'B', 'C']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15
    print("Sheet 1: Opportunities Captured created")


def create_prescription_trend_sheet(wb, df):
    """Sheet 2: Daily Prescription Upload Trend with bar chart + trendline."""
    ws = wb.create_sheet("Prescription Trend")

    ws.merge_cells('A1:B1')
    title = ws['A1']
    title.value = "Daily Prescription Upload Trend"
    title.font = Font(name='Calibri', size=16, bold=True, color='000000')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 10

    ws['A3'] = 'Date'
    ws['B3'] = 'Prescriptions'
    for col in ['A3', 'B3']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    row = 4
    for _, r in df.iterrows():
        date_val = pd.to_datetime(r['prescription_date'])
        ws[f'A{row}'] = date_val.strftime('%d %b')
        ws[f'B{row}'] = int(r['unique_count'])
        apply_cell_style(ws[f'A{row}'], align_h='center')
        apply_cell_style(ws[f'B{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20

    if row > 4:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = None
        chart.y_axis.title = 'Prescriptions'
        chart.x_axis.title = 'Date'
        chart.height = 10
        chart.width = 25
        chart.legend = None

        data = Reference(ws, min_col=2, min_row=3, max_row=row - 1, max_col=2)
        cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)

        if chart.series:
            s = chart.series[0]
            s.graphicalProperties.solidFill = COLORS['dark_blue']
            s.dLbls = DataLabelList()
            s.dLbls.showVal = True
            s.dLbls.showCatName = False
            s.dLbls.showSerName = False
            s.dLbls.showPercent = False
            s.dLbls.showLegendKey = False
            s.dLbls.position = 'outEnd'
            tline = Trendline(trendlineType='linear')
            tline.spPr = GraphicalProperties(ln=LineProperties(solidFill="D3D3D3", w=25400))
            tline.dispRSqr = False
            tline.dispEq = False
            s.trendline = tline
        ws.add_chart(chart, "D3")
    print("Sheet 2: Prescription Trend created")


def _render_daywise_pivot(ws, df, start_row, title, entity_label,
                          entity_col, date_col, value_col, start_date, end_date):
    """Generic entity x day pivot table (rows = entity sorted by total desc,
    columns = dates, trailing Total column + Grand Total row).
    Returns next free row index."""
    row = start_row

    if df is None or df.empty:
        ws.cell(row=row, column=1, value='No data available.')
        apply_cell_style(ws.cell(row=row, column=1), align_h='left')
        return row + 1

    tmp = df.copy()
    tmp[date_col] = pd.to_datetime(tmp[date_col])
    dates = sorted(tmp[date_col].unique().tolist())

    pivot = tmp.pivot_table(
        index=entity_col, columns=date_col,
        values=value_col, aggfunc='sum', fill_value=0
    ).reindex(columns=dates, fill_value=0)
    pivot['__total__'] = pivot[dates].sum(axis=1)
    pivot = pivot.sort_values('__total__', ascending=False)
    entities = pivot.index.tolist()

    total_cols = 1 + len(dates) + 1
    last_col = get_column_letter(total_cols)
    ws.merge_cells(f'A{row}:{last_col}{row}')
    ws[f'A{row}'] = (f"{title}  |  {start_date.strftime('%d-%m-%Y')} "
                     f"to {end_date.strftime('%d-%m-%Y')}")
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center')
    ws.row_dimensions[row].height = 25
    row += 1

    ws.cell(row=row, column=1, value=entity_label)
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    for col_idx, date in enumerate(dates, start=2):
        ws.cell(row=row, column=col_idx, value=pd.Timestamp(date).strftime('%d-%b'))
        apply_cell_style(ws.cell(row=row, column=col_idx), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    total_col_idx = 2 + len(dates)
    ws.cell(row=row, column=total_col_idx, value='Total')
    apply_cell_style(ws.cell(row=row, column=total_col_idx), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    row += 1

    col_totals = {pd.Timestamp(d): 0 for d in dates}
    for entity in entities:
        ws.cell(row=row, column=1, value=str(entity))
        apply_cell_style(ws.cell(row=row, column=1), align_h='left')
        row_total = 0
        for col_idx, date in enumerate(dates, start=2):
            val = int(pivot.loc[entity, date])
            ws.cell(row=row, column=col_idx, value=val if val else '-')
            apply_cell_style(ws.cell(row=row, column=col_idx), align_h='center')
            col_totals[pd.Timestamp(date)] += val
            row_total += val
        ws.cell(row=row, column=total_col_idx, value=row_total)
        apply_cell_style(ws.cell(row=row, column=total_col_idx), bg_color=COLORS['light_blue'], bold=True, align_h='center')
        row += 1

    ws.cell(row=row, column=1, value='Grand Total')
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    grand_total = 0
    for col_idx, date in enumerate(dates, start=2):
        ct = col_totals[pd.Timestamp(date)]
        ws.cell(row=row, column=col_idx, value=ct)
        apply_cell_style(ws.cell(row=row, column=col_idx), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        grand_total += ct
    ws.cell(row=row, column=total_col_idx, value=grand_total)
    apply_cell_style(ws.cell(row=row, column=total_col_idx), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1

    ws.column_dimensions['A'].width = max(ws.column_dimensions['A'].width or 0, 24)
    ws.column_dimensions[get_column_letter(total_cols)].width = 12
    for col_idx in range(2, total_cols):
        ws.column_dimensions[get_column_letter(col_idx)].width = 11
    return row


def create_user_prescription_trend_sheet(wb, daywise_df, start_date, end_date):
    """Sheet 3: User-wise day-to-day prescription upload trend."""
    ws = wb.create_sheet("User Rx Trend")
    _render_daywise_pivot(
        ws, daywise_df, 1,
        "User-wise Day-wise Prescription Upload Trend", "Uploader",
        entity_col='uploader', date_col='upload_date', value_col='prescriptions_count',
        start_date=start_date, end_date=end_date
    )
    print("Sheet 3: User Rx Trend created")


def create_outreach_trend_sheet(wb, daily_df, counsellor_df, start_date, end_date):
    """Sheet 4: Outreach trend — day-wise totals + counsellor x day pivot."""
    ws = wb.create_sheet("Outreach Trend")

    # Section 1: day-wise total outreaches
    ws.merge_cells('A1:B1')
    ws['A1'] = "Day-wise Total Outreaches"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center')
    ws.row_dimensions[1].height = 25

    ws['A2'] = 'Date'
    ws['B2'] = 'Outreaches'
    for col in ['A2', 'B2']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    row = 3
    chart_first_row = 2
    for _, r in daily_df.iterrows():
        ws[f'A{row}'] = pd.to_datetime(r['call_date']).strftime('%d %b')
        ws[f'B{row}'] = int(r['outreach'])
        apply_cell_style(ws[f'A{row}'], align_h='center')
        apply_cell_style(ws[f'B{row}'], align_h='center')
        row += 1

    total_outreach = int(daily_df['outreach'].sum()) if not daily_df.empty else 0
    ws[f'A{row}'] = 'Total'
    ws[f'B{row}'] = total_outreach
    for col in ['A', 'B']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    last_data_row = row - 1
    row += 1

    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 16

    if last_data_row >= 3:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = None
        chart.y_axis.title = 'Outreaches'
        chart.height = 9
        chart.width = 22
        chart.legend = None
        data = Reference(ws, min_col=2, min_row=chart_first_row, max_row=last_data_row, max_col=2)
        cats = Reference(ws, min_col=1, min_row=3, max_row=last_data_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        if chart.series:
            s = chart.series[0]
            s.graphicalProperties.solidFill = COLORS['dark_blue']
            s.dLbls = DataLabelList()
            s.dLbls.showVal = True
            s.dLbls.position = 'outEnd'
        ws.add_chart(chart, "D2")

    # Section 2: counsellor x day pivot (below the chart area)
    row += 12  # leave space for the chart
    _render_daywise_pivot(
        ws, counsellor_df, row,
        "Counsellor-wise Day-wise Outreaches", "Counsellor",
        entity_col='counsellor', date_col='call_date', value_col='outreach',
        start_date=start_date, end_date=end_date
    )
    print("Sheet 4: Outreach Trend created")


def create_opportunities_funnel_sheet(wb, status_df, start_date, end_date,
                                      sheet_name, title, visited_label,
                                      conversion_label):
    """Generic action Opportunities funnel sheet (same layout as the IPD
    Opportunities image), reused for IPD / Procedure / Radiology / Lab Test /
    Follow Up.

      visited_label    : row label for the 'visited' count
                         ("Admitted" for IPD, "Completed" for Radiology,
                          "Visited after Bookings" for OPD-style).
      conversion_label : the conversion-row label, e.g.
                         "Conversion ((Completed + Bookings) / Connected)".

    The blue follow-up sub-buckets (Insurance / Cost Help / Reports /
    Second Opinion) are only shown when their count is > 0, so simple action
    types collapse to just a single "Follow up" row, matching the images.
    """
    ws = wb.create_sheet(sheet_name[:31])

    ws.merge_cells("A1:C1")
    ws["A1"] = f"{title} ({start_date.strftime('%d-%b')} - {end_date.strftime('%d-%b')})"
    apply_cell_style(ws["A1"], bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center')

    if status_df is None or status_df.empty:
        ws.merge_cells("A2:C2")
        ws["A2"] = "No opportunities found for selected date range."
        apply_cell_style(ws["A2"], align_h='left')
        ws.column_dimensions['A'].width = 46
        print(f"Sheet: {title} created (no data)")
        return

    counts = status_df['status'].fillna('pending').value_counts().to_dict()
    total = int(len(status_df))

    visited = int(counts.get('visited', 0))
    bookings = int(counts.get('booking', 0))
    follow_up = int(counts.get('follow_up', 0))
    insurance_pending = int(counts.get('insurance_loan_pending', 0))
    cost_help = int(counts.get('cost_help', 0))
    reports_dependency = int(counts.get('waiting_for_doctor_reports', 0))
    second_opinion = int(counts.get('second_opinion', 0))
    closed = int(counts.get('not_interested', 0))
    not_connected = int(counts.get('not_connected', 0))
    pending = int(counts.get('pending', 0))

    attempted = max(0, total - pending)
    connected = max(0, total - pending - not_connected)
    conversion = _pct_int(visited, connected)

    rows = [
        ("Total Opportunities", total, "", 'header'),
        ("Attempted", f"{attempted} ({_pct_int(attempted, total)}%)", "", 'header'),
        ("Connected", f"{connected} ({_pct_int(connected, attempted)}%)", "", 'header'),
        (visited_label, visited, f"{_pct_int(visited, connected)}%", 'green'),
        ("Future Bookings", bookings, f"{_pct_int(bookings, connected)}%", 'green'),
        (conversion_label, f"{conversion}%", "", 'conv'),
        ("Follow up", follow_up, f"{_pct_int(follow_up, connected)}%", 'blue'),
    ]
    # Optional follow-up sub-buckets — only when present (IPD-style detail).
    for opt_label, opt_count in [
        ("Insurance Loan Pending", insurance_pending),
        ("Cost Help", cost_help),
        ("Doctors / Reports Dependency", reports_dependency),
        ("Second Opinion", second_opinion),
    ]:
        if opt_count:
            rows.append((opt_label, opt_count, f"{_pct_int(opt_count, connected)}%", 'blue'))

    rows += [
        ("Closed", closed, f"{_pct_int(closed, connected)}%", 'red'),
        ("Not Connected", not_connected, "", 'peach'),
        ("Pending", pending, "", 'yellow'),
    ]

    row = 2
    for label, value, dist, kind in rows:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=value)
        ws.cell(row=row, column=3, value=dist)

        bg, fc, bold = None, COLORS['black'], False
        if kind == 'header':
            bold = True
        elif kind == 'green':
            bg = COLORS['light_green']
        elif kind == 'conv':
            bg, fc, bold = COLORS['green'], COLORS['white'], True
        elif kind == 'blue':
            bg = COLORS['light_blue']
        elif kind == 'red':
            bg, fc, bold = COLORS['red'], COLORS['white'], True
        elif kind == 'peach':
            bg = COLORS['peach']
        elif kind == 'yellow':
            bg = COLORS['yellow']

        apply_cell_style(ws.cell(row=row, column=1), bg_color=bg, font_color=fc, bold=bold, align_h='center')
        apply_cell_style(ws.cell(row=row, column=2), bg_color=bg, font_color=fc, bold=bold, align_h='center')
        apply_cell_style(ws.cell(row=row, column=3), bg_color=bg, font_color=fc, bold=bold, align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 46
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 14
    print(f"Sheet: {title} created")


def _ni_rows_for_action(ni_df, action_type):
    """Filter NI rows whose action grain matches the given action type.

    fetch_not_interested_actions returns one row per (patient, action_type),
    so this is an exact match on task_type."""
    if ni_df is None or ni_df.empty:
        return ni_df
    mask = ni_df['task_type'].fillna('').str.strip() == action_type
    return ni_df[mask].copy()


def create_not_interested_action_sheet(wb, ni_df, action_type, label):
    """Per-action Not Interested sheet: UHID / Name / Doctor / Department / Remarks."""
    sheet_name = f"NI - {label}"[:31]
    ws = wb.create_sheet(sheet_name)

    ws.merge_cells('A1:E1')
    ws['A1'] = f"Not Interested - {label}"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center')
    ws.row_dimensions[1].height = 25

    headers = ['Client UHID', 'NAME', 'Doctor', 'Department', 'Remarks']
    widths = [20, 26, 26, 30, 55]
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=2, column=idx, value=h)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        ws.column_dimensions[get_column_letter(idx)].width = w

    action_df = _ni_rows_for_action(ni_df, action_type)
    if action_df is None or action_df.empty:
        ws.merge_cells('A3:E3')
        ws['A3'] = f"No not-interested patients found for {label} in selected date range."
        apply_cell_style(ws['A3'], align_h='left')
        print(f"Sheet: NI - {label} created (no data)")
        return

    r = 3
    for _, row in action_df.iterrows():
        values = [
            str(row.get('uhid') or ''),
            str(row.get('patient_name') or ''),
            str(row.get('doctor') or ''),
            str(row.get('department') or ''),
            str(row.get('remarks') or ''),
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=r, column=col_idx, value=val)
            # highlight remarks column to mirror the reference deck
            bg = COLORS['yellow'] if col_idx == 5 else None
            apply_cell_style(cell, bg_color=bg, align_h='left')
        r += 1
    print(f"Sheet: NI - {label} created ({len(action_df)} rows)")


def create_not_interested_overall_sheet(wb, ni_df, start_date, end_date):
    """Final sheet: overall Not Interested data."""
    ws = wb.create_sheet("Not Interested Patients")

    ws.merge_cells('A1:G1')
    ws['A1'] = (f"Not Interested Patients "
                f"({start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')})")
    apply_cell_style(ws['A1'], bg_color=COLORS['red'], font_color=COLORS['white'],
                     bold=True, align_h='center')
    ws.row_dimensions[1].height = 25

    headers = ['Client UHID', 'NAME', 'Doctor', 'Department', 'Marked By (Agent)', 'Task Type', 'Remarks']
    widths = [20, 26, 26, 30, 22, 24, 55]
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=2, column=idx, value=h)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        ws.column_dimensions[get_column_letter(idx)].width = w

    if ni_df is None or ni_df.empty:
        ws.merge_cells('A3:G3')
        ws['A3'] = 'No not-interested patients found for selected date range.'
        apply_cell_style(ws['A3'], align_h='left')
        print("Sheet: Not Interested Patients created (no data)")
        return

    # The source is at (patient, action) grain — collapse to one row per
    # patient for the overall list, aggregating their NI action types.
    overall = ni_df.copy()
    overall['task_type'] = overall['task_type'].fillna('').str.strip()
    agg = (
        overall.groupby('uhid', dropna=False)
        .agg(
            patient_name=('patient_name', 'first'),
            doctor=('doctor', 'first'),
            department=('department', 'first'),
            marked_by=('marked_by', 'first'),
            remarks=('remarks', 'first'),
            task_type=('task_type', lambda s: ', '.join(sorted({t for t in s if t}))),
        )
        .reset_index()
        .sort_values('patient_name')
    )

    for r_idx, (_, row) in enumerate(agg.iterrows(), start=3):
        task_disp = ', '.join(
            t.strip().replace('_', ' ').title()
            for t in str(row.get('task_type') or '').split(',') if t.strip()
        )
        values = [
            str(row.get('uhid') or ''),
            str(row.get('patient_name') or ''),
            str(row.get('doctor') or ''),
            str(row.get('department') or ''),
            str(row.get('marked_by') or ''),
            task_disp,
            str(row.get('remarks') or ''),
        ]
        bg = COLORS['light_blue'] if r_idx % 2 == 0 else None
        for col_idx, val in enumerate(values, start=1):
            apply_cell_style(ws.cell(row=r_idx, column=col_idx, value=val), bg_color=bg, align_h='left')
    print(f"Sheet: Not Interested Patients created ({len(agg)} rows)")


# ===========================================================================
# MAIN
# ===========================================================================
def main():
    print("\n" + "=" * 80)
    print("DECK REPORT GENERATOR")
    print("=" * 80 + "\n")

    start_date, end_date = get_date_input()

    try:
        print("1. Fetching opportunities captured...")
        opportunities_df = fetch_opportunities_captured(start_date, end_date)
        print(f"   Found {len(opportunities_df)} task types")

        print("2. Fetching prescription upload trend...")
        prescription_df = fetch_daily_prescription_count(start_date, end_date)
        print(f"   Found {len(prescription_df)} days of prescription data")

        print("3. Fetching user-wise prescription trend...")
        uploader_daywise_df = fetch_uploader_daywise(start_date, end_date)
        print(f"   Found {len(uploader_daywise_df)} uploader-day rows")

        print("4. Fetching outreach trend...")
        outreach_daily_df, outreach_counsellor_df = fetch_outreach_daywise(start_date, end_date)
        print(f"   Found {len(outreach_daily_df)} days / {len(outreach_counsellor_df)} counsellor-day rows")

        print("5. Fetching per-action opportunities funnels...")
        funnel_status = {}
        for cfg in ACTION_FUNNELS:
            df = fetch_action_opportunities_funnel(start_date, end_date, cfg['action_type'])
            funnel_status[cfg['action_type']] = df
            print(f"   {cfg['label']}: {len(df)} active opportunities")

        print("6. Fetching not-interested actions...")
        not_interested_df = fetch_not_interested_actions(start_date, end_date)
        print(f"   Found {len(not_interested_df)} not-interested action rows")

        print("\nBuilding Excel deck...\n")
        wb = Workbook()
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])

        create_opportunities_sheet(wb, opportunities_df, start_date, end_date)
        create_prescription_trend_sheet(wb, prescription_df)
        create_user_prescription_trend_sheet(wb, uploader_daywise_df, start_date, end_date)
        create_outreach_trend_sheet(wb, outreach_daily_df, outreach_counsellor_df, start_date, end_date)

        # For each action type: Opportunities funnel sheet, then its NI list.
        for cfg in ACTION_FUNNELS:
            create_opportunities_funnel_sheet(
                wb,
                funnel_status[cfg['action_type']],
                start_date, end_date,
                sheet_name=f"{cfg['label']} Opportunities",
                title=cfg['funnel_title'],
                visited_label=cfg['visited_label'],
                conversion_label=cfg['conversion_label'],
            )
            create_not_interested_action_sheet(
                wb, not_interested_df, cfg['action_type'], cfg['label']
            )

        create_not_interested_overall_sheet(wb, not_interested_df, start_date, end_date)

        filename = (f"Deck_Report_{start_date.strftime('%d-%m-%Y')}_"
                    f"to_{end_date.strftime('%d-%m-%Y')}.xlsx")
        filepath = os.path.join(os.getcwd(), filename)
        try:
            wb.save(filepath)
        except PermissionError:
            timestamp = datetime.now().strftime("%H%M%S")
            filename = (f"Deck_Report_{start_date.strftime('%d-%m-%Y')}_"
                        f"to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx")
            filepath = os.path.join(os.getcwd(), filename)
            wb.save(filepath)

        print(f"\n{'=' * 80}")
        print("DECK GENERATED SUCCESSFULLY!")
        print(f"{'=' * 80}")
        print(f"File saved: {filepath}")
        print(f"Date Range: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}\n")

    except Exception as e:
        print(f"\nAn error occurred: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    import warnings
    warnings.filterwarnings('ignore', category=UserWarning, module='pandas')
    main()
