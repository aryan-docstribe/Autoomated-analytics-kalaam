r"""
Department-wise + Doctor-wise + Agent-wise Not Interested Patient Report
For Continental Pilot DB.

Three-sheet Excel report:
  Sheet 1 — "Not Interested Patients":
    Department | Doctor | Agent | Client UHID | Patient | Task Type | Task Title | Remarks
    One row per UNIQUE NI patient (priority ip_admission task; fallback procedure).

  Sheet 2 — "IP Admission Analytics":
    Per-Agent metrics (Outreach / Connected / Completed / Bookings / Follow Up /
    Not Interested) — distinct patient counts. Sort by outreach DESC, single
    TOTAL row at bottom (mirrors reference SQL with GROUPING SETS).

  Sheet 3 — "Raw Engagement Data":
    Client UHID | Patient | Phone | Doctor | Department | Agent | Action Type |
    Workflow Status | Workflow Secondary Status | Scope
    One row per (call × selected task) for patients in IPD scope.

Each NI call may have multiple selected tasks (via meta_data->selected_actions →
visits_actions); we emit one row per task so users can see exactly which task was
marked Not Interested.

Pulls call_history rows with call_reason in ('not_interested', 'notinterested'),
joins each patient to their latest patient_visits row for doctor + department.
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

COLORS = {
    'dark_blue':    '1F4E78',
    'light_blue':   'D6E4F5',
    'light_blue_2': 'B4C7E7',
    'light_green':  'C6E0B4',
    'green':        '70AD47',
    'dark_green':   '548235',
    'red':          'C00000',
    'orange':       'FFC000',
    'white':        'FFFFFF',
    'black':        '000000',
    'gray':         'D9D9D9',
    'peach':        'FCE4D6',
    'dept_band':    '305496',
    'doctor_band':  '8FAADC',
    'row_alt':      'F2F2F2',
}

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',
    'SYSTEM_TRANSFERS_AGENT_001',
]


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


def style(cell, bg=None, fc='000000', bold=False, ah='left', av='center', wrap=True, border=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical=av, wrap_text=wrap)
    if border:
        thin = Side(style='thin')
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def get_date_input():
    while True:
        try:
            start_str = input("Enter START date (DD-MM-YYYY): ").strip()
            start_date = datetime.strptime(start_str, "%d-%m-%Y").date()

            end_str = input("Enter END date   (DD-MM-YYYY): ").strip()
            end_date = datetime.strptime(end_str, "%d-%m-%Y").date()

            if start_date > end_date:
                print("Start date cannot be after end date. Try again.\n")
                continue

            print(f"\nFetching data from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}\n")
            return start_date, end_date
        except ValueError:
            print("Invalid date format. Use DD-MM-YYYY.\n")


def fetch_ni_data(start_date, end_date):
    """One row per UNIQUE NI patient (workflow_type='ipd' scope only).

    For each patient, pick a single attributed task:
      Priority-1: any of their NI calls had an `ip_admission` task → use that.
      Priority-2 (fallback): no ip_admission anywhere → use a `procedure` task.

    The chosen call is the most recent NI call carrying the priority task.
    """
    sql = """
    WITH ni_tasks AS (
        SELECT
            ch.id              AS call_id,
            ch.patient_id,
            ch.created_by_id   AS agent_id,
            ch.remarks,
            ch.created_at,
            va.action_type,
            va.title           AS task_title
        FROM public.call_history ch
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa ON ch.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.call_reason IN ('not_interested', 'notinterested')
          AND ch.created_by_id != ALL(%s)
          AND va.workflow_type = 'ipd'
          AND va.action_type IN ('ip_admission', 'procedure')
    ),
    chosen AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            call_id,
            agent_id,
            remarks,
            created_at,
            action_type        AS task_type,
            task_title
        FROM ni_tasks
        ORDER BY
            patient_id,
            CASE action_type WHEN 'ip_admission' THEN 0 ELSE 1 END,
            created_at DESC
    )
    SELECT
        c.patient_id,
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        COALESCE(c.remarks, '')                                              AS remarks,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        (c.created_at AT TIME ZONE 'Asia/Kolkata')                           AS call_time_ist,
        c.task_type,
        c.task_title
    FROM chosen c
    LEFT JOIN public.patients p ON p.id = c.patient_id
    LEFT JOIN public.users    u ON u.id = c.agent_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))                  AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g'))     AS department
        FROM public.patient_visits
        WHERE patient_id = c.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    ORDER BY department, doctor_name, agent_name, patient_name;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, EXCLUDED_IDS))
    return df


def _date_range_label(start_date, end_date):
    if start_date == end_date:
        return start_date.strftime('%d %b %Y')
    return f"{start_date.strftime('%d %b')} - {end_date.strftime('%d %b %Y')}"


def build_report_sheet(wb, df, start_date, end_date):
    ws = wb.active
    ws.title = "Not Interested Patients"

    headers = ['Department', 'Doctor Name', 'Agent Name', 'Client UHID', 'Patient Name',
               'Task Type', 'Task Title', 'Remarks']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"Not Interested Patients - Department / Doctor / Agent Wise  "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Header row
    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 28

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1, value="No 'Not Interested' patients found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
    else:
        df_sorted = df.sort_values(['department', 'doctor_name', 'agent_name',
                                     'patient_name', 'call_time_ist', 'task_type'])

        row = 3
        current_dept = None
        current_doc = None
        row_toggle = False

        for _, r in df_sorted.iterrows():
            dept = r['department']
            doc = r['doctor_name']

            # Department band
            if dept != current_dept:
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
                ni_dept = int(df_sorted[df_sorted['department'] == dept]['patient_id'].nunique())
                ws.cell(row=row, column=1,
                        value=f"DEPARTMENT: {dept}   ({ni_dept} NI patient{'s' if ni_dept != 1 else ''})")
                style(ws.cell(row=row, column=1), bg=COLORS['dept_band'],
                      fc=COLORS['white'], bold=True, ah='left', size=12)
                ws.row_dimensions[row].height = 22
                row += 1
                current_dept = dept
                current_doc = None

            # Doctor band
            if doc != current_doc:
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
                ni_doc = int(df_sorted[(df_sorted['department'] == dept) &
                                       (df_sorted['doctor_name'] == doc)]['patient_id'].nunique())
                ws.cell(row=row, column=1,
                        value=f"   Doctor: {doc}   ({ni_doc} NI patient{'s' if ni_doc != 1 else ''})")
                style(ws.cell(row=row, column=1), bg=COLORS['doctor_band'],
                      fc=COLORS['black'], bold=True, ah='left')
                ws.row_dimensions[row].height = 20
                row += 1
                current_doc = doc
                row_toggle = False

            # Patient row
            row_bg = COLORS['row_alt'] if row_toggle else COLORS['white']
            row_toggle = not row_toggle

            ws.cell(row=row, column=1, value=dept)
            ws.cell(row=row, column=2, value=doc)
            ws.cell(row=row, column=3, value=str(r['agent_name']) if r['agent_name'] else '')
            ws.cell(row=row, column=4, value=str(r['client_uhid']) if r['client_uhid'] else '')
            ws.cell(row=row, column=5, value=str(r['patient_name']) if r['patient_name'] else '')
            ws.cell(row=row, column=6, value=str(r['task_type']) if r['task_type'] else '')
            ws.cell(row=row, column=7, value=str(r['task_title']) if r['task_title'] else '')
            ws.cell(row=row, column=8, value=str(r['remarks']) if r['remarks'] else '')
            for ci in range(1, n_cols + 1):
                ah = 'left' if ci in (1, 2, 3, 5, 7, 8) else 'center'
                style(ws.cell(row=row, column=ci), bg=row_bg, ah=ah)
            row += 1

        # Grand total
        total = int(df_sorted['patient_id'].nunique())
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        ws.cell(row=row, column=1, value=f"TOTAL NOT INTERESTED PATIENTS: {total}")
        style(ws.cell(row=row, column=1),
              bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
        ws.row_dimensions[row].height = 24

    widths = [22, 28, 22, 18, 28, 18, 40, 55]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# IP-Admission Engagement Analytics (workflow_type='ipd', action_type='ip_admission')
# ---------------------------------------------------------------------------

def fetch_agent_engagement(start_date, end_date):
    """Per-agent engagement data — covers EVERY call_history patient in
    the date range (no patients.workflow_type filter).

    Scope (Outreach / Connected): all distinct patients in call_history
      on the user's date range.

    Priority status (for Visited / Booking / Follow Up / Not Interested):
      Resolved per patient by mapping their call's meta_data->selected_actions
      → visits_actions:
      P1 — selected task with action_type='ip_admission' AND workflow_type='ipd'
           → use that task's workflow_status
      P2 — selected task with action_type='procedure'    AND workflow_type='ipd'
           → use that task's workflow_status (only when patient has no ip_admission)
      P3 (fallback) — patients.workflow_status (any workflow_type)
    """
    sql = """
    WITH calls AS (
        SELECT
            ch.id                                                                AS call_id,
            ch.patient_id,
            ch.created_by_id                                                     AS agent_id,
            TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
            ch.call_status,
            ch.call_reason,
            ch.meta_data
        FROM public.call_history ch
        LEFT JOIN public.users u ON u.id = ch.created_by_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
    ),
    scope_patients AS (
        SELECT DISTINCT patient_id FROM calls
    ),
    -- Priority chain. Tasks come from meta_data->selected_actions → visits_actions.
    -- Lower pri wins. P1/P2 require workflow_type='ipd'. P3 = ultimate fallback.
    --   P1: selected ip_admission task (ipd) workflow_status
    --   P2: selected procedure    task (ipd) workflow_status
    --   P3: patients.workflow_status (no workflow_type restriction)
    priority_candidates AS (
        SELECT
            c.patient_id,
            1 AS pri,
            va.workflow_status AS status_val,
            va.created_at      AS ts
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS action_id
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE va.action_type   = 'ip_admission'
          AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT
            c.patient_id,
            2 AS pri,
            va.workflow_status,
            va.created_at
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS action_id
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE va.action_type   = 'procedure'
          AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT
            p.id              AS patient_id,
            3                 AS pri,
            p.workflow_status AS status_val,
            NULL::timestamptz AS ts
        FROM public.patients p
        WHERE p.id IN (SELECT patient_id FROM scope_patients)
    ),
    priority_status AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            status_val AS priority_status,
            pri        AS priority_level
        FROM priority_candidates
        WHERE status_val IS NOT NULL AND TRIM(status_val) <> ''
        ORDER BY patient_id, pri, ts DESC NULLS LAST
    )
    SELECT
        c.call_id,
        c.patient_id,
        c.agent_id,
        c.agent_name,
        c.call_status,
        c.call_reason,
        ps.priority_status,
        ps.priority_level,
        COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown') AS department
    FROM calls c
    LEFT JOIN priority_status ps ON ps.patient_id = c.patient_id
    LEFT JOIN LATERAL (
        SELECT UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g')) AS department
        FROM public.patient_visits
        WHERE patient_id = c.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date))
    return df


# Backwards-compat alias
fetch_ip_admission_engagement = fetch_agent_engagement


def _pct_int(num, denom):
    if not denom:
        return 0
    return int(((num / denom) * 100) + 0.5)


def _compute_metrics(sub):
    """Distinct-patient metrics — covers every call_history patient in scope.

    - Outreach        = COUNT(DISTINCT patient_id)
    - Connected       = COUNT(DISTINCT patient_id) WHERE call_status='connected'
    - Not Connected   = Outreach - Connected
    - Visited / Booking / Follow Up / Not Interested = of CONNECTED patients,
      bucket by their priority task workflow_status (ip_admission > procedure;
      patients table fallback).
    - Care Impact Rate = (Visited + Booking) / Connected, integer percentage.
    """
    empty = dict(outreach=0, connected=0, connected_pct=0,
                 not_connected=0, not_connected_pct=0,
                 visited=0, booking=0, follow_up=0, not_interested=0,
                 care_impact_rate=0)
    if sub.empty:
        return empty

    outreach  = int(sub['patient_id'].nunique())
    conn_mask = sub['call_status'] == 'connected'
    connected = int(sub[conn_mask]['patient_id'].nunique())
    not_conn  = max(0, outreach - connected)

    conn_pts = (sub[conn_mask][['patient_id', 'priority_status']]
                .dropna(subset=['priority_status'])
                .drop_duplicates(subset=['patient_id']))

    visited   = int((conn_pts['priority_status'] == 'visited').sum())
    booking   = int((conn_pts['priority_status'] == 'booking').sum())
    follow_up = int((conn_pts['priority_status'] == 'follow_up').sum())
    not_int   = int((conn_pts['priority_status'] == 'not_interested').sum())

    return dict(
        outreach=outreach,
        connected=connected,
        connected_pct=_pct_int(connected, outreach),
        not_connected=not_conn,
        not_connected_pct=_pct_int(not_conn, outreach),
        visited=visited,
        booking=booking,
        follow_up=follow_up,
        not_interested=not_int,
        care_impact_rate=_pct_int(visited + booking, connected),
    )


def build_ip_admission_analytics_sheet(wb, df, start_date, end_date):
    """Patient Engagement Performance — continental.py format with Department.

    Layout (Department band → per-agent rows under it):
      Department | Agent | Unique Outreach | Connected (n%) | Not Connected (n%)
                 | Visited | Bookings | Care Impact Rate | Follow Up | Not Interested

    Each metric column has its own background color (per continental.py).
    """
    ws = wb.create_sheet("Agent Engagement Analytics")

    # (header_label, value_resolver, bg_color, font_color, bold)
    METRIC_COLS = [
        ('Unique Patient\nOutreach',
         lambda m: m['outreach'],
         None, COLORS['black'], True),
        ('Total Patient Educated\n(Connected)',
         lambda m: f"{m['connected']} ({m['connected_pct']}%)",
         COLORS['light_blue'], COLORS['black'], True),
        ('Not Connected',
         lambda m: f"{m['not_connected']} ({m['not_connected_pct']}%)",
         COLORS['peach'], COLORS['black'], True),
        ('Visited',
         lambda m: m['visited'],
         COLORS['light_green'], COLORS['black'], True),
        ('Bookings',
         lambda m: m['booking'],
         COLORS['light_green'], COLORS['black'], True),
        ('Care Impact\nRate',
         lambda m: f"{m['care_impact_rate']}%",
         COLORS['green'], COLORS['white'], True),
        ('Follow Up',
         lambda m: m['follow_up'],
         COLORS['light_blue'], COLORS['black'], False),
        ('Not Interested',
         lambda m: m['not_interested'],
         COLORS['red'], COLORS['white'], True),
    ]
    n_metric = len(METRIC_COLS)
    n_cols = 2 + n_metric  # Department + Agent + metrics
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"Patient Engagement Performance "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Header row
    for ci, h in enumerate(['Department', 'Agent'], 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    for mi, (header, *_rest) in enumerate(METRIC_COLS):
        style(ws.cell(row=2, column=3 + mi, value=header),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 38

    widths = [28, 22, 16, 18, 16, 12, 12, 14, 12, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1,
                      value="No engagement data found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
        return

    def write_data_row(row, dept_val, agent_val, metrics, total_row=False, dept_band=False):
        # Department + Agent label cells
        if total_row:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            style(ws.cell(row=row, column=1, value=dept_val),
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
        elif dept_band:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            style(ws.cell(row=row, column=1, value=f"DEPARTMENT: {dept_val}"),
                  bg=COLORS['dept_band'], fc=COLORS['white'], bold=True, ah='left', size=12)
        else:
            style(ws.cell(row=row, column=1, value=dept_val),
                  bg=COLORS['light_blue_2'], bold=True, ah='left')
            style(ws.cell(row=row, column=2, value=agent_val),
                  bg=COLORS['light_blue_2'], bold=True, ah='left')

        # Metric cells with per-column color (override to total color if total_row)
        for mi, (_h, resolver, bg, fc, bold) in enumerate(METRIC_COLS):
            col = 3 + mi
            val = resolver(metrics)
            if total_row or dept_band:
                cell_bg = COLORS['dark_green'] if total_row else COLORS['dept_band']
                cell_fc = COLORS['white']
                cell_bold = True
            else:
                cell_bg, cell_fc, cell_bold = bg, fc, bold
            style(ws.cell(row=row, column=col, value=val),
                  bg=cell_bg, fc=cell_fc, bold=cell_bold, ah='center')

    # Build (dept, agent) → metrics map and dept-level totals
    dept_metrics = {}  # {dept: metrics}
    dept_agent_metrics = {}  # {(dept, agent): metrics}
    for dept, dept_df in df.groupby('department', sort=False):
        dept_metrics[dept] = _compute_metrics(dept_df)
        for agent, sub in dept_df.groupby('agent_name', sort=False):
            dept_agent_metrics[(dept, agent or 'Unknown')] = _compute_metrics(sub)

    # Sort departments by their outreach DESC; within each dept, agents by outreach DESC
    sorted_depts = sorted(dept_metrics.items(), key=lambda x: x[1]['outreach'], reverse=True)

    row = 3
    for dept, dm in sorted_depts:
        # Department band row
        write_data_row(row, dept, '', dm, dept_band=True)
        ws.row_dimensions[row].height = 22
        row += 1

        # Agent rows under this department
        agents = [(a, m) for (d, a), m in dept_agent_metrics.items() if d == dept]
        agents.sort(key=lambda x: x[1]['outreach'], reverse=True)
        for agent, m in agents:
            write_data_row(row, dept, agent, m)
            row += 1

    # Grand TOTAL
    write_data_row(row, 'TOTAL', '', _compute_metrics(df), total_row=True)
    ws.row_dimensions[row].height = 24

    ws.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# Sheet 3 — Raw Engagement Data
# ---------------------------------------------------------------------------

def fetch_engagement_raw(start_date, end_date):
    """One row per (call × selected task) for ALL call_history rows in the date
    range (no IPD scope filter). Carries patient identifiers + doctor/dept +
    agent + task action_type + visits_actions workflow status fields. Calls
    without any selected_actions still appear (with empty task fields)."""
    sql = """
    SELECT
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        p.phone                                                              AS phone,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        COALESCE(va.action_type, '')                                         AS action_type,
        COALESCE(va.workflow_status, '')                                     AS workflow_status,
        COALESCE(va.workflow_secondary_status, '')                           AS workflow_secondary_status,
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')                          AS call_time_ist
    FROM public.call_history ch
    LEFT JOIN public.patients p ON p.id = ch.patient_id
    LEFT JOIN public.users    u ON u.id = ch.created_by_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))                  AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g'))     AS department
        FROM public.patient_visits
        WHERE patient_id = ch.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    LEFT JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
    ORDER BY department, doctor_name, patient_name, action_type, call_time_ist;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date))
    return df


def fetch_excluded_patients(start_date, end_date):
    """Patients in date range whose `patients.workflow_type` is NOT 'ipd'
    (complement of the analytics-sheet scope). One row per (call × selected
    task) so user can see what workflow / tasks these patients actually have."""
    sql = """
    SELECT
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        p.phone                                                              AS phone,
        COALESCE(p.workflow_type, '')                                        AS patient_workflow_type,
        COALESCE(p.workflow_status, '')                                      AS patient_workflow_status,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        ch.call_status                                                       AS call_status,
        ch.call_reason                                                       AS call_reason,
        COALESCE(va.action_type, '')                                         AS action_type,
        COALESCE(va.workflow_type, '')                                       AS task_workflow_type,
        COALESCE(va.workflow_status, '')                                     AS workflow_status
    FROM public.call_history ch
    LEFT JOIN public.patients p ON p.id = ch.patient_id
    LEFT JOIN public.users    u ON u.id = ch.created_by_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))                  AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g'))     AS department
        FROM public.patient_visits
        WHERE patient_id = ch.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    LEFT JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
      AND (p.workflow_type IS DISTINCT FROM 'ipd')
    ORDER BY patient_workflow_type, department, doctor_name, patient_name, action_type;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date))
    return df


def build_excluded_patients_sheet(wb, df, start_date, end_date):
    """Sheet 4: patients with NO ip_admission/procedure task in date range."""
    ws = wb.create_sheet("Excluded Patients (Not IPD)")

    headers = ['Client UHID', 'Patient Name', 'Phone',
               'Patient Workflow Type', 'Patient Workflow Status',
               'Doctor', 'Department', 'Agent Name',
               'Call Status', 'Call Reason',
               'Action Type', 'Task Workflow Type', 'Task Workflow Status']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    ws.merge_cells(f'A1:{last_col}1')
    unique_pts = df['client_uhid'].nunique() if not df.empty else 0
    ws['A1'] = (f"Patients with patients.workflow_type != 'ipd'  "
                f"({_date_range_label(start_date, end_date)})  —  "
                f"{unique_pts} unique patients")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 38

    widths = [18, 28, 14, 16, 18, 28, 28, 22, 14, 14, 16, 16, 18]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1,
                      value="All patients in this date range have patients.workflow_type='ipd'."),
              bg=COLORS['peach'], bold=True, ah='center')
        return

    row = 3
    row_toggle = False
    for _, r in df.iterrows():
        bg = COLORS['row_alt'] if row_toggle else COLORS['white']
        row_toggle = not row_toggle

        vals = [
            str(r['client_uhid'])             if r['client_uhid']             else '',
            str(r['patient_name'])            if r['patient_name']            else '',
            str(r['phone'])                   if r['phone']                   else '',
            str(r['patient_workflow_type'])   if r['patient_workflow_type']   else '',
            str(r['patient_workflow_status']) if r['patient_workflow_status'] else '',
            str(r['doctor_name'])             if r['doctor_name']             else '',
            str(r['department'])              if r['department']              else '',
            str(r['agent_name'])              if r['agent_name']              else '',
            str(r['call_status'])             if r['call_status']             else '',
            str(r['call_reason'])             if r['call_reason']             else '',
            str(r['action_type'])             if r['action_type']             else '',
            str(r['task_workflow_type'])      if r['task_workflow_type']      else '',
            str(r['workflow_status'])         if r['workflow_status']         else '',
        ]
        for ci, v in enumerate(vals, 1):
            ah = 'left' if ci in (2, 6, 7, 8) else 'center'
            style(ws.cell(row=row, column=ci, value=v), bg=bg, ah=ah)
        row += 1

    ws.freeze_panes = 'A3'


def build_engagement_raw_sheet(wb, df, start_date, end_date):
    ws = wb.create_sheet("Raw Engagement Data")

    headers = ['Client UHID', 'Patient Name', 'Phone', 'Doctor', 'Department',
               'Agent Name', 'Action Type', 'Workflow Status', 'Workflow Secondary Status']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"Raw Patient Engagement Data — All calls in date range  "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 32

    widths = [18, 28, 14, 28, 28, 22, 18, 18, 24]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1, value="No engagement data found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
        return

    row = 3
    row_toggle = False
    for _, r in df.iterrows():
        bg = COLORS['row_alt'] if row_toggle else COLORS['white']
        row_toggle = not row_toggle

        vals = [
            str(r['client_uhid'])                if r['client_uhid']                else '',
            str(r['patient_name'])               if r['patient_name']               else '',
            str(r['phone'])                      if r['phone']                      else '',
            str(r['doctor_name'])                if r['doctor_name']                else '',
            str(r['department'])                 if r['department']                 else '',
            str(r['agent_name'])                 if r['agent_name']                 else '',
            str(r['action_type'])                if r['action_type']                else '',
            str(r['workflow_status'])            if r['workflow_status']            else '',
            str(r['workflow_secondary_status'])  if r['workflow_secondary_status']  else '',
        ]
        for ci, v in enumerate(vals, 1):
            ah = 'left' if ci in (2, 4, 5, 6) else 'center'
            style(ws.cell(row=row, column=ci, value=v), bg=bg, ah=ah)
        row += 1

    ws.freeze_panes = 'A3'


def generate_report(start_date, end_date):
    print(f"Fetching Not Interested data from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}...")
    ni_df = fetch_ni_data(start_date, end_date)
    unique_patients = ni_df['patient_id'].nunique() if not ni_df.empty else 0
    print(f"  NI: {len(ni_df)} task rows / {unique_patients} unique patients.")

    print("Fetching agent engagement data (all call_history in date range)...")
    ipd_df = fetch_agent_engagement(start_date, end_date)
    if ipd_df.empty:
        print("  No engagement found.")
    else:
        print(f"  Total: {len(ipd_df)} calls / {ipd_df['patient_id'].nunique()} unique patients / "
              f"{ipd_df['agent_id'].nunique()} agents.")

    print("Fetching raw engagement data (per call x selected task)...")
    raw_df = fetch_engagement_raw(start_date, end_date)
    print(f"  Raw engagement rows: {len(raw_df)}")

    print("Fetching excluded patients (no ip_admission / procedure task)...")
    excluded_df = fetch_excluded_patients(start_date, end_date)
    excluded_pts = excluded_df['client_uhid'].nunique() if not excluded_df.empty else 0
    print(f"  Excluded rows: {len(excluded_df)} / {excluded_pts} unique patients")

    wb = Workbook()
    build_report_sheet(wb, ni_df, start_date, end_date)
    build_ip_admission_analytics_sheet(wb, ipd_df, start_date, end_date)
    build_engagement_raw_sheet(wb, raw_df, start_date, end_date)
    build_excluded_patients_sheet(wb, excluded_df, start_date, end_date)

    os.makedirs("reports", exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if start_date == end_date:
        date_tag = start_date.strftime('%d-%m-%Y')
    else:
        date_tag = f"{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}"
    filename = f"reports/Continental_NI_Report_{date_tag}_{timestamp}.xlsx"
    wb.save(filename)
    print(f"Report saved: {filename}")
    return filename


if __name__ == "__main__":
    start_date, end_date = get_date_input()
    generate_report(start_date, end_date)
