r"""
Ramaiah Analytics Report Generator

Three-sheet Excel report:
  Sheet 1 — "Dept Rx Trend":
    Department-wise prescription upload trend (date columns, one row per dept).

  Sheet 2 — "Opportunities Captured":
    Actionable-wise count + distribution (mirrors daily_analytics.py format).

  Sheet 3 — "Patient Engagement (Counsellor)":
    Per-counsellor patient engagement (Outreach / Connected / Visited / Bookings /
    Care Impact Rate / Follow Up / Not Interested / Pending), grouped under
    department bands — mirrors NI_continental.py format.

  Sheet 4 — "Patient Engagement (Dept)":
    Same metrics but grouped/totalled at department level (no agent drill-down).
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, timedelta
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
    'row_alt':      'F2F2F2',
}

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',
]

# ---------------------------------------------------------------------------
# DB helpers
# ---------------------------------------------------------------------------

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
    kwargs = {
        'host': host,
        'database': os.getenv('DB_NAME'),
        'user': os.getenv('DB_USER'),
        'password': os.getenv('DB_PASSWORD'),
        'port': port,
        'connect_timeout': connect_timeout,
    }
    if sslmode:
        kwargs['sslmode'] = sslmode
    return psycopg2.connect(**kwargs)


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
            center_name = input("Enter Center Name (optional, press Enter for all): ").strip()
            center_name = center_name if center_name else None
            print(f"\nDate range : {start_date.strftime('%d-%m-%Y')} → {end_date.strftime('%d-%m-%Y')}")
            print(f"Center     : {center_name or 'ALL'}\n")
            return start_date, end_date, center_name
        except ValueError:
            print("Invalid date format. Use DD-MM-YYYY.\n")


# ---------------------------------------------------------------------------
# Styling helper
# ---------------------------------------------------------------------------

def style(cell, bg=None, fc='000000', bold=False, ah='center', av='center', wrap=True, border=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical=av, wrap_text=wrap)
    if border:
        thin = Side(style='thin')
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


# ---------------------------------------------------------------------------
# Data fetching
# ---------------------------------------------------------------------------

def _ist_params(start_date, end_date):
    return (
        f"{start_date.strftime('%Y-%m-%d')} 00:00:00",
        f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00",
    )


def fetch_dept_rx_trend(start_date, end_date, center_name=None):
    """Department × date prescription counts (IST dates)."""
    conn = None
    try:
        conn = get_db_connection()
        s, e = _ist_params(start_date, end_date)
        query = """
            SELECT
                COALESCE(NULLIF(TRIM(pv.department), ''), '(Blank)') AS department,
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date       AS rx_date,
                COUNT(DISTINCT p.id)                                   AS rx_count
            FROM public.prescriptions p
            LEFT JOIN public.patient_visits pv ON pv.prescription_id = p.id
            LEFT JOIN public.centers c         ON c.id = p.center_id
            WHERE p.created_at >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
              AND p.created_at <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
              AND (%s IS NULL OR c.name = %s)
            GROUP BY department, rx_date
            ORDER BY department, rx_date;
        """
        return pd.read_sql(query, conn, params=(s, e, center_name, center_name))
    finally:
        if conn:
            conn.close()


def fetch_opportunities(start_date, end_date, center_name=None):
    """Opportunity count by action type (mirrors daily_analytics.py)."""
    conn = None
    try:
        conn = get_db_connection()
        s, e = _ist_params(start_date, end_date)
        query = """
        WITH base AS (
            SELECT
                va.visit_id, va.patient_id, va.agent_id,
                va.action_type AS task_type,
                CASE
                    WHEN va.workflow_status = 'visited'  THEN 1
                    WHEN va.workflow_status = 'booking'  THEN 2
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
                    ELSE 12
                END AS priority,
                va.created_at
            FROM public.visits_actions va
            INNER JOIN public.patient_visits pv ON va.visit_id = pv.id
            LEFT JOIN  public.prescriptions  pr ON pv.prescription_id = pr.id
            LEFT JOIN  public.centers        c  ON pr.center_id = c.id
            WHERE va.action_type IN (
                'ip_admission','obstetrics','radiology_test','lab_test',
                'follow_up','referral','medication','procedure','vaccination'
            )
            AND va.workflow_status <> 'not_advised'
            AND pv.visit_date >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
            AND pv.visit_date <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
            AND (%s IS NULL OR c.name = %s)
        ),
        patient_tasks AS (
            SELECT DISTINCT ON (b.patient_id, b.task_type)
                b.visit_id, b.patient_id, b.task_type, b.agent_id, b.created_at
            FROM base b WHERE b.task_type IN ('ip_admission','obstetrics')
            ORDER BY b.patient_id, b.task_type, b.priority, b.created_at DESC
        ),
        visit_tasks AS (
            SELECT DISTINCT ON (b.visit_id, b.task_type)
                b.visit_id, b.patient_id, b.task_type, b.agent_id, b.created_at
            FROM base b WHERE b.task_type NOT IN ('ip_admission','obstetrics')
            ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
        )
        SELECT task_type, COUNT(*) AS count
        FROM (SELECT * FROM patient_tasks UNION ALL SELECT * FROM visit_tasks) t
        GROUP BY task_type ORDER BY task_type;
        """
        return pd.read_sql(query, conn, params=(s, e, center_name, center_name))
    finally:
        if conn:
            conn.close()


def fetch_total_prescriptions(start_date, end_date, center_name=None):
    conn = None
    try:
        conn = get_db_connection()
        s, e = _ist_params(start_date, end_date)
        query = """
            SELECT COUNT(p.id)
            FROM public.prescriptions p
            LEFT JOIN public.centers c ON c.id = p.center_id
            WHERE p.created_at >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
              AND p.created_at <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
              AND (%s IS NULL OR c.name = %s);
        """
        cur = conn.cursor()
        cur.execute(query, (s, e, center_name, center_name))
        return int(cur.fetchone()[0] or 0)
    finally:
        if conn:
            conn.close()


def fetch_engagement_data(start_date, end_date, center_name=None):
    """Call-history-level engagement with department from latest patient_visit."""
    conn = None
    try:
        conn = get_db_connection()
        query = """
        SELECT
            ch.id                AS call_id,
            ch.patient_id,
            ch.created_by_id     AS agent_id,
            TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
            LOWER(COALESCE(u.email,''))  AS agent_email,
            ch.call_status,
            ch.call_reason,
            ps.priority_status,
            ps.is_transferred,
            COALESCE(NULLIF(TRIM(pv_lat.department),''), 'Unknown') AS department
        FROM public.call_history ch
        LEFT JOIN public.users u ON u.id = ch.created_by_id
        LEFT JOIN LATERAL (
            SELECT
                va.workflow_status AS priority_status,
                0 AS is_transferred
            FROM (
                SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
            ) sa
            JOIN public.visits_actions va ON va.id::text = sa.action_id
            WHERE ch.meta_data ? 'selected_actions'
            ORDER BY
                CASE va.action_type WHEN 'ip_admission' THEN 1
                                    WHEN 'procedure'    THEN 2 ELSE 3 END,
                va.created_at DESC
            LIMIT 1
        ) ps ON TRUE
        LEFT JOIN LATERAL (
            SELECT UPPER(REGEXP_REPLACE(TRIM(COALESCE(pv.department,'')), '\\s+', ' ', 'g')) AS department
            FROM public.patient_visits pv
            WHERE pv.patient_id = ch.patient_id
            ORDER BY pv.visit_date DESC NULLS LAST, pv.created_at DESC
            LIMIT 1
        ) pv_lat ON TRUE
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.created_by_id != ALL(%s)
          AND (%s IS NULL OR EXISTS (
              SELECT 1
              FROM (
                  SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
              ) sa2
              JOIN public.visits_actions va2 ON va2.id::text = sa2.action_id
              JOIN public.patient_visits pv2 ON pv2.id = va2.visit_id
              JOIN public.prescriptions  pr2 ON pr2.id = pv2.prescription_id
              JOIN public.centers        c2  ON c2.id = pr2.center_id
              WHERE c2.name = %s
          ))
        ORDER BY ch.patient_id, ch.id;
        """
        return pd.read_sql(
            query, conn,
            params=(start_date, end_date, EXCLUDED_IDS, center_name, center_name)
        )
    finally:
        if conn:
            conn.close()


def fetch_pending_data(center_name=None):
    """IPD ip_admission pending tasks per agent + department."""
    conn = None
    try:
        conn = get_db_connection()
        query = """
        SELECT
            va.patient_id,
            va.agent_id,
            TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
            LOWER(COALESCE(u.email,'')) AS agent_email,
            COALESCE(NULLIF(TRIM(pv.department),''), 'Unknown') AS department,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at
        FROM public.visits_actions va
        LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
        LEFT JOIN public.users u ON u.id = va.agent_id
        LEFT JOIN public.prescriptions pr ON pr.id = pv.prescription_id
        LEFT JOIN public.centers c ON c.id = pr.center_id
        WHERE va.workflow_type = 'ipd'
          AND va.action_type   = 'ip_admission'
          AND va.agent_id != ALL(%s)
          AND (%s IS NULL OR c.name = %s);
        """
        return pd.read_sql(query, conn, params=(EXCLUDED_IDS, center_name, center_name))
    finally:
        if conn:
            conn.close()


# ---------------------------------------------------------------------------
# Metrics helpers (mirrors NI_continental.py _compute_metrics)
# ---------------------------------------------------------------------------

def _pct_int(num, denom):
    if not denom:
        return 0
    return int(((num / denom) * 100) + 0.5)


def _compute_metrics(sub):
    empty = dict(outreach=0, connected=0, connected_pct=0,
                 not_connected=0, not_connected_pct=0,
                 visited=0, booking=0, transfers=0,
                 follow_up=0, not_interested=0,
                 care_impact_rate=0, pending=0)
    if sub.empty:
        return empty

    outreach  = int(sub['patient_id'].nunique())
    conn_mask = sub['call_status'].str.lower().str.strip() == 'connected'
    connected = int(sub[conn_mask]['patient_id'].nunique())
    not_conn  = max(0, outreach - connected)

    conn_pts = (
        sub[conn_mask][['patient_id', 'priority_status', 'is_transferred']]
        .sort_values('is_transferred', ascending=False)
        .drop_duplicates(subset=['patient_id'])
    )

    ni_call_pids = set(
        sub[sub['call_reason'].str.lower().str.strip()
            .isin(['not_interested', 'notinterested'])]['patient_id'].astype(str).unique()
    )

    visited = booking = not_int = transfers = 0
    for _, row in conn_pts.iterrows():
        pid_str    = str(row['patient_id'])
        pri_status = str(row['priority_status'] or '').strip().lower()
        if pri_status == 'visited':
            visited += 1
        elif pri_status == 'booking':
            booking += 1
        elif pri_status == 'not_interested' or pid_str in ni_call_pids:
            not_int += 1
    transfers = int(conn_pts['is_transferred'].sum()) if 'is_transferred' in conn_pts.columns else 0
    follow_up = max(0, connected - visited - booking - not_int)

    return dict(
        outreach=outreach,
        connected=connected,
        connected_pct=_pct_int(connected, outreach),
        not_connected=not_conn,
        not_connected_pct=_pct_int(not_conn, outreach),
        visited=visited,
        booking=booking,
        transfers=transfers,
        follow_up=follow_up,
        not_interested=not_int,
        care_impact_rate=_pct_int(visited + booking, connected),
        pending=0,
    )


def _calculate_pending(pdf, end_date):
    if pdf.empty:
        return 0
    ap = pdf.copy()
    ap['created_at']     = pd.to_datetime(ap['created_at'],     utc=True,     errors='coerce')
    ap['follow_up_date'] = pd.to_datetime(ap['follow_up_date'],               errors='coerce')
    cutoff_new = (pd.Timestamp(end_date) - pd.Timedelta(days=1)).tz_localize('UTC')
    cutoff_fu  =  pd.Timestamp(end_date) - pd.Timedelta(days=1)

    mask = (
        (
            (ap['workflow_status'] == 'new') &
            (ap['workflow_secondary_status'] == 'new') &
            (ap['created_at'].notna()) &
            (ap['created_at'] < cutoff_new)
        ) | (
            ap['workflow_status'].isin([
                'follow_up', 'booking', 'insurance_loan_pending',
                'waiting_for_doctor_reports', 'second_opinion', 'cost_help'
            ]) &
            ap['follow_up_date'].notna() &
            (ap['follow_up_date'].dt.date <= cutoff_fu.date())
        ) | (
            (ap['workflow_status'] == 'new') &
            (ap['workflow_secondary_status'] == 'couldnt_reach_patient') &
            ap['follow_up_date'].notna() &
            (ap['follow_up_date'].dt.date <= cutoff_fu.date())
        )
    )
    return int(pdf[mask]['patient_id'].nunique())


def normalize_dept(dept):
    if not dept or str(dept).strip().upper() in ('', 'UNKNOWN', 'NONE', 'NAN', '(BLANK)'):
        return 'Unknown'
    import re
    d = str(dept).strip().upper()
    d = re.sub(r'^DEPARTMENT\s+OF\s+', '', d)
    d = re.split(r'\s*&\s*|\s+-\s+|,', d)[0].strip()
    fixes = {'ORTHOPEADICS': 'ORTHOPAEDICS'}
    return fixes.get(d, d) or 'Unknown'


# ---------------------------------------------------------------------------
# Date-range label helper
# ---------------------------------------------------------------------------

def _date_label(start_date, end_date):
    if start_date == end_date:
        return start_date.strftime('%d %b %Y')
    return f"{start_date.strftime('%d %b')} – {end_date.strftime('%d %b %Y')}"


# ---------------------------------------------------------------------------
# METRIC_COLS definition (shared by counsellor + dept sheets)
# ---------------------------------------------------------------------------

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
    ('Transfers',
     lambda m: m['transfers'],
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
    ('Total\nPending',
     lambda m: m['pending'],
     COLORS['orange'], COLORS['black'], True),
]


# ---------------------------------------------------------------------------
# Sheet 1: Department-wise Prescription Trend
# ---------------------------------------------------------------------------

def create_dept_rx_trend_sheet(wb, df, start_date, end_date):
    ws = wb.create_sheet("Dept Rx Trend")

    if df.empty:
        ws['A1'] = "No prescription data found."
        return

    df = df.copy()
    df['rx_date'] = pd.to_datetime(df['rx_date'])

    # Pivot: rows = department, columns = date
    pivot = df.pivot_table(
        index='department', columns='rx_date', values='rx_count',
        aggfunc='sum', fill_value=0
    )
    pivot.columns = [c.strftime('%d-%b') for c in pivot.columns]
    pivot['Total'] = pivot.sum(axis=1)
    pivot = pivot.sort_values('Total', ascending=False)

    dates = [c for c in pivot.columns if c != 'Total']
    all_cols = ['Department'] + dates + ['Total']
    n_cols = len(all_cols)

    # Title
    ws.merge_cells(f'A1:{get_column_letter(n_cols)}1')
    ws['A1'] = f"Department-wise Prescription Upload Trend  ({_date_label(start_date, end_date)})"
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Headers
    for ci, h in enumerate(all_cols, 1):
        c = ws.cell(row=2, column=ci, value=h)
        style(c, bg=COLORS['light_blue_2'], bold=True, ah='center')
    ws.row_dimensions[2].height = 28

    # Data rows
    row = 3
    row_toggle = False
    for dept, data_row in pivot.iterrows():
        bg = COLORS['row_alt'] if row_toggle else COLORS['white']
        row_toggle = not row_toggle
        ws.cell(row=row, column=1, value=str(dept))
        style(ws.cell(row=row, column=1), bg=bg, ah='left', bold=False)
        for ci, col_name in enumerate(all_cols[1:], 2):
            val = int(data_row.get(col_name, 0))
            cell = ws.cell(row=row, column=ci, value=val if val else '')
            bg_cell = COLORS['light_blue_2'] if col_name == 'Total' else bg
            style(cell, bg=bg_cell, ah='center', bold=(col_name == 'Total'))
        row += 1

    # Grand total row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=1)
    style(ws.cell(row=row, column=1, value='TOTAL'),
          bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
    for ci, col_name in enumerate(all_cols[1:], 2):
        total_val = int(pivot[col_name].sum())
        style(ws.cell(row=row, column=ci, value=total_val),
              bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
    ws.row_dimensions[row].height = 24

    # Column widths
    ws.column_dimensions['A'].width = 32
    for ci in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 11 if ci < n_cols else 10

    ws.freeze_panes = 'B3'
    print("Sheet 1: Dept Rx Trend created")


# ---------------------------------------------------------------------------
# Sheet 2: Opportunities Captured
# ---------------------------------------------------------------------------

def create_opportunities_sheet(wb, opp_df, end_date, total_prescriptions):
    ws = wb.create_sheet("Opportunities Captured")

    task_type_mapping = {
        'ip_admission': 'IP Admission',
        'obstetrics':   'Obstetrics',
        'radiology_test': 'Radiology',
        'lab_test':     'Lab Tests',
        'follow_up':    'OPD Follow Up',
        'referral':     'Referral',
        'medication':   'Medication',
        'procedure':    'Procedure',
        'vaccination':  'Vaccination',
    }

    # Title
    ws.merge_cells('A1:C1')
    ws['A1'] = f"Opportunities Captured  –  {end_date.strftime('%d %b %Y')}"
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Total prescriptions info row
    ws.merge_cells('A2:C2')
    ws['A2'] = f"Total Prescriptions (Base): {int(total_prescriptions)}"
    style(ws['A2'], bg=COLORS['light_blue_2'], bold=True, ah='center')
    ws.row_dimensions[2].height = 22

    # Column headers
    for ci, h in enumerate(['Actionables', 'Count', 'Distribution'], 1):
        style(ws.cell(row=3, column=ci, value=h), bg=COLORS['light_blue'], bold=True, ah='center')
    ws.row_dimensions[3].height = 24

    row = 4
    if opp_df.empty:
        ws.merge_cells('A4:C4')
        style(ws.cell(row=4, column=1, value="No opportunities data found."),
              bg=COLORS['peach'], bold=True, ah='center')
    else:
        for _, dr in opp_df.iterrows():
            task_type = dr['task_type']
            count     = int(dr['count'])
            dist_pct  = _pct_int(count, total_prescriptions)
            style(ws.cell(row=row, column=1, value=task_type_mapping.get(task_type, task_type)),
                  ah='left')
            style(ws.cell(row=row, column=2, value=count),  ah='center')
            style(ws.cell(row=row, column=3, value=f"{dist_pct}%"), ah='center')
            row += 1

        # Total row
        total_opp = int(opp_df['count'].sum())
        for ci, v in enumerate(['TOTAL', total_opp, '100%'], 1):
            style(ws.cell(row=row, column=ci, value=v),
                  bg=COLORS['light_blue_2'], bold=True, ah='center')

    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 14
    print("Sheet 2: Opportunities Captured created")


# ---------------------------------------------------------------------------
# Shared engagement sheet builder
# ---------------------------------------------------------------------------

def _write_engagement_sheet(wb, sheet_title, date_label, rows_data,
                             col1_header, col2_header, dept_band_label_fn):
    """
    rows_data: list of dicts with keys:
        col1, col2, metrics, is_dept_band, is_total_row
    """
    ws = wb.create_sheet(sheet_title)
    n_metric  = len(METRIC_COLS)
    n_cols    = 2 + n_metric
    last_col  = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = f"{sheet_title}  ({date_label})"
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Header row
    style(ws.cell(row=2, column=1, value=col1_header),
          bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    style(ws.cell(row=2, column=2, value=col2_header),
          bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    for mi, (header, *_) in enumerate(METRIC_COLS):
        style(ws.cell(row=2, column=3 + mi, value=header),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 38

    widths = [30, 24, 16, 18, 16, 12, 12, 12, 14, 12, 16, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 3
    for rd in rows_data:
        m = rd['metrics']
        if rd.get('is_total_row'):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            style(ws.cell(row=row, column=1, value=rd['col1']),
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
            for mi, (_, resolver, *_) in enumerate(METRIC_COLS):
                style(ws.cell(row=row, column=3 + mi, value=resolver(m)),
                      bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center')
            ws.row_dimensions[row].height = 24
        elif rd.get('is_dept_band'):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            style(ws.cell(row=row, column=1, value=dept_band_label_fn(rd['col1'])),
                  bg=COLORS['dept_band'], fc=COLORS['white'], bold=True, ah='center', size=12)
            for mi, (_, resolver, *_) in enumerate(METRIC_COLS):
                style(ws.cell(row=row, column=3 + mi, value=resolver(m)),
                      bg=COLORS['dept_band'], fc=COLORS['white'], bold=True, ah='center')
            ws.row_dimensions[row].height = 22
        else:
            style(ws.cell(row=row, column=1, value=rd['col1'] or ''),
                  bg=COLORS['light_blue_2'], bold=True, ah='center')
            style(ws.cell(row=row, column=2, value=rd['col2'] or ''),
                  bg=COLORS['light_blue_2'], bold=True, ah='center')
            for mi, (_, resolver, bg, fc, bold) in enumerate(METRIC_COLS):
                style(ws.cell(row=row, column=3 + mi, value=resolver(m)),
                      bg=bg, fc=fc, bold=bold, ah='center')
        row += 1

    ws.freeze_panes = 'A3'
    return ws


# ---------------------------------------------------------------------------
# Sheet 3: Patient Engagement (Counsellor-wise, grouped under dept bands)
# ---------------------------------------------------------------------------

def create_counsellor_engagement_sheet(wb, eng_df, pending_df, end_date, start_date, date_label):
    if not eng_df.empty:
        eng_df = eng_df.copy()
        eng_df['department'] = eng_df['department'].apply(normalize_dept)

    # Build pending lookup
    pending_by_dept_agent = {}
    pending_by_dept       = {}
    pending_by_agent      = {}
    pending_agent_meta    = {}
    pending_agent_dept    = {}

    if not pending_df.empty:
        pdf = pending_df.copy()
        pdf['department'] = pdf['department'].apply(normalize_dept)
        for dept, sub in pdf.groupby('department', sort=False):
            pending_by_dept[dept] = _calculate_pending(sub, end_date)
        for agent_id, sub in pdf.groupby('agent_id', sort=False):
            pending_by_agent[agent_id] = _calculate_pending(sub, end_date)
            pending_agent_meta[agent_id] = sub.iloc[0].get('agent_name') or 'Unknown'
            pending_agent_dept[agent_id] = sub['department'].value_counts().idxmax()

    # Build dept-agent metrics from engagement data
    dept_agent_metrics = {}
    seen_agent_ids = set()

    if not eng_df.empty:
        for (dept, agent_name), sub in eng_df.groupby(['department', 'agent_name'], sort=False):
            m = _compute_metrics(sub)
            agent_ids = sub['agent_id'].unique().tolist()
            seen_agent_ids.update(agent_ids)
            m['pending'] = sum(pending_by_agent.get(aid, 0) for aid in agent_ids)
            dept_agent_metrics[(dept, agent_name or 'Unknown')] = m

    # Add pending-only agents
    for agent_id, pend_cnt in pending_by_agent.items():
        if agent_id in seen_agent_ids or pend_cnt == 0:
            continue
        dept = pending_agent_dept.get(agent_id, 'Unknown')
        name = pending_agent_meta.get(agent_id, str(agent_id))
        m = _compute_metrics(eng_df.iloc[0:0])
        m['pending'] = pend_cnt
        dept_agent_metrics[(dept, name)] = m

    # Sort departments by total outreach desc
    active_metrics   = {k: v for k, v in dept_agent_metrics.items() if v['outreach'] > 0}
    inactive_metrics = {k: v for k, v in dept_agent_metrics.items() if v['outreach'] == 0}

    dept_outreach = {}
    for (dept, _), m in active_metrics.items():
        dept_outreach[dept] = dept_outreach.get(dept, 0) + m['outreach']
    sorted_depts = sorted(dept_outreach.keys(), key=lambda d: dept_outreach[d], reverse=True)

    rows_data = []
    for dept in sorted_depts:
        dept_agents = [(a, m) for (d, a), m in active_metrics.items() if d == dept]
        if not dept_agents:
            continue

        # Dept band metrics
        if not eng_df.empty:
            dept_df = eng_df[eng_df['department'] == dept]
            active_names = {a for (a, _) in dept_agents}
            dept_df = dept_df[dept_df['agent_name'].isin(active_names)]
            dm = _compute_metrics(dept_df)
        else:
            dm = _compute_metrics(eng_df.iloc[0:0])
        dm['pending'] = sum(m['pending'] for (_, m) in dept_agents)

        rows_data.append({'col1': dept, 'col2': '', 'metrics': dm, 'is_dept_band': True})
        dept_agents.sort(key=lambda x: (x[1]['outreach'], x[1]['pending']), reverse=True)
        for agent, m in dept_agents:
            rows_data.append({'col1': agent, 'col2': agent, 'metrics': m})

    # Grand total
    if not eng_df.empty and active_metrics:
        active_names_all = {a for (_, a) in active_metrics}
        grand = _compute_metrics(eng_df[eng_df['agent_name'].isin(active_names_all)])
    else:
        grand = _compute_metrics(eng_df.iloc[0:0])
    grand['pending'] = sum(m['pending'] for m in active_metrics.values())
    rows_data.append({'col1': 'TOTAL', 'col2': '', 'metrics': grand, 'is_total_row': True})

    ws = _write_engagement_sheet(
        wb,
        sheet_title="Patient Engagement (Counsellor)",
        date_label=date_label,
        rows_data=rows_data,
        col1_header='Department / Counsellor',
        col2_header='Counsellor',
        dept_band_label_fn=lambda d: f"DEPARTMENT: {d}",
    )

    # Zero-outreach counsellors on a separate sheet
    if inactive_metrics:
        rows_inactive = []
        for dept in sorted({d for (d, _) in inactive_metrics}):
            agents = [(a, m) for (d, a), m in inactive_metrics.items() if d == dept]
            agents.sort(key=lambda x: x[1]['pending'], reverse=True)
            dm0 = _compute_metrics(eng_df.iloc[0:0])
            dm0['pending'] = sum(m['pending'] for (_, m) in agents)
            rows_inactive.append({'col1': dept, 'col2': '', 'metrics': dm0, 'is_dept_band': True})
            for agent, m in agents:
                rows_inactive.append({'col1': agent, 'col2': agent, 'metrics': m})
        grand0 = _compute_metrics(eng_df.iloc[0:0])
        grand0['pending'] = sum(m['pending'] for m in inactive_metrics.values())
        rows_inactive.append({'col1': 'TOTAL', 'col2': '', 'metrics': grand0, 'is_total_row': True})

        _write_engagement_sheet(
            wb,
            sheet_title="Counsellor - No Outreach",
            date_label=date_label,
            rows_data=rows_inactive,
            col1_header='Department / Counsellor',
            col2_header='Counsellor',
            dept_band_label_fn=lambda d: f"DEPARTMENT: {d}",
        )

    print("Sheet 3: Patient Engagement (Counsellor) created")


# ---------------------------------------------------------------------------
# Sheet 4: Patient Engagement (Department-wise summary)
# ---------------------------------------------------------------------------

def create_dept_engagement_sheet(wb, eng_df, pending_df, end_date, date_label):
    if not eng_df.empty:
        eng_df = eng_df.copy()
        eng_df['department'] = eng_df['department'].apply(normalize_dept)

    pending_by_dept = {}
    if not pending_df.empty:
        pdf = pending_df.copy()
        pdf['department'] = pdf['department'].apply(normalize_dept)
        for dept, sub in pdf.groupby('department', sort=False):
            pending_by_dept[dept] = _calculate_pending(sub, end_date)

    # Compute dept-level metrics
    dept_metrics = {}
    all_depts_from_eng  = set()
    all_depts_from_pend = set(pending_by_dept.keys())

    if not eng_df.empty:
        for dept, sub in eng_df.groupby('department', sort=False):
            m = _compute_metrics(sub)
            m['pending'] = pending_by_dept.get(dept, 0)
            dept_metrics[dept] = m
            all_depts_from_eng.add(dept)

    # Depts that only appear in pending (no calls)
    for dept in all_depts_from_pend - all_depts_from_eng:
        m = _compute_metrics(eng_df.iloc[0:0])
        m['pending'] = pending_by_dept[dept]
        dept_metrics[dept] = m

    sorted_depts = sorted(dept_metrics.items(),
                          key=lambda x: (x[1]['outreach'], x[1]['pending']), reverse=True)

    rows_data = []
    for dept, m in sorted_depts:
        rows_data.append({'col1': dept, 'col2': dept, 'metrics': m})

    # Grand total
    if not eng_df.empty:
        grand = _compute_metrics(eng_df)
    else:
        grand = _compute_metrics(eng_df.iloc[0:0])
    grand['pending'] = sum(m['pending'] for m in dept_metrics.values())
    rows_data.append({'col1': 'TOTAL', 'col2': '', 'metrics': grand, 'is_total_row': True})

    _write_engagement_sheet(
        wb,
        sheet_title="Patient Engagement (Dept)",
        date_label=date_label,
        rows_data=rows_data,
        col1_header='Department',
        col2_header='Department',
        dept_band_label_fn=lambda d: d,  # never called; no dept bands in this sheet
    )
    print("Sheet 4: Patient Engagement (Dept) created")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    start_date, end_date, center_name = get_date_input()

    print("Fetching department-wise prescription trend...")
    dept_rx_df = fetch_dept_rx_trend(start_date, end_date, center_name)

    print("Fetching opportunities data...")
    opp_df = fetch_opportunities(start_date, end_date, center_name)
    total_rx = fetch_total_prescriptions(start_date, end_date, center_name)

    print("Fetching patient engagement data...")
    eng_df = fetch_engagement_data(start_date, end_date, center_name)

    print("Fetching pending data...")
    pending_df = fetch_pending_data(center_name)

    # Default fill for missing columns in eng_df
    if not eng_df.empty:
        if 'is_transferred' not in eng_df.columns:
            eng_df['is_transferred'] = 0
        eng_df['is_transferred'] = eng_df['is_transferred'].fillna(0).astype(int)
        if 'priority_status' not in eng_df.columns:
            eng_df['priority_status'] = None
        if 'call_reason' not in eng_df.columns:
            eng_df['call_reason'] = ''
        eng_df['call_reason'] = eng_df['call_reason'].fillna('')

    date_label = _date_label(start_date, end_date)

    wb = Workbook()
    wb.remove(wb.active)  # remove default empty sheet

    create_dept_rx_trend_sheet(wb, dept_rx_df, start_date, end_date)
    create_opportunities_sheet(wb, opp_df, end_date, total_rx)
    create_counsellor_engagement_sheet(wb, eng_df, pending_df, end_date, start_date, date_label)
    create_dept_engagement_sheet(wb, eng_df, pending_df, end_date, date_label)

    # Output filename
    ts    = datetime.now().strftime('%d-%m-%Y')
    fname = f"Ramaiah_Analytics_{ts}.xlsx"
    wb.save(fname)
    print(f"\nReport saved: {fname}")


if __name__ == "__main__":
    main()
