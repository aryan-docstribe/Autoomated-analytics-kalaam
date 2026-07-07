r"""
ESC Scorecard — Shiva.n & Sri.Hari Agent Performance
======================================================
Three sheets:
  Sheet 1 — "Outreach Trend"
    Day-by-day call counts (Total Calls, Connected, Not Connected)
    for both agents side-by-side, with a combo chart.

  Sheet 2 — "Shiva.n Performance"
    Patient Engagement Performance for shiva.n@kalaam.com
    with Follow Up broken down into all workflow_status sub-buckets:
    Cost Help | Estimate (Insurance/Loan) | Waiting for Reports |
    On Medications | Second Opinion | Medical Clearance | Follow Up (plain)

  Sheet 3 — "Sri.Hari Performance"
    Same layout as Sheet 2 for Sri.hari@kalaam.com
"""

import os
import socket
import psycopg2
import psycopg2.extras
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

load_dotenv()

# ── Agents ────────────────────────────────────────────────────────────────────
AGENTS = [
    ('RE9bCUlKmVMLjNY6StgDVKNwwv22', 'shiva.n@kalaam.com',  'NAGAM SIVA NAGA PRASAD',  'Shiva.n'),
    ('wlzReg1NmOakrUjs4DXhKp5vHp63', 'sri.hari@kalaam.com', 'PYARAKA SRI HARI',         'Sri.Hari'),
]

# ── Colors ────────────────────────────────────────────────────────────────────
C = {
    'dark_blue':   '1F4E78',
    'mid_blue':    '2E75B6',
    'light_blue':  'D6E4F5',
    'light_blue2': 'BDD7EE',
    'light_green': 'C6E0B4',
    'green':       '70AD47',
    'dark_green':  '548235',
    'red':         'C00000',
    'orange':      'FFC000',
    'peach':       'FCE4D6',
    'white':       'FFFFFF',
    'black':       '000000',
    'gray':        'F2F2F2',
    'gray2':       'D9D9D9',
    'purple':      '7030A0',
    'teal':        '00B0F0',
    'yellow':      'FFFF00',
    'gold':        'ED7D31',
}

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',
]

# Follow-up sub-bucket display config: (workflow_status, label, color)
FOLLOWUP_BUCKETS = [
    ('follow_up',                  'Follow Up (General)',        'light_blue'),
    ('cost_help',                  'Cost Help',                  'peach'),
    ('insurance_loan_pending',     'Estimate / Insurance-Loan',  'orange'),
    ('waiting_for_doctor_reports', 'Waiting for Reports',        'gray2'),
    ('on_medications',             'On Medications',             'light_green'),
    ('second_opinion',             'Second Opinion',             'light_blue2'),
    ('medical_clearance_pending',  'Medical Clearance Pending',  'purple'),
]
# All statuses that are "follow-up" family
FOLLOWUP_STATUS_SET = {b[0] for b in FOLLOWUP_BUCKETS}


# ── DB ────────────────────────────────────────────────────────────────────────
def get_db_connection():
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


# ── Cell styling ──────────────────────────────────────────────────────────────
def style(cell, bg=None, fc='000000', bold=False, ah='center', av='center',
          wrap=True, border=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical=av, wrap_text=wrap)
    if border:
        t = Side(style='thin')
        cell.border = Border(left=t, right=t, top=t, bottom=t)


# ── Date helpers ──────────────────────────────────────────────────────────────
def get_date_input():
    while True:
        try:
            s = input("Enter START date (DD-MM-YYYY): ").strip()
            start = datetime.strptime(s, "%d-%m-%Y").date()
            e = input("Enter END   date (DD-MM-YYYY): ").strip()
            end = datetime.strptime(e, "%d-%m-%Y").date()
            if start > end:
                print("Start must be ≤ End. Try again.\n")
                continue
            return start, end
        except ValueError:
            print("Invalid format. Use DD-MM-YYYY.\n")


def date_label(start, end):
    if start == end:
        return start.strftime('%d %b %Y')
    return f"{start.strftime('%d %b')} – {end.strftime('%d %b %Y')}"


# ══════════════════════════════════════════════════════════════════════════════
# DATA FETCHING
# ══════════════════════════════════════════════════════════════════════════════

def fetch_outreach_trend(start_date, end_date):
    """Day × Agent call trend (total calls + connected) for both agents."""
    agent_emails = [a[1] for a in AGENTS]
    sql = """
    SELECT
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date  AS call_date,
        LOWER(u.email)                                      AS agent_email,
        COUNT(*)                                            AS total_calls,
        COUNT(CASE WHEN ch.call_status = 'connected' THEN 1 END) AS connected_calls,
        COUNT(DISTINCT ch.patient_id)                       AS unique_patients,
        COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' THEN ch.patient_id END) AS connected_patients
    FROM public.call_history ch
    JOIN public.users u ON u.id = ch.created_by_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
      AND LOWER(u.email) = ANY(%s)
      AND ch.created_by_id != ALL(%s)
    GROUP BY
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date,
        LOWER(u.email)
    ORDER BY call_date, agent_email;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, agent_emails, EXCLUDED_IDS))
    return df


def fetch_agent_engagement(start_date, end_date, agent_email):
    """Full call_history + visits_actions engagement data for one agent."""
    sql = """
    WITH calls AS (
        SELECT
            ch.id           AS call_id,
            ch.patient_id,
            ch.call_status,
            ch.call_reason,
            ch.meta_data
        FROM public.call_history ch
        JOIN public.users u ON u.id = ch.created_by_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND LOWER(u.email) = %s
          AND ch.created_by_id != ALL(%s)
    ),
    -- Resolve each patient's best workflow_status via ip_admission > procedure > patients table
    priority_candidates AS (
        SELECT c.patient_id, 1 AS pri, va.workflow_status AS ws, va.workflow_secondary_status AS wss
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS aid
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE va.action_type = 'ip_admission' AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT c.patient_id, 2, va.workflow_status, va.workflow_secondary_status
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS aid
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE va.action_type = 'procedure' AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT p.id, 3, p.workflow_status, NULL
        FROM public.patients p
        WHERE p.id IN (SELECT DISTINCT patient_id FROM calls)
    ),
    priority_status AS (
        SELECT DISTINCT ON (patient_id)
            patient_id, ws AS priority_status, wss AS priority_secondary
        FROM priority_candidates
        WHERE ws IS NOT NULL AND TRIM(ws) <> ''
        ORDER BY patient_id, pri, patient_id
    )
    SELECT
        c.call_id,
        c.patient_id,
        c.call_status,
        c.call_reason,
        COALESCE(ps.priority_status,   '') AS priority_status,
        COALESCE(ps.priority_secondary,'') AS priority_secondary
    FROM calls c
    LEFT JOIN priority_status ps ON ps.patient_id = c.patient_id;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, agent_email.lower(), EXCLUDED_IDS))
    return df


def fetch_followup_breakdown(start_date, end_date, agent_email):
    """
    For the date range, get per-patient workflow_status from their visits_actions
    (ip_admission priority) to break down Follow Up into sub-buckets.
    Only connected patients are counted.
    """
    sql = """
    WITH calls AS (
        SELECT DISTINCT ch.patient_id
        FROM public.call_history ch
        JOIN public.users u ON u.id = ch.created_by_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND LOWER(u.email) = %s
          AND ch.call_status = 'connected'
          AND ch.created_by_id != ALL(%s)
    ),
    all_tasks AS (
        SELECT
            ch2.patient_id,
            va.workflow_status,
            va.action_type,
            1 AS pri
        FROM calls ch2
        JOIN public.call_history ch3 ON ch3.patient_id = ch2.patient_id
        JOIN public.users u2 ON u2.id = ch3.created_by_id
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch3.meta_data->'selected_actions') AS aid
        ) sa ON ch3.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE (ch3.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND LOWER(u2.email) = %s
          AND va.action_type = 'ip_admission'
          AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT ch2.patient_id, p.workflow_status, 'patients_table', 2
        FROM calls ch2
        JOIN public.patients p ON p.id = ch2.patient_id
    ),
    best_status AS (
        SELECT DISTINCT ON (patient_id)
            patient_id, workflow_status
        FROM all_tasks
        WHERE workflow_status IS NOT NULL AND TRIM(workflow_status) <> ''
        ORDER BY patient_id, pri, patient_id
    )
    SELECT workflow_status, COUNT(DISTINCT patient_id) AS patient_count
    FROM best_status
    GROUP BY workflow_status
    ORDER BY patient_count DESC;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn,
                         params=(start_date, end_date, agent_email.lower(), EXCLUDED_IDS,
                                 start_date, end_date, agent_email.lower()))
    return df


# ══════════════════════════════════════════════════════════════════════════════
# METRICS COMPUTATION
# ══════════════════════════════════════════════════════════════════════════════

def pct(num, denom):
    if not denom:
        return 0
    return int(num / denom * 100 + 0.5)


def compute_engagement_metrics(df, fu_df):
    """Returns a dict of all top-level + follow-up breakdown metrics."""
    if df.empty:
        return _empty_metrics()

    outreach  = int(df['patient_id'].nunique())
    conn_mask = df['call_status'].str.lower().str.strip() == 'connected'
    connected = int(df[conn_mask]['patient_id'].nunique())
    not_conn  = max(0, outreach - connected)

    # Connected patients with their best status (one row per patient)
    conn_pts = (df[conn_mask][['patient_id', 'priority_status', 'priority_secondary']]
                .drop_duplicates(subset=['patient_id']))

    # NI from call_reason too
    ni_call_pids = set(
        df[df['call_reason'].str.lower().str.strip().isin(['not_interested', 'notinterested'])]
        ['patient_id'].astype(str).unique()
    )

    visited, booking, not_int = 0, 0, 0
    for _, r in conn_pts.iterrows():
        st = str(r['priority_status']).strip().lower()
        pid = str(r['patient_id'])
        if st == 'visited':
            visited += 1
        elif st == 'booking':
            booking += 1
        elif st == 'not_interested' or pid in ni_call_pids:
            not_int += 1

    total_followup = max(0, connected - visited - booking - not_int)

    # Follow-up sub-bucket counts from fu_df
    fu_counts = {}
    if not fu_df.empty:
        for _, row in fu_df.iterrows():
            ws = str(row['workflow_status']).strip().lower()
            cnt = int(row['patient_count'])
            fu_counts[ws] = cnt

    # Break down followup sub-buckets only for patients in the follow-up pool
    # We'll use fu_counts but cap total at total_followup to avoid double-counting
    fu_sub = {}
    for ws, _label, _color in FOLLOWUP_BUCKETS:
        fu_sub[ws] = fu_counts.get(ws, 0)

    return dict(
        outreach=outreach,
        connected=connected,
        connected_pct=pct(connected, outreach),
        not_connected=not_conn,
        not_connected_pct=pct(not_conn, outreach),
        visited=visited,
        booking=booking,
        not_interested=not_int,
        follow_up_total=total_followup,
        care_impact_rate=pct(visited + booking, connected),
        **{f'fu_{ws}': fu_sub.get(ws, 0) for ws, _, _ in FOLLOWUP_BUCKETS}
    )


def _empty_metrics():
    m = dict(outreach=0, connected=0, connected_pct=0, not_connected=0,
             not_connected_pct=0, visited=0, booking=0, not_interested=0,
             follow_up_total=0, care_impact_rate=0)
    for ws, _, _ in FOLLOWUP_BUCKETS:
        m[f'fu_{ws}'] = 0
    return m


# ══════════════════════════════════════════════════════════════════════════════
# SHEET BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def build_outreach_trend_sheet(wb, trend_df, start_date, end_date):
    """Sheet 1: Day-by-day call trend for both agents with combo chart."""
    ws = wb.create_sheet("Outreach Trend")

    agent_short = [a[3] for a in AGENTS]  # ['Shiva.n', 'Sri.Hari']
    agent_emails_lower = [a[1].lower() for a in AGENTS]

    # Build date spine
    all_dates = sorted(trend_df['call_date'].unique()) if not trend_df.empty else []

    # Pivot by agent × date
    pivot = {}
    for em in agent_emails_lower:
        sub = trend_df[trend_df['agent_email'] == em]
        pivot[em] = {str(r['call_date']): r for _, r in sub.iterrows()}

    # ── Title ─────────────────────────────────────────────────────────────────
    total_cols = 1 + len(AGENTS) * 3   # Date + (total, connected, not_conn) × 2
    last = get_column_letter(total_cols)
    ws.merge_cells(f'A1:{last}1')
    ws['A1'] = f"Daily Outreach Trend  |  {date_label(start_date, end_date)}"
    style(ws['A1'], bg=C['dark_blue'], fc=C['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # ── Agent header bands ────────────────────────────────────────────────────
    ws.merge_cells('B2:D2')
    ws.cell(row=2, column=2, value=agent_short[0])
    style(ws.cell(row=2, column=2), bg=C['mid_blue'], fc=C['white'], bold=True, ah='center')
    ws.merge_cells('E2:G2')
    ws.cell(row=2, column=5, value=agent_short[1])
    style(ws.cell(row=2, column=5), bg=C['gold'], fc=C['white'], bold=True, ah='center')

    # ── Column headers ────────────────────────────────────────────────────────
    col_headers = ['Date',
                   'Total Calls', 'Connected', 'Not Connected',
                   'Total Calls', 'Connected', 'Not Connected']
    for ci, h in enumerate(col_headers, 1):
        bg = C['dark_blue'] if ci == 1 else (C['mid_blue'] if ci <= 4 else C['gold'])
        style(ws.cell(row=3, column=ci, value=h),
              bg=bg, fc=C['white'], bold=True, ah='center')
    ws.row_dimensions[3].height = 28

    # ── Data ──────────────────────────────────────────────────────────────────
    row = 4
    row_alt = False
    for d in all_dates:
        ds = str(d)
        bg = C['gray'] if row_alt else C['white']
        row_alt = not row_alt

        date_label_str = pd.Timestamp(d).strftime('%d %b %Y')
        style(ws.cell(row=row, column=1, value=date_label_str), bg=bg, bold=True, ah='center')

        for ci, em in enumerate(agent_emails_lower):
            base_col = 2 + ci * 3
            rec  = pivot[em].get(ds)
            tc   = int(rec['total_calls'])      if rec is not None else 0
            conn = int(rec['connected_calls'])  if rec is not None else 0
            nc   = tc - conn

            tc_bg   = C['mid_blue']  if ci == 0 else C['gold']
            conn_bg = C['light_green']
            nc_bg   = C['peach']

            style(ws.cell(row=row, column=base_col,     value=tc),   bg=tc_bg,   fc=C['white'], bold=True, ah='center')
            style(ws.cell(row=row, column=base_col + 1, value=conn), bg=conn_bg, bold=True, ah='center')
            style(ws.cell(row=row, column=base_col + 2, value=nc),   bg=nc_bg,   bold=True, ah='center')
        row += 1

    # ── Totals row ─────────────────────────────────────────────────────────────
    style(ws.cell(row=row, column=1, value='TOTAL'),
          bg=C['dark_green'], fc=C['white'], bold=True, ah='center')
    for ci, em in enumerate(agent_emails_lower):
        sub = trend_df[trend_df['agent_email'] == em]
        base_col = 2 + ci * 3
        tc   = int(sub['total_calls'].sum())    if not sub.empty else 0
        conn = int(sub['connected_calls'].sum()) if not sub.empty else 0
        nc   = tc - conn
        style(ws.cell(row=row, column=base_col,     value=tc),   bg=C['dark_green'], fc=C['white'], bold=True, ah='center')
        style(ws.cell(row=row, column=base_col + 1, value=conn), bg=C['dark_green'], fc=C['white'], bold=True, ah='center')
        style(ws.cell(row=row, column=base_col + 2, value=nc),   bg=C['dark_green'], fc=C['white'], bold=True, ah='center')
    ws.row_dimensions[row].height = 24

    # ── Column widths ─────────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 16
    for ci in range(2, total_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 14

    ws.freeze_panes = 'A4'

    # ── Chart: Total calls per agent per day ───────────────────────────────────
    if all_dates:
        # Write a mini chart-data block to the right
        chart_start_col = total_cols + 2
        chart_start_row = 3

        # Headers
        ws.cell(row=chart_start_row, column=chart_start_col,     value='Date')
        ws.cell(row=chart_start_row, column=chart_start_col + 1, value=agent_short[0])
        ws.cell(row=chart_start_row, column=chart_start_col + 2, value=agent_short[1])

        for ri, d in enumerate(all_dates, start=chart_start_row + 1):
            ds = str(d)
            ws.cell(row=ri, column=chart_start_col,     value=pd.Timestamp(d).strftime('%d %b'))
            for ci, em in enumerate(agent_emails_lower):
                rec = pivot[em].get(ds)
                ws.cell(row=ri, column=chart_start_col + 1 + ci,
                        value=int(rec['total_calls']) if rec is not None else 0)

        chart_data_end = chart_start_row + len(all_dates)

        bar = BarChart()
        bar.type = 'col'
        bar.style = 10
        bar.title = None
        bar.y_axis.title = 'Total Calls'
        bar.height = 12
        bar.width = 22

        data = Reference(ws, min_col=chart_start_col + 1, max_col=chart_start_col + 2,
                         min_row=chart_start_row, max_row=chart_data_end)
        cats = Reference(ws, min_col=chart_start_col,
                         min_row=chart_start_row + 1, max_row=chart_data_end)
        bar.add_data(data, titles_from_data=True)
        bar.set_categories(cats)

        if len(bar.series) > 0:
            bar.series[0].graphicalProperties.solidFill = C['mid_blue']
        if len(bar.series) > 1:
            bar.series[1].graphicalProperties.solidFill = C['gold']

        chart_anchor_col = get_column_letter(chart_start_col)
        ws.add_chart(bar, f'{chart_anchor_col}{chart_start_row + len(all_dates) + 2}')

    print("Sheet 1 'Outreach Trend' created.")


def build_engagement_sheet(wb, sheet_name, display_name, metrics, start_date, end_date):
    """Sheets 2 & 3: Patient Engagement Performance with follow-up breakdown."""
    ws = wb.create_sheet(sheet_name)
    n_cols = 3

    def merge_write(r, c1, c2, value, **kw):
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        style(ws.cell(row=r, column=c1, value=value), **kw)
        for c in range(c1 + 1, c2 + 1):
            style(ws.cell(row=r, column=c), **{k: v for k, v in kw.items() if k != 'value'})

    # ── Title ─────────────────────────────────────────────────────────────────
    merge_write(1, 1, n_cols,
                f"{display_name}  —  Patient Engagement Performance  |  {date_label(start_date, end_date)}",
                bg=C['dark_blue'], fc=C['white'], bold=True, size=13)
    ws.row_dimensions[1].height = 34

    row = 2

    def metric_row(label, value_str, label_bg=None, val_bg=None, bold_val=True, fc_val='000000'):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        style(ws.cell(row=row, column=1, value=label),
              bg=label_bg, bold=True, ah='left')
        for c in range(2, 3):
            style(ws.cell(row=row, column=c), bg=label_bg)
        style(ws.cell(row=row, column=3, value=value_str),
              bg=val_bg or label_bg, bold=bold_val, fc=fc_val, ah='center')
        row += 1

    def section_header(label):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        style(ws.cell(row=row, column=1, value=label),
              bg=C['mid_blue'], fc=C['white'], bold=True, ah='center', size=11)
        ws.row_dimensions[row].height = 22
        row += 1

    # ── Outreach block ────────────────────────────────────────────────────────
    section_header("OUTREACH")
    metric_row('Unique Patient Outreach',
               str(metrics['outreach']),
               label_bg=None, val_bg=None)
    metric_row('Total Patient Educated (Connected)',
               f"{metrics['connected']}  ({metrics['connected_pct']}%)",
               label_bg=C['light_blue'], val_bg=C['light_blue'])
    metric_row('Not Connected',
               f"{metrics['not_connected']}  ({metrics['not_connected_pct']}%)",
               label_bg=C['peach'], val_bg=C['peach'])

    # ── Outcomes block ────────────────────────────────────────────────────────
    section_header("OUTCOMES  (of connected patients)")
    metric_row('Visited (Completed)',
               str(metrics['visited']),
               label_bg=C['light_green'], val_bg=C['light_green'])
    metric_row('Bookings',
               str(metrics['booking']),
               label_bg=C['light_green'], val_bg=C['light_green'])
    metric_row('Not Interested',
               str(metrics['not_interested']),
               label_bg=C['red'], fc_val=C['white'], val_bg=C['red'])
    metric_row('Care Impact Rate  (Visited + Bookings / Connected)',
               f"{metrics['care_impact_rate']}%",
               label_bg=C['green'], fc_val=C['white'], val_bg=C['green'])

    # ── Follow-up breakdown ───────────────────────────────────────────────────
    section_header(f"FOLLOW UP BREAKDOWN  (total: {metrics['follow_up_total']})")
    for ws_key, label, color in FOLLOWUP_BUCKETS:
        cnt = metrics.get(f'fu_{ws_key}', 0)
        metric_row(label, str(cnt),
                   label_bg=C.get(color, C['gray']),
                   val_bg=C.get(color, C['gray']))

    # ── Column widths ─────────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 38
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 18

    ws.freeze_panes = 'A2'
    print(f"Sheet '{sheet_name}' created.")


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print("=== ESC Scorecard  |  Shiva.n & Sri.Hari ===\n")
    start_date, end_date = get_date_input()

    print("\nFetching outreach trend …")
    trend_df = fetch_outreach_trend(start_date, end_date)

    wb = Workbook()
    wb.remove(wb.active)   # remove default empty sheet

    # Sheet 1
    build_outreach_trend_sheet(wb, trend_df, start_date, end_date)

    # Sheets 2 & 3 — per agent
    for agent_id, email, full_name, short in AGENTS:
        print(f"Fetching engagement data for {short} ({email}) …")
        eng_df = fetch_agent_engagement(start_date, end_date, email)
        fu_df  = fetch_followup_breakdown(start_date, end_date, email)
        m = compute_engagement_metrics(eng_df, fu_df)
        build_engagement_sheet(wb, f"{short} Performance", full_name, m, start_date, end_date)

    # Save
    fname = f"ESC_Scorecard_{start_date.strftime('%d%b%Y')}_to_{end_date.strftime('%d%b%Y')}.xlsx"
    wb.save(fname)
    print(f"\nSaved → {fname}")


if __name__ == '__main__':
    main()
