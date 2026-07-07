r"""
Continental Pilot — Individual Counsellor Summary Report
Format: Simple flat table per counsellor.

Row order:
  Outreach | Connected | Not Connected | Visited | Scheduled (booking) |
  Follow Up → sub-rows (raw DB status) | Not Interested
"""

import os, socket, psycopg2, pandas as pd
from datetime import date
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

END_DATE = date(2026, 6, 27)

COUNSELLORS = [
    ('sri.hari@kalaam.com',  'Sri Hari'),
    ('shiva.n@kalaam.com',   'Shiva N'),
]

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',
]

# ── Colors matching the screenshot ──────────────────────────────────────────
C = {
    'navy':        '1F3864',
    'dark_green':  '1D6B4E',
    'mid_green':   '2E8B57',
    'dark_red':    'A93226',
    'purple':      '6B3FA0',
    'orange':      'E07B00',
    'white':       'FFFFFF',
    'black':       '000000',
    'light_gray':  'F5F5F5',
    'cream':       'FEF3E2',
    'visited_fg':  '2E8B57',
    'booking_fg':  '2E8B57',
    'ni_fg':       'A93226',
    'fu_fg':       'E07B00',
    'header_bg':   '1F3864',
}


def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        with socket.create_connection((host, int(port)), timeout=connect_timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"DB not reachable: {e}") from e
    kw = dict(host=host, database='continental-pilot', user=os.getenv('DB_USER'),
              password=os.getenv('DB_PASSWORD'), port=port, connect_timeout=connect_timeout)
    if sslmode:
        kw['sslmode'] = sslmode
    return psycopg2.connect(**kw)


def _pct(num, denom):
    if not denom:
        return 0
    return round(num / denom * 100, 1)


def _pct_int(num, denom):
    if not denom:
        return 0
    return int(num / denom * 100 + 0.5)


def fetch_metrics(conn, email: str) -> dict:
    """
    Compute all summary metrics for one counsellor.
    Priority status chain: P1=ip_admission(ipd), P2=procedure(ipd), P3=patients.workflow_status
    Follow-up breakdown uses call_reason for granular sub-buckets.
    """
    sql = """
    WITH calls AS (
        SELECT
            ch.patient_id,
            ch.call_status,
            ch.call_reason,
            ch.meta_data
        FROM public.call_history ch
        JOIN public.users u ON u.id = ch.created_by_id
        WHERE LOWER(TRIM(u.email)) = %(email)s
          AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date <= %(end_date)s
    ),
    scope AS (SELECT DISTINCT patient_id FROM calls),
    p1 AS (
        SELECT c.patient_id, va.workflow_status, 1 AS pri,
               CASE WHEN va.transferred_at IS NOT NULL THEN 1 ELSE 0 END AS is_xfer
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS aid
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE va.action_type = 'ip_admission' AND va.workflow_type = 'ipd'
    ),
    p2 AS (
        SELECT c.patient_id, va.workflow_status, 2 AS pri,
               CASE WHEN va.transferred_at IS NOT NULL THEN 1 ELSE 0 END AS is_xfer
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS aid
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE va.action_type = 'procedure' AND va.workflow_type = 'ipd'
    ),
    p3 AS (
        SELECT p.id AS patient_id, p.workflow_status, 3 AS pri, 0 AS is_xfer
        FROM public.patients p WHERE p.id IN (SELECT patient_id FROM scope)
    ),
    all_pri AS (SELECT * FROM p1 UNION ALL SELECT * FROM p2 UNION ALL SELECT * FROM p3),
    best_status AS (
        SELECT DISTINCT ON (patient_id)
            patient_id, workflow_status, is_xfer
        FROM all_pri
        WHERE workflow_status IS NOT NULL AND TRIM(workflow_status) <> ''
        ORDER BY patient_id, pri, is_xfer DESC
    ),
    -- One row per patient with their latest call_reason (for follow-up sub-bucket)
    latest_call_reason AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            LOWER(TRIM(call_reason)) AS call_reason
        FROM calls
        ORDER BY patient_id, call_reason  -- stable pick
    ),
    -- Per-patient: connected flag, priority_status, call_reason
    patient_summary AS (
        SELECT
            s.patient_id,
            MAX(CASE WHEN LOWER(TRIM(c.call_status)) = 'connected' THEN 1 ELSE 0 END) AS is_connected,
            MAX(CASE WHEN LOWER(TRIM(c.call_reason)) IN ('not_interested','notinterested') THEN 1 ELSE 0 END) AS ni_call,
            bs.workflow_status  AS priority_status,
            bs.is_xfer,
            lcr.call_reason
        FROM scope s
        LEFT JOIN calls c ON c.patient_id = s.patient_id
        LEFT JOIN best_status bs ON bs.patient_id = s.patient_id
        LEFT JOIN latest_call_reason lcr ON lcr.patient_id = s.patient_id
        GROUP BY s.patient_id, bs.workflow_status, bs.is_xfer, lcr.call_reason
    )
    SELECT
        patient_id, is_connected, ni_call,
        COALESCE(priority_status, '') AS priority_status,
        is_xfer,
        COALESCE(call_reason, '')     AS call_reason
    FROM patient_summary
    """
    df = pd.read_sql(sql, conn, params={'email': email.strip().lower(), 'end_date': END_DATE})
    if df.empty:
        return {'outreach': 0, 'connected': 0, 'not_conn': 0,
                'conn_pct': 0, 'not_conn_pct': 0, 'care_impact': 0,
                'visited': 0, 'bookings': 0,
                'not_int': 0, 'fu_total': 0, 'fu_breakdown': {}}

    outreach  = len(df)
    connected = int(df['is_connected'].sum())
    not_conn  = outreach - connected

    conn_df = df[df['is_connected'] == 1].copy()

    visited      = 0
    bookings     = 0
    not_int      = 0
    fu_breakdown = {}  # raw_status_label -> count, excludes visited/booking/not_interested

    for _, row in conn_df.iterrows():
        ps   = str(row['priority_status'] or '').strip().lower()
        ni_c = int(row['ni_call'] or 0)

        if ps == 'visited':
            visited += 1
        elif ps == 'booking':
            bookings += 1
        elif ps == 'not_interested' or ni_c:
            not_int += 1
        else:
            label = ps if ps else 'follow_up'
            fu_breakdown[label] = fu_breakdown.get(label, 0) + 1

    fu_total    = sum(fu_breakdown.values())
    care_impact = _pct_int(visited + bookings, connected)

    return {
        'outreach':     outreach,
        'connected':    connected,
        'not_conn':     not_conn,
        'conn_pct':     _pct_int(connected, outreach),
        'not_conn_pct': _pct_int(not_conn, outreach),
        'care_impact':  care_impact,
        'visited':      visited,
        'bookings':     bookings,
        'not_int':      not_int,
        'fu_total':     fu_total,
        'fu_breakdown': fu_breakdown,
    }


def _style(cell, bg=None, fc='000000', bold=False, ah='center', av='center',
           size=11, border=True, wrap=True):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical=av, wrap_text=wrap)
    if border:
        t = Side(style='thin', color='CCCCCC')
        cell.border = Border(left=t, right=t, top=t, bottom=t)


def _merge_style(ws, r1, c1, r2, c2, value, **kw):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(row=r1, column=c1, value=value)
    _style(cell, **kw)
    return cell


def create_counsellor_sheet(wb, name: str, m: dict):
    ws = wb.create_sheet(name)

    # Column layout:
    # A=padding | B=Outcome Category(wide) | C=Patients | D=% Connected | E=gap | F=FU Reason | G=Count | H=% of F/U
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions[get_column_letter(2)].width = 28   # Outcome Category
    ws.column_dimensions[get_column_letter(3)].width = 12   # Patients
    ws.column_dimensions[get_column_letter(4)].width = 14   # % Connected
    ws.column_dimensions[get_column_letter(5)].width = 2    # gap
    ws.column_dimensions[get_column_letter(6)].width = 28   # FU Reason
    ws.column_dimensions[get_column_letter(7)].width = 10   # Count
    ws.column_dimensions[get_column_letter(8)].width = 12   # % of F/U

    for row_n in range(1, 80):
        ws.row_dimensions[row_n].height = 20

    # ── Title (spans both tables) ─────────────────────────────────────────────
    ws.row_dimensions[1].height = 10
    ws.row_dimensions[2].height = 30
    _merge_style(ws, 2, 2, 2, 8,
                 f"{name}  —  Patient Engagement Summary  (up to 27-Jun-2026)",
                 bg=C['navy'], fc=C['white'], bold=True, size=13, ah='center')
    ws.row_dimensions[3].height = 8

    # ── Top stat cards (rows 4-5) ─────────────────────────────────────────────
    ws.row_dimensions[4].height = 38
    ws.row_dimensions[5].height = 20
    ws.row_dimensions[6].height = 10  # spacer

    cards = [
        (2, 3,  str(m['outreach']),                          'Unique Outreach',   C['navy']),
        (4, 5,  f"{m['connected']} ({m['conn_pct']}%)",      'Connected',         C['dark_green']),
        (6, 7,  f"{m['not_conn']} ({m['not_conn_pct']}%)",   'Not Connected',     C['dark_red']),
        (8, 8,  f"{m['care_impact']}%",                      'Care Impact\nRate', C['purple']),
    ]
    for c1, c2, val, label, bg in cards:
        _merge_style(ws, 4, c1, 4, c2, val,
                     bg=bg, fc=C['white'], bold=True, size=22, ah='center')
        _merge_style(ws, 5, c1, 5, c2, label,
                     bg=bg, fc=C['white'], bold=False, size=10, ah='center')

    # ── LEFT TABLE header (row 7) ─────────────────────────────────────────────
    r = 7
    ws.row_dimensions[r].height = 26
    _merge_style(ws, r, 2, r, 2, 'Outcome Category',
                 bg=C['header_bg'], fc=C['white'], bold=True, size=11, ah='center')
    _style(ws.cell(row=r, column=3, value='Patients'),
           bg=C['header_bg'], fc=C['white'], bold=True, size=11, ah='center')
    _style(ws.cell(row=r, column=4, value='% Connected'),
           bg=C['header_bg'], fc=C['white'], bold=True, size=10, ah='center')

    conn_base = m['connected'] if m['connected'] else 1
    r += 1

    # CONNECTED PATIENTS band
    ws.row_dimensions[r].height = 24
    _merge_style(ws, r, 2, r, 2, 'CONNECTED PATIENTS',
                 bg=C['dark_green'], fc=C['white'], bold=True, size=12, ah='left')
    _style(ws.cell(row=r, column=3, value=m['connected']),
           bg=C['dark_green'], fc=C['white'], bold=True, size=12, ah='center')
    _style(ws.cell(row=r, column=4, value=f"{m['conn_pct']}%"),
           bg=C['dark_green'], fc=C['white'], bold=True, size=12, ah='center')
    r += 1

    def sub_row(label, val, fg, bg=None):
        nonlocal r
        bg = bg or C['light_gray']
        ws.row_dimensions[r].height = 22
        _merge_style(ws, r, 2, r, 2, f'  ▸  {label}',
                     bg=bg, fc=fg, bold=False, size=11, ah='left')
        _style(ws.cell(row=r, column=3, value=val),
               bg=bg, fc='333333', size=11, ah='center')
        _style(ws.cell(row=r, column=4, value=f"{_pct(val, conn_base)}%"),
               bg=bg, fc='333333', size=11, ah='center')
        r += 1

    sub_row('Visited',       m['visited'],   C['visited_fg'])
    sub_row('Bookings',      m['bookings'],  C['booking_fg'])
    sub_row('Not Interested',m['not_int'],   C['ni_fg'])
    sub_row('Follow Up',     m['fu_total'],  C['fu_fg'])

    # NOT CONNECTED band
    ws.row_dimensions[r].height = 24
    _merge_style(ws, r, 2, r, 2, 'NOT CONNECTED',
                 bg=C['dark_red'], fc=C['white'], bold=True, size=12, ah='left')
    _style(ws.cell(row=r, column=3, value=m['not_conn']),
           bg=C['dark_red'], fc=C['white'], bold=True, size=12, ah='center')
    _style(ws.cell(row=r, column=4, value=f"{m['not_conn_pct']}%"),
           bg=C['dark_red'], fc=C['white'], bold=True, size=12, ah='center')
    r += 1

    # TOTAL OUTREACH band
    ws.row_dimensions[r].height = 24
    _merge_style(ws, r, 2, r, 2, 'TOTAL OUTREACH',
                 bg=C['navy'], fc=C['white'], bold=True, size=12, ah='left')
    _style(ws.cell(row=r, column=3, value=m['outreach']),
           bg=C['navy'], fc=C['white'], bold=True, size=12, ah='center')
    _style(ws.cell(row=r, column=4, value='100%'),
           bg=C['navy'], fc=C['white'], bold=True, size=12, ah='center')

    # ── RIGHT TABLE — Follow-Up breakdown ─────────────────────────────────────
    rr = 7  # start same row as left table header

    ws.row_dimensions[rr].height = 26
    _merge_style(ws, rr, 6, rr, 6, 'Follow-Up Reason (DB Status)',
                 bg=C['orange'], fc=C['white'], bold=True, size=11, ah='center')
    _style(ws.cell(row=rr, column=7, value='Count'),
           bg=C['orange'], fc=C['white'], bold=True, size=11, ah='center')
    _style(ws.cell(row=rr, column=8, value='% of F/U'),
           bg=C['orange'], fc=C['white'], bold=True, size=10, ah='center')
    rr += 1

    fu_sorted  = sorted(m['fu_breakdown'].items(), key=lambda x: x[1], reverse=True)
    fu_denom   = m['fu_total'] if m['fu_total'] else 1
    row_colors = ['F5F5F5', 'FFFFFF']

    for idx, (label, val) in enumerate(fu_sorted):
        bg = row_colors[idx % 2]
        ws.row_dimensions[rr].height = 22
        _merge_style(ws, rr, 6, rr, 6, label,
                     bg=bg, fc='333333', bold=False, size=11, ah='left')
        _style(ws.cell(row=rr, column=7, value=val),
               bg=bg, fc=C['orange'], bold=True, size=11, ah='center')
        _style(ws.cell(row=rr, column=8, value=f"{_pct(val, fu_denom)}%"),
               bg=bg, fc='555555', size=11, ah='center')
        rr += 1

    # TOTAL row (orange)
    ws.row_dimensions[rr].height = 24
    _merge_style(ws, rr, 6, rr, 6, 'TOTAL',
                 bg=C['orange'], fc=C['white'], bold=True, size=12, ah='center')
    _style(ws.cell(row=rr, column=7, value=m['fu_total']),
           bg=C['orange'], fc=C['white'], bold=True, size=12, ah='center')
    _style(ws.cell(row=rr, column=8, value='100%'),
           bg=C['orange'], fc=C['white'], bold=True, size=12, ah='center')

    ws.sheet_view.showGridLines = False
    print(f"  Sheet '{name}': outreach={m['outreach']}, connected={m['connected']}, "
          f"visited={m['visited']}, bookings={m['bookings']}, "
          f"fu={m['fu_total']}, not_int={m['not_int']}")


def main():
    print("Connecting to continental-pilot DB...")
    conn = get_db_connection()
    print("Connected.\n")

    wb = Workbook()
    wb.remove(wb.active)

    for email, name in COUNSELLORS:
        print(f"Fetching metrics for {name}...")
        m = fetch_metrics(conn, email)
        create_counsellor_sheet(wb, name, m)

    conn.close()

    filename = "Continental_Counsellor_Summary_Report_27Jun2026.xlsx"
    wb.save(filename)
    print(f"\nSaved: {filename}")


if __name__ == '__main__':
    main()
