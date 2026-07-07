r"""
Continental Pilot — Day-wise Patient Engagement Performance
for Sri Hari (sri.hari@kalaam.com) and Shiva N (shiva.n@kalaam.com).

Asks user for start date and end date at runtime.
Exports one Excel with:
  Sheet 1 — Combined (both counsellors side-by-side, day rows)
  Sheet 2 — Sri Hari (individual day-wise)
  Sheet 3 — Shiva N  (individual day-wise)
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

# Hardcoded counsellor emails — display names derived from email prefix
COUNSELLOR_EMAILS = [
    'sri.hari@kalaam.com',
    'shiva.n@kalaam.com',
]

# Name mapping: derived from email but kept explicit for clean display
NAME_MAP = {
    'sri.hari@kalaam.com': 'Sri Hari',
    'shiva.n@kalaam.com':  'Shiva N',
}

COUNSELLORS = [(e, NAME_MAP.get(e, e.split('@')[0].replace('.', ' ').title()))
               for e in COUNSELLOR_EMAILS]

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
}

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',
]


DB_NAME_OVERRIDE = 'continental-pilot'  # always hit the continental-pilot DB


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
    kw = dict(host=host, database=DB_NAME_OVERRIDE, user=os.getenv('DB_USER'),
              password=os.getenv('DB_PASSWORD'), port=port, connect_timeout=connect_timeout)
    if sslmode:
        kw['sslmode'] = sslmode
    return psycopg2.connect(**kw)


def style(cell, bg=None, fc='000000', bold=False, ah='center', border=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=True)
    if border:
        t = Side(style='thin')
        cell.border = Border(left=t, right=t, top=t, bottom=t)


def _pct(num, denom):
    if not denom:
        return 0
    return int(num / denom * 100 + 0.5)


def fetch_engagement(conn, email: str, start_date: date, end_date: date) -> pd.DataFrame:
    """
    Fetch all call_history rows for this counsellor up to END_DATE.
    Returns one row per (call, selected_action) with the priority-status
    columns needed to compute the NI_continental.py metrics.

    Priority for status bucket:
      P1 — selected ip_admission task (ipd workflow_type) → workflow_status
      P2 — selected procedure    task (ipd workflow_type) → workflow_status
      P3 — patients.workflow_status (fallback)
    """
    sql = """
    WITH calls AS (
        SELECT
            ch.id                                                               AS call_id,
            ch.patient_id,
            ch.created_by_id                                                    AS agent_id,
            ch.call_status,
            ch.call_reason,
            ch.meta_data,
            (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date                   AS call_date
        FROM public.call_history ch
        JOIN public.users u ON u.id = ch.created_by_id
        WHERE LOWER(TRIM(u.email)) = %s
          AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date >= %s
          AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date <= %s
          AND ch.created_by_id != ALL(%s)
    ),
    scope_patients AS (
        SELECT DISTINCT patient_id FROM calls
    ),
    priority_candidates AS (
        -- P1: ip_admission ipd task
        SELECT
            c.patient_id,
            1                   AS pri,
            va.workflow_status  AS status_val,
            CASE WHEN va.transferred_at IS NOT NULL THEN 1 ELSE 0 END AS is_transferred,
            va.created_at       AS ts
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS action_id
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE va.action_type   = 'ip_admission'
          AND va.workflow_type = 'ipd'

        UNION ALL

        -- P2: procedure ipd task
        SELECT
            c.patient_id,
            2,
            va.workflow_status,
            CASE WHEN va.transferred_at IS NOT NULL THEN 1 ELSE 0 END,
            va.created_at
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS action_id
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE va.action_type   = 'procedure'
          AND va.workflow_type = 'ipd'

        UNION ALL

        -- P3: patients fallback
        SELECT
            p.id,
            3,
            p.workflow_status,
            0,
            NULL::timestamptz
        FROM public.patients p
        WHERE p.id IN (SELECT patient_id FROM scope_patients)
    ),
    priority_status AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            status_val      AS priority_status,
            is_transferred
        FROM priority_candidates
        WHERE status_val IS NOT NULL AND TRIM(status_val) <> ''
        ORDER BY patient_id, pri, ts DESC NULLS LAST
    )
    SELECT
        c.call_date,
        c.patient_id,
        c.call_status,
        c.call_reason,
        COALESCE(ps.priority_status, '') AS priority_status,
        COALESCE(ps.is_transferred, 0)   AS is_transferred
    FROM calls c
    LEFT JOIN priority_status ps ON ps.patient_id = c.patient_id
    ORDER BY c.call_date, c.patient_id;
    """
    df = pd.read_sql(sql, conn, params=(email.strip().lower(), start_date, end_date, EXCLUDED_IDS))
    df['call_date'] = pd.to_datetime(df['call_date']).dt.date
    return df


def compute_metrics(sub: pd.DataFrame) -> dict:
    """Compute NI_continental.py _compute_metrics logic on a DataFrame slice."""
    if sub.empty:
        return dict(outreach=0, connected=0, connected_pct=0,
                    not_connected=0, not_connected_pct=0,
                    visited=0, booking=0, transfers=0,
                    follow_up=0, not_interested=0, care_impact_rate=0)

    outreach  = int(sub['patient_id'].nunique())
    conn_mask = sub['call_status'].str.lower().str.strip() == 'connected'
    connected = int(sub[conn_mask]['patient_id'].nunique())
    not_conn  = max(0, outreach - connected)

    # One row per connected patient (highest is_transferred wins for transfer flag)
    conn_pts = (
        sub[conn_mask][['patient_id', 'priority_status', 'is_transferred', 'call_reason']]
        .sort_values('is_transferred', ascending=False)
        .drop_duplicates(subset=['patient_id'])
    )

    ni_call_pids = set(
        sub[sub['call_reason'].str.lower().str.strip().isin(['not_interested', 'notinterested'])]['patient_id']
        .astype(str).unique()
    )

    visited = booking = not_int = transfers = 0
    for _, row in conn_pts.iterrows():
        pid_str = str(row['patient_id'])
        ps = str(row['priority_status'] or '').strip().lower()
        if ps == 'visited':
            visited += 1
        elif ps == 'booking':
            booking += 1
        elif ps == 'not_interested' or pid_str in ni_call_pids:
            not_int += 1
        transfers += int(row['is_transferred'] or 0)

    follow_up = max(0, connected - visited - booking - not_int)

    return dict(
        outreach=outreach,
        connected=connected,
        connected_pct=_pct(connected, outreach),
        not_connected=not_conn,
        not_connected_pct=_pct(not_conn, outreach),
        visited=visited,
        booking=booking,
        transfers=transfers,
        follow_up=follow_up,
        not_interested=not_int,
        care_impact_rate=_pct(visited + booking, connected),
    )


# ─── column definitions (label, value-getter, bg, fc, bold) ──────────────────
METRIC_COLS = [
    ('Unique Patient\nOutreach',
     lambda m: m['outreach'],
     None, COLORS['black'], True),
    ('Total Patient\nEducated\n(Connected)',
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
]
N_METRIC = len(METRIC_COLS)


def write_header_row(ws, row_num, extra_prefix_headers: list):
    """Write the blue header row. extra_prefix_headers before the metric cols."""
    all_headers = extra_prefix_headers + [h for h, *_ in METRIC_COLS]
    for ci, h in enumerate(all_headers, 1):
        style(ws.cell(row=row_num, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[row_num].height = 46


def write_metric_row(ws, row_num, prefix_vals: list, metrics: dict,
                     total_row=False):
    """Write one data row — prefix cells then metric cells."""
    n_prefix = len(prefix_vals)
    bg_row = COLORS['dark_green'] if total_row else None
    fc_row = COLORS['white']     if total_row else COLORS['black']

    for ci, val in enumerate(prefix_vals, 1):
        cell = ws.cell(row=row_num, column=ci, value=val)
        style(cell, bg=bg_row or COLORS['light_blue_2'],
              fc=fc_row, bold=True, ah='center')

    for mi, (_h, resolver, bg, fc, bold) in enumerate(METRIC_COLS):
        col = n_prefix + 1 + mi
        val = resolver(metrics)
        if total_row:
            style(ws.cell(row=row_num, column=col, value=val),
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center')
        else:
            style(ws.cell(row=row_num, column=col, value=val),
                  bg=bg, fc=fc, bold=bold, ah='center')


def create_individual_sheet(wb, email: str, name: str, df: pd.DataFrame,
                            start_date: date, end_date: date):
    """One sheet per counsellor — rows = days, cols = metric columns."""
    ws = wb.create_sheet(name)
    n_cols = 1 + N_METRIC  # Date + metrics
    last_col = get_column_letter(n_cols)

    date_label = f"{start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')}"
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = f"{name} — Day-wise Patient Engagement Performance ({date_label})"
    ws['A1'].font = Font(name='Calibri', size=13, bold=True, color='000000')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 8

    write_header_row(ws, 3, ['Date'])

    ws.column_dimensions['A'].width = 16
    for i in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(i)].width = 18

    if df.empty:
        ws['A4'] = 'No data found.'
        style(ws['A4'], ah='left')
        return

    all_dates = sorted(df['call_date'].unique())
    row = 4
    for d in all_dates:
        day_df = df[df['call_date'] == d]
        m = compute_metrics(day_df)
        write_metric_row(ws, row, [d.strftime('%d-%b-%Y')], m)
        row += 1

    # Total row
    m_total = compute_metrics(df)
    write_metric_row(ws, row, ['TOTAL'], m_total, total_row=True)
    ws.row_dimensions[row].height = 22
    ws.freeze_panes = 'A4'

    print(f"  Sheet '{name}' done — {len(all_dates)} days")


def create_combined_sheet(wb, data: dict, start_date: date, end_date: date):
    """
    Sheet 1 — both counsellors side by side.
    Columns: Date | [Sri Hari metrics x9] | [Shiva N metrics x9]
    """
    ws = wb.create_sheet("Combined", 0)
    names  = [n for _, n in COUNSELLORS]

    n_cols = 1 + N_METRIC * len(COUNSELLORS)
    last_col = get_column_letter(n_cols)

    date_label = f"{start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')}"
    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = f"Day-wise Patient Engagement Performance — Sri Hari & Shiva N ({date_label})"
    ws['A1'].font = Font(name='Calibri', size=13, bold=True, color='000000')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 8

    # Row 3 — counsellor name band
    col = 2
    for name in names:
        end_col = col + N_METRIC - 1
        ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=end_col)
        style(ws.cell(row=3, column=col, value=name),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=12)
        col = end_col + 1
    # date header cell
    style(ws.cell(row=3, column=1, value='Date'),
          bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=12)
    ws.row_dimensions[3].height = 26

    # Row 4 — metric headers repeated for each counsellor
    for ci, (h, *_) in enumerate(METRIC_COLS):
        for idx in range(len(COUNSELLORS)):
            col_num = 2 + idx * N_METRIC + ci
            style(ws.cell(row=4, column=col_num, value=h),
                  bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[4].height = 46

    # Column widths
    ws.column_dimensions['A'].width = 16
    for i in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16

    # Gather all dates across both counsellors
    all_dates = set()
    for email, _ in COUNSELLORS:
        if email in data and not data[email].empty:
            all_dates.update(data[email]['call_date'].unique())
    all_dates = sorted(all_dates)

    if not all_dates:
        ws['A5'] = 'No data found.'
        style(ws['A5'], ah='left')
        return

    row = 5
    for d in all_dates:
        ws.cell(row=row, column=1, value=d.strftime('%d-%b-%Y'))
        style(ws.cell(row=row, column=1), bg=COLORS['light_blue_2'], bold=True, ah='center')

        for idx, (email, _) in enumerate(COUNSELLORS):
            df = data.get(email, pd.DataFrame())
            if not df.empty:
                day_df = df[df['call_date'] == d]
                m = compute_metrics(day_df)
            else:
                m = compute_metrics(pd.DataFrame())

            for mi, (_h, resolver, bg, fc, bold) in enumerate(METRIC_COLS):
                col_num = 2 + idx * N_METRIC + mi
                style(ws.cell(row=row, column=col_num, value=resolver(m)),
                      bg=bg, fc=fc, bold=bold, ah='center')
        row += 1

    # Total row
    ws.cell(row=row, column=1, value='TOTAL')
    style(ws.cell(row=row, column=1), bg=COLORS['dark_green'],
          fc=COLORS['white'], bold=True, ah='center')
    for idx, (email, _) in enumerate(COUNSELLORS):
        df = data.get(email, pd.DataFrame())
        m = compute_metrics(df)
        for mi, (_h, resolver, *_rest) in enumerate(METRIC_COLS):
            col_num = 2 + idx * N_METRIC + mi
            style(ws.cell(row=row, column=col_num, value=resolver(m)),
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[row].height = 22
    ws.freeze_panes = 'A5'

    print(f"  Sheet 'Combined' done — {len(all_dates)} days")


def prompt_date(prompt_text: str) -> date:
    while True:
        raw = input(prompt_text).strip()
        for fmt in ('%d-%m-%Y', '%Y-%m-%d', '%d/%m/%Y'):
            try:
                return date.fromisoformat(raw) if fmt == '%Y-%m-%d' else \
                       date(*[int(x) for x in raw.replace('/', '-').split('-')][::-1 if fmt.startswith('%d') else 1])
            except Exception:
                pass
        # Simple fallback parser
        try:
            parts = raw.replace('/', '-').split('-')
            if len(parts) == 3:
                # Try DD-MM-YYYY first
                d, m, y = int(parts[0]), int(parts[1]), int(parts[2])
                if y < 100:
                    y += 2000
                return date(y, m, d)
        except Exception:
            pass
        print(f"  Invalid date '{raw}'. Please enter in DD-MM-YYYY format (e.g. 01-06-2026).")


def main():
    print("=" * 55)
    print("  Continental Pilot — Day-wise Engagement Report")
    print("=" * 55)
    print("Counsellors: Sri Hari, Shiva N\n")

    start_date = prompt_date("Enter start date (DD-MM-YYYY): ")
    end_date   = prompt_date("Enter end date   (DD-MM-YYYY): ")

    if end_date < start_date:
        print("End date cannot be before start date. Exiting.")
        return

    print(f"\nDate range: {start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')}")
    print("\nConnecting to continental-pilot DB...")
    conn = get_db_connection()
    print("Connected.\n")

    data = {}
    for email, name in COUNSELLORS:
        print(f"Fetching data for {name} ({email})...")
        df = fetch_engagement(conn, email, start_date, end_date)
        data[email] = df
        if df.empty:
            print(f"  [WARN] No data found for this date range.")
        else:
            print(f"  {df['call_date'].nunique()} days, {df['patient_id'].nunique()} unique patients")
    conn.close()

    wb = Workbook()
    wb.remove(wb.active)

    create_combined_sheet(wb, data, start_date, end_date)
    for email, name in COUNSELLORS:
        create_individual_sheet(wb, email, name, data[email], start_date, end_date)

    s = start_date.strftime('%d-%b-%Y').replace('-', '')
    e = end_date.strftime('%d-%b-%Y').replace('-', '')
    filename = f"Continental_DayWise_Performance_{s}_to_{e}.xlsx"
    wb.save(filename)
    print(f"\nSaved: {filename}")


if __name__ == '__main__':
    main()
