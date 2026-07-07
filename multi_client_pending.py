r"""
Multi-Client Pending Opportunity Report
========================================
Generates a single Excel file with one sheet per client, showing
counsellor-wise pending opportunities for:
  - IPD workflow  (separate block)
  - OPD workflow  (separate block)

Clients: parmanand, batra-pilot, ramaiah-pilot, noora-pilot, kalinga-pilot

IPD "New/New" threshold: > 4 days old (created_at < today - 4 days)
All other pending buckets: follow_up_date < today (strictly before today)

Pending definitions
-------------------
IPD:
  Bucket 1 — New/New stale      : workflow_status='new'
                                   AND workflow_secondary_status='new'
                                   AND created_at < (today - 4 days)   ← 4-day rule
                                   (excluding invalid sub-statuses)
  Bucket 2 — Active follow-up   : workflow_status NOT IN ('new','not_interested','visited','not_advised')
                                   AND follow_up_date < today
                                   (excluding invalid sub-statuses)
  Bucket 3 — Couldn't reach     : workflow_status='new'
                                   AND workflow_secondary_status='couldnt_reach'
                                   AND follow_up_date < today
                                   (excluding invalid sub-statuses)

OPD:
  Same three buckets but for workflow_code = 'opd' (or equivalent).
  New/New stale threshold is also > 4 days.
"""

import os
import socket
import psycopg2
import psycopg2.extras
import pandas as pd
from collections import defaultdict
from datetime import datetime, date, timedelta
from dotenv import dotenv_values
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Client configurations — add DB credentials per client.
# Each entry maps to a separate .env file OR inline credential dict.
# Pattern: scripts in this repo load a single .env — here we override per
# client by pointing to different env files stored alongside this script.
# Name your files: .env.parmanand, .env.batra, .env.ramaiah, .env.noora, .env.kalinga
# ---------------------------------------------------------------------------
CLIENTS = [
    {'name': 'Parmanand',    'env_file': '.env.parmanand'},
    {'name': 'Batra Pilot',  'env_file': '.env.batra'},
    {'name': 'Ramaiah Pilot','env_file': '.env.ramaiah'},
    {'name': 'Noora Pilot',  'env_file': '.env.noora'},
    {'name': 'Kalinga Pilot','env_file': '.env.kalinga'},
]

INVALID_SUB_STATUSES = ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry', 'closed_enquiry')

COLORS = {
    'dark_blue':   '1F4E78',
    'light_blue':  'D6E4F5',
    'light_blue_2':'B4C7E7',
    'light_green': 'C6E0B4',
    'green':       '70AD47',
    'dark_green':  '548235',
    'red':         'C00000',
    'orange':      'FFC000',
    'white':       'FFFFFF',
    'black':       '000000',
    'gray':        'D9D9D9',
    'peach':       'FCE4D6',
    'yellow':      'FFF2CC',
    'header_blue': '4472C4',
    'title_navy':  '1F3864',
    'total_blue':  'D6E4F0',
}


# ---------------------------------------------------------------------------
# DB helpers
# ---------------------------------------------------------------------------

def get_connection(env: dict):
    host    = env.get('DB_HOST', 'localhost')
    port    = env.get('DB_PORT', '5432')
    timeout = int(env.get('DB_CONNECT_TIMEOUT', '10'))
    sslmode = env.get('DB_SSLMODE')

    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"DB not reachable: host={host}, port={port}: {e}") from e

    kwargs = {
        'host':            host,
        'database':        env.get('DB_NAME'),
        'user':            env.get('DB_USER'),
        'password':        env.get('DB_PASSWORD'),
        'port':            port,
        'connect_timeout': timeout,
    }
    if sslmode:
        kwargs['sslmode'] = sslmode
    return psycopg2.connect(**kwargs)


def load_env(env_file: str) -> dict:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    path = os.path.join(base_dir, env_file)
    if not os.path.exists(path):
        raise FileNotFoundError(
            f"Env file not found: {path}\n"
            f"Create it with DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD."
        )
    return dict(dotenv_values(path))


# ---------------------------------------------------------------------------
# Core SQL fetcher — returns raw rows per counsellor per workflow
# ---------------------------------------------------------------------------

def fetch_pending(conn, workflow_code: str, today: date) -> pd.DataFrame:
    """
    Returns a DataFrame with columns:
      counsellor_name, email, workflow_status, workflow_secondary_status,
      workflow_secondary_sub_status, follow_up_date, created_at, patient_id

    Covers all active, assigned patients for the given workflow_code.
    Filtering into buckets is done in Python so the caller can apply
    different thresholds without extra round-trips.
    """
    sql = """
        SELECT
            TRIM(CONCAT(COALESCE(u.first_name,''), ' ', COALESCE(u.last_name,''))) AS counsellor_name,
            LOWER(COALESCE(u.email, ''))                                            AS email,
            p.workflow_status,
            COALESCE(p.workflow_secondary_status, '')                               AS workflow_secondary_status,
            COALESCE(p.workflow_secondary_sub_status, '')                           AS workflow_secondary_sub_status,
            p.follow_up_date,
            p.created_at,
            p.id AS patient_id
        FROM public.patients p
        JOIN public.workflows w ON w.id = p.workflow_id
        JOIN public.users u     ON u.id = p.agent_id
        WHERE w.workflow_code = %(wf)s
          AND p.agent_id IS NOT NULL
          AND p.is_active = TRUE
          AND p.workflow_status NOT IN ('visited', 'not_interested', 'not_advised')
        ORDER BY u.email, p.id;
    """
    return pd.read_sql(sql, conn, params={'wf': workflow_code})


# ---------------------------------------------------------------------------
# Bucket logic
# ---------------------------------------------------------------------------

INVALID_SET = set(INVALID_SUB_STATUSES)


def classify_pending(df: pd.DataFrame, today: date) -> pd.DataFrame:
    """
    Adds a boolean column `is_pending` per row according to:

      Bucket 1 — New/New stale (> 4 days):
        workflow_status = 'new'
        AND workflow_secondary_status = 'new'
        AND created_at < (today - 4 days)
        AND sub_status NOT IN invalid set

      Bucket 2 — Active follow-up overdue:
        workflow_status NOT IN ('new', 'not_interested', 'visited', 'not_advised')
        AND follow_up_date < today
        AND sub_status NOT IN invalid set

      Bucket 3 — Couldn't reach overdue:
        workflow_status = 'new'
        AND workflow_secondary_status = 'couldnt_reach'   (or 'couldnt_reach_patient')
        AND follow_up_date < today
        AND sub_status NOT IN invalid set
    """
    if df.empty:
        df = df.copy()
        df['is_pending'] = pd.Series(dtype=bool)
        df['bucket'] = pd.Series(dtype=str)
        return df

    df = df.copy()
    df['created_at']     = pd.to_datetime(df['created_at'],     utc=True,  errors='coerce')
    df['follow_up_date'] = pd.to_datetime(df['follow_up_date'],             errors='coerce').dt.date

    stale_cutoff = today - timedelta(days=4)   # strictly older than 4 days

    invalid_mask = df['workflow_secondary_sub_status'].isin(INVALID_SET)

    # Bucket 1
    b1 = (
        (df['workflow_status'] == 'new') &
        (df['workflow_secondary_status'] == 'new') &
        (df['created_at'].notna()) &
        (df['created_at'].dt.tz_convert('Asia/Kolkata').dt.date < stale_cutoff) &
        ~invalid_mask
    )

    # Bucket 2
    b2 = (
        (~df['workflow_status'].isin(['new', 'not_interested', 'visited', 'not_advised'])) &
        (df['follow_up_date'].notna()) &
        (df['follow_up_date'] < today) &
        ~invalid_mask
    )

    # Bucket 3
    b3 = (
        (df['workflow_status'] == 'new') &
        (df['workflow_secondary_status'].isin(['couldnt_reach', 'couldnt_reach_patient'])) &
        (df['follow_up_date'].notna()) &
        (df['follow_up_date'] < today) &
        ~invalid_mask
    )

    df['is_pending'] = b1 | b2 | b3
    df['bucket'] = 'none'
    df.loc[b1, 'bucket'] = 'new_stale'
    df.loc[b2, 'bucket'] = 'follow_up'
    df.loc[b3, 'bucket'] = 'couldnt_reach'

    return df


def summarise(df: pd.DataFrame) -> list[dict]:
    """
    From a classified DataFrame, return per-counsellor summary:
      [ {counsellor, email, new_stale, follow_up, couldnt_reach, total}, ... ]
    sorted by total DESC.
    """
    pending = df[df['is_pending']].copy()
    if pending.empty:
        return []

    # Deduplicate patient_id per counsellor (a patient may have >1 row in edge cases)
    pending = pending.drop_duplicates(subset=['counsellor_name', 'email', 'patient_id'])

    rows = []
    for (name, email), grp in pending.groupby(['counsellor_name', 'email'], sort=False):
        b = grp['bucket'].value_counts()
        new_s = int(b.get('new_stale',    0))
        fu    = int(b.get('follow_up',    0))
        cr    = int(b.get('couldnt_reach',0))
        rows.append({
            'counsellor':    name,
            'email':         email,
            'new_stale':     new_s,
            'follow_up':     fu,
            'couldnt_reach': cr,
            'total':         new_s + fu + cr,
        })
    rows.sort(key=lambda x: x['total'], reverse=True)
    return rows


# ---------------------------------------------------------------------------
# Excel styling helpers
# ---------------------------------------------------------------------------

def _thin_border():
    t = Side(style='thin')
    return Border(left=t, right=t, top=t, bottom=t)


def _cell(ws, row, col, value='', bg=None, fc='000000', bold=False,
          size=11, ah='center', av='center', wrap=True, border=True):
    cell = ws.cell(row=row, column=col, value=value)
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical=av, wrap_text=wrap)
    if border:
        cell.border = _thin_border()
    return cell


# ---------------------------------------------------------------------------
# Sheet builder for one client
# ---------------------------------------------------------------------------

WORKFLOW_PAIRS = [
    # (label shown in sheet,  workflow_code in DB)
    ('IPD',  'ipd'),
    ('OPD',  'opd'),
]

BUCKET_HEADERS = [
    'New/New\n(> 4 days stale)',
    'Follow-up\nOverdue',
    "Couldn't Reach\nOverdue",
    'Total\nPending',
]


def build_client_sheet(wb: Workbook, client_name: str, env: dict, today: date):
    ws = wb.create_sheet(client_name[:31])   # sheet name max 31 chars

    COL_COUNSELLOR = 1
    COL_EMAIL      = 2
    COL_NEW_STALE  = 3
    COL_FU         = 4
    COL_CR         = 5
    COL_TOTAL      = 6
    N_COLS = 6

    # Column widths
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 16
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 14

    # Master title
    ws.merge_cells(f'A1:{get_column_letter(N_COLS)}1')
    _cell(ws, 1, 1,
          value=f"{client_name} — Counsellor-wise Pending Opportunities  ({today.strftime('%d %b %Y')})",
          bg=COLORS['title_navy'], fc=COLORS['white'], bold=True, size=13)
    ws.row_dimensions[1].height = 30

    current_row = 2

    try:
        conn = get_connection(env)
    except ConnectionError as e:
        ws.merge_cells(f'A{current_row}:{get_column_letter(N_COLS)}{current_row}')
        _cell(ws, current_row, 1, value=f"Connection failed: {e}",
              bg=COLORS['peach'], bold=True, fc=COLORS['red'])
        return

    with conn:
        for wf_label, wf_code in WORKFLOW_PAIRS:
            # --- Workflow section header ---
            ws.merge_cells(f'A{current_row}:{get_column_letter(N_COLS)}{current_row}')
            _cell(ws, current_row, 1,
                  value=f"{wf_label} Workflow",
                  bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, size=12)
            ws.row_dimensions[current_row].height = 22
            current_row += 1

            # --- Column headers ---
            for ci, h in enumerate(['Counsellor Name', 'Email'], 1):
                _cell(ws, current_row, ci, value=h,
                      bg=COLORS['header_blue'], fc=COLORS['white'], bold=True)
            for ci, h in enumerate(BUCKET_HEADERS, COL_NEW_STALE):
                _cell(ws, current_row, ci, value=h,
                      bg=COLORS['header_blue'], fc=COLORS['white'], bold=True)
            ws.row_dimensions[current_row].height = 36
            current_row += 1

            # --- Fetch & classify ---
            try:
                raw = fetch_pending(conn, wf_code, today)
            except Exception as e:
                ws.merge_cells(f'A{current_row}:{get_column_letter(N_COLS)}{current_row}')
                _cell(ws, current_row, 1,
                      value=f"Query failed for {wf_label}: {e}",
                      bg=COLORS['peach'], fc=COLORS['red'], bold=True)
                current_row += 1
                continue

            classified = classify_pending(raw, today)
            summary    = summarise(classified)

            if not summary:
                ws.merge_cells(f'A{current_row}:{get_column_letter(N_COLS)}{current_row}')
                _cell(ws, current_row, 1,
                      value=f"No pending {wf_label} cases found.",
                      bg=COLORS['light_blue'])
                current_row += 1
                continue

            # --- Data rows ---
            row_toggle = False
            t_new = t_fu = t_cr = t_total = 0
            for r in summary:
                bg = COLORS['light_blue'] if row_toggle else COLORS['white']
                row_toggle = not row_toggle

                _cell(ws, current_row, COL_COUNSELLOR, value=r['counsellor'], bg=bg, ah='left', bold=True)
                _cell(ws, current_row, COL_EMAIL,      value=r['email'],      bg=bg, ah='left')
                _cell(ws, current_row, COL_NEW_STALE,  value=r['new_stale'],
                      bg=COLORS['peach'] if r['new_stale'] > 0 else bg, bold=r['new_stale'] > 0)
                _cell(ws, current_row, COL_FU,         value=r['follow_up'],
                      bg=COLORS['yellow'] if r['follow_up'] > 0 else bg, bold=r['follow_up'] > 0)
                _cell(ws, current_row, COL_CR,         value=r['couldnt_reach'],
                      bg=COLORS['light_blue_2'] if r['couldnt_reach'] > 0 else bg, bold=r['couldnt_reach'] > 0)
                _cell(ws, current_row, COL_TOTAL,      value=r['total'],
                      bg=COLORS['orange'], bold=True,
                      fc=COLORS['black'])

                t_new   += r['new_stale']
                t_fu    += r['follow_up']
                t_cr    += r['couldnt_reach']
                t_total += r['total']
                current_row += 1

            # --- Total row ---
            ws.merge_cells(
                start_row=current_row, start_column=COL_COUNSELLOR,
                end_row=current_row,   end_column=COL_EMAIL
            )
            _cell(ws, current_row, COL_COUNSELLOR, value=f"TOTAL ({wf_label})",
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, size=11)
            _cell(ws, current_row, COL_NEW_STALE,  value=t_new,
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
            _cell(ws, current_row, COL_FU,         value=t_fu,
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
            _cell(ws, current_row, COL_CR,         value=t_cr,
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
            _cell(ws, current_row, COL_TOTAL,      value=t_total,
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
            ws.row_dimensions[current_row].height = 22
            current_row += 2   # blank gap between workflow blocks

    ws.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# Summary sheet — one row per client × workflow with grand totals
# ---------------------------------------------------------------------------

def build_summary_sheet(wb: Workbook, summary_data: list[dict], today: date):
    """
    summary_data: list of {client, workflow, counsellors, new_stale, follow_up, couldnt_reach, total}
    """
    ws = wb.create_sheet("Summary", 0)   # insert at front

    N_COLS = 7
    headers = ['Client', 'Workflow', 'Counsellors\nwith Pending',
               'New/New\n(> 4d)', 'Follow-up\nOverdue',
               "Couldn't Reach\nOverdue", 'Total\nPending']

    ws.merge_cells(f'A1:{get_column_letter(N_COLS)}1')
    _cell(ws, 1, 1,
          value=f"Multi-Client Pending Opportunities Summary  ({today.strftime('%d %b %Y')})",
          bg=COLORS['title_navy'], fc=COLORS['white'], bold=True, size=13)
    ws.row_dimensions[1].height = 30

    for ci, h in enumerate(headers, 1):
        _cell(ws, 2, ci, value=h,
              bg=COLORS['header_blue'], fc=COLORS['white'], bold=True)
    ws.row_dimensions[2].height = 36

    widths = [22, 12, 18, 14, 14, 16, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 3
    prev_client = None
    g_new = g_fu = g_cr = g_total = 0

    for d in summary_data:
        bg = COLORS['light_blue'] if d['client'] != prev_client else COLORS['white']
        prev_client = d['client']

        _cell(ws, row, 1, value=d['client'],            bg=bg, bold=True, ah='left')
        _cell(ws, row, 2, value=d['workflow'],           bg=bg, bold=True)
        _cell(ws, row, 3, value=d['counsellors'],        bg=bg)
        _cell(ws, row, 4, value=d['new_stale'],
              bg=COLORS['peach'] if d['new_stale'] > 0 else bg, bold=d['new_stale'] > 0)
        _cell(ws, row, 5, value=d['follow_up'],
              bg=COLORS['yellow'] if d['follow_up'] > 0 else bg, bold=d['follow_up'] > 0)
        _cell(ws, row, 6, value=d['couldnt_reach'],
              bg=COLORS['light_blue_2'] if d['couldnt_reach'] > 0 else bg)
        _cell(ws, row, 7, value=d['total'],
              bg=COLORS['orange'], bold=True, fc=COLORS['black'])

        g_new   += d['new_stale']
        g_fu    += d['follow_up']
        g_cr    += d['couldnt_reach']
        g_total += d['total']
        row += 1

    # Grand total
    ws.merge_cells(f'A{row}:C{row}')
    _cell(ws, row, 1, value='GRAND TOTAL',
          bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, size=12)
    _cell(ws, row, 4, value=g_new,   bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
    _cell(ws, row, 5, value=g_fu,    bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
    _cell(ws, row, 6, value=g_cr,    bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
    _cell(ws, row, 7, value=g_total, bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, size=12)
    ws.row_dimensions[row].height = 24

    ws.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    today = date.today()
    print(f"\nMulti-Client Pending Opportunities  —  {today.strftime('%d %b %Y')}\n")

    wb = Workbook()
    wb.remove(wb.active)   # remove default blank sheet

    summary_data = []

    for client in CLIENTS:
        name     = client['name']
        env_file = client['env_file']

        print(f"  Processing: {name} ...")
        try:
            env = load_env(env_file)
        except FileNotFoundError as e:
            print(f"    [SKIP] {e}")
            # Still add a sheet so the file isn't silently incomplete
            ws = wb.create_sheet(name[:31])
            ws.merge_cells('A1:F1')
            _cell(ws, 1, 1,
                  value=f"Skipped — env file not found: {env_file}",
                  bg=COLORS['peach'], fc=COLORS['red'], bold=True)
            continue

        # Build the per-client detail sheet
        build_client_sheet(wb, name, env, today)

        # Collect summary numbers by re-querying (we already have the sheet built,
        # but we need the numbers separately for the summary sheet).
        try:
            conn = get_connection(env)
            with conn:
                for wf_label, wf_code in WORKFLOW_PAIRS:
                    try:
                        raw        = fetch_pending(conn, wf_code, today)
                        classified = classify_pending(raw, today)
                        s          = summarise(classified)
                        summary_data.append({
                            'client':       name,
                            'workflow':     wf_label,
                            'counsellors':  len(s),
                            'new_stale':    sum(r['new_stale']     for r in s),
                            'follow_up':    sum(r['follow_up']     for r in s),
                            'couldnt_reach':sum(r['couldnt_reach'] for r in s),
                            'total':        sum(r['total']         for r in s),
                        })
                        print(f"    {wf_label}: {sum(r['total'] for r in s)} pending across {len(s)} counsellors")
                    except Exception as e:
                        print(f"    [{wf_label} WARN] {e}")
                        summary_data.append({
                            'client': name, 'workflow': wf_label,
                            'counsellors': 0, 'new_stale': 0,
                            'follow_up': 0, 'couldnt_reach': 0, 'total': 0,
                        })
        except ConnectionError as e:
            print(f"    [ERROR] {e}")

    build_summary_sheet(wb, summary_data, today)

    out_dir  = os.path.dirname(os.path.abspath(__file__))
    filename = f"Multi_Client_Pending_{today.strftime('%d-%m-%Y')}.xlsx"
    out_path = os.path.join(out_dir, filename)
    wb.save(out_path)
    print(f"\nSaved: {out_path}\n")


if __name__ == '__main__':
    main()
