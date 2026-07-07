r"""
Parmanand — Pending Opportunities (IPD + OPD)
=============================================
Mirrors the Continental pending-opportunity logic but adapted for Parmanand's
visits_actions-based schema (no `workflows` table; workflow type is determined
by action_type on visits_actions).

IPD  = visits_actions WHERE action_type = 'ip_admission'
OPD  = visits_actions WHERE action_type NOT IN ('ip_admission', 'obstetrics',
                                                  'not_advised')
       (excludes obstetrics — handled separately — and not_advised tasks)

Pending buckets
---------------
IPD:
  1. New-new         : workflow_status = 'new'
                       AND workflow_secondary_status = 'new'
                       AND created_at < end_date - 4 days        ← IPD-specific
  2. Follow-up overdue: workflow_status IN (follow_up, booking,
                         insurance_loan_pending, waiting_for_doctor_reports,
                         second_opinion, cost_help)
                       AND follow_up_date <= end_date - 1 day
  3. Couldn't reach  : workflow_status = 'new'
                       AND workflow_secondary_status = 'couldnt_reach_patient'
                       AND follow_up_date <= end_date - 1 day

OPD: same 3 buckets but New-new uses created_at < end_date - 1 day
     (same as original continental logic).

Output: Excel with two sheets — "IPD Pending" and "OPD Pending".
Each sheet: PA Name | Email | Department | Doctor | New Cases | Follow-up Pending | Total
Grouped by department band, sorted by total DESC.
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, date, timedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict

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

# IPD pending — action_type = 'ip_admission'
# New-new cutoff: created_at < end_date - 4 days (IPD-specific)
IPD_PENDING_SQL = """
SELECT
    va.patient_id,
    va.agent_id,
    TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, '')))   AS agent_name,
    LOWER(COALESCE(u.email, ''))                                                AS agent_email,
    COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                       AS department,
    COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                       AS doctor_name,
    va.workflow_status,
    va.workflow_secondary_status,
    va.workflow_secondary_sub_status,
    va.follow_up_date,
    (va.created_at AT TIME ZONE 'Asia/Kolkata')::date                           AS created_date_ist
FROM public.visits_actions va
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
LEFT JOIN public.users u ON u.id = va.agent_id
WHERE va.action_type   = 'ip_admission'
  AND va.workflow_status != 'not_advised'
  AND va.agent_id IS NOT NULL
ORDER BY department, doctor_name, agent_name;
"""

# OPD pending — all action_types except ip_admission, obstetrics, not_advised
# New-new cutoff: created_at < end_date - 1 day (standard logic)
OPD_PENDING_SQL = """
SELECT
    va.patient_id,
    va.agent_id,
    TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, '')))   AS agent_name,
    LOWER(COALESCE(u.email, ''))                                                AS agent_email,
    COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                       AS department,
    COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                       AS doctor_name,
    va.action_type,
    va.workflow_status,
    va.workflow_secondary_status,
    va.workflow_secondary_sub_status,
    va.follow_up_date,
    (va.created_at AT TIME ZONE 'Asia/Kolkata')::date                           AS created_date_ist
FROM public.visits_actions va
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
LEFT JOIN public.users u ON u.id = va.agent_id
WHERE va.action_type NOT IN ('ip_admission', 'obstetrics')
  AND va.workflow_status != 'not_advised'
  AND va.agent_id IS NOT NULL
ORDER BY department, doctor_name, agent_name;
"""


# ── Pending filter logic ──────────────────────────────────────────────────────

def calculate_pending(df: pd.DataFrame, end_date: date, new_new_cutoff_days: int) -> pd.DataFrame:
    """
    Apply the 3-bucket pending filter and return matching rows.

    new_new_cutoff_days:
        IPD = 4  (created_at < end_date - 4 days)
        OPD = 1  (created_at < end_date - 1 day)
    """
    if df.empty:
        return df.iloc[0:0]

    ap = df.copy()
    ap['created_date_ist'] = pd.to_datetime(ap['created_date_ist'], errors='coerce').dt.date
    ap['follow_up_date']   = pd.to_datetime(ap['follow_up_date'],   errors='coerce').dt.date

    cutoff_new_new  = end_date - timedelta(days=new_new_cutoff_days)   # strictly before
    cutoff_followup = end_date - timedelta(days=1)                      # <= this date

    mask_new_new = (
        (ap['workflow_status'] == 'new') &
        (ap['workflow_secondary_status'] == 'new') &
        (ap['created_date_ist'].notna()) &
        (ap['created_date_ist'] < cutoff_new_new)
    )

    mask_followup = (
        (ap['workflow_status'].isin([
            'follow_up', 'booking', 'insurance_loan_pending',
            'waiting_for_doctor_reports', 'second_opinion', 'cost_help'
        ])) &
        (ap['follow_up_date'].notna()) &
        (ap['follow_up_date'] <= cutoff_followup)
    )

    mask_couldnt_reach = (
        (ap['workflow_status'] == 'new') &
        (ap['workflow_secondary_status'] == 'couldnt_reach_patient') &
        (ap['follow_up_date'].notna()) &
        (ap['follow_up_date'] <= cutoff_followup)
    )

    return ap[mask_new_new | mask_followup | mask_couldnt_reach].copy()


def split_new_vs_followup(pending_df: pd.DataFrame) -> tuple:
    """
    Split pending rows into:
      new_cases      — rows from the new-new bucket
      followup_cases — rows from the follow-up / couldn't-reach buckets
    Returns (new_df, followup_df).
    """
    if pending_df.empty:
        return pending_df.iloc[0:0], pending_df.iloc[0:0]

    new_mask = (
        (pending_df['workflow_status'] == 'new') &
        (pending_df['workflow_secondary_status'] == 'new')
    )
    return pending_df[new_mask].copy(), pending_df[~new_mask].copy()


# ── Excel helpers ─────────────────────────────────────────────────────────────

COLORS = {
    'title_bg':   '1F3864',
    'header_bg':  '4472C4',
    'dept_bg':    'FFF2CC',
    'total_bg':   'D6E4F0',
    'white':      'FFFFFF',
    'black':      '000000',
    'alt_row':    'F2F2F2',
}

thin = Side(style='thin')
STD_BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def _cell(ws, row, col, value='', bg=None, bold=False, fc='000000', ah='center'):
    c = ws.cell(row=row, column=col, value=value)
    if bg:
        c.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    c.font = Font(name='Calibri', size=11, bold=bold, color=fc)
    c.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=True)
    c.border = STD_BORDER
    return c


def _auto_width(ws, col_count):
    for col in range(1, col_count + 1):
        max_len = 0
        for row in ws.iter_rows(min_col=col, max_col=col, values_only=False):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col)].width = min(max_len + 4, 40)


def build_pending_sheet(wb, sheet_name: str, pending_df: pd.DataFrame,
                        end_date: date, new_new_cutoff_days: int):
    """Build one pending-opportunities sheet for IPD or OPD."""
    ws = wb.create_sheet(sheet_name)

    HEADERS = ['PA Name', 'Email', 'Doctor(s)', 'Department',
               'New Cases', 'Follow-up Pending', 'Total Pending']
    N_COLS = len(HEADERS)
    last_col = get_column_letter(N_COLS)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    c = ws.cell(row=1, column=1,
                value=f"{sheet_name} — Pending Opportunities  (as of {end_date.strftime('%d %b %Y')})")
    c.font  = Font(name='Calibri', size=13, bold=True, color=COLORS['white'])
    c.fill  = PatternFill(start_color=COLORS['title_bg'], end_color=COLORS['title_bg'], fill_type='solid')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    # Headers
    for ci, h in enumerate(HEADERS, 1):
        _cell(ws, 2, ci, h, bg=COLORS['header_bg'], bold=True, fc=COLORS['white'])
    ws.row_dimensions[2].height = 32

    filtered = calculate_pending(pending_df, end_date, new_new_cutoff_days)

    if filtered.empty:
        ws.merge_cells(f'A3:{last_col}3')
        _cell(ws, 3, 1, "No pending cases found.", bg='FCE4D6', bold=True)
        _auto_width(ws, N_COLS)
        ws.freeze_panes = 'A3'
        return

    new_df, fu_df = split_new_vs_followup(filtered)

    # Per-agent counts (distinct patients per bucket)
    def _count_by_agent(sub: pd.DataFrame) -> dict:
        """Returns {agent_id: distinct_patient_count}"""
        if sub.empty:
            return {}
        return sub.groupby('agent_id')['patient_id'].nunique().to_dict()

    new_by_agent = _count_by_agent(new_df)
    fu_by_agent  = _count_by_agent(fu_df)
    all_agent_ids = set(new_by_agent) | set(fu_by_agent)

    # Build agent-level summary rows
    # Take dept, doctor, name, email from the first row of that agent in filtered
    agent_meta = (
        filtered.drop_duplicates('agent_id')
        .set_index('agent_id')[['agent_name', 'agent_email', 'department', 'doctor_name']]
        .to_dict('index')
    )

    rows = []
    for aid in all_agent_ids:
        meta  = agent_meta.get(aid, {})
        new_c = new_by_agent.get(aid, 0)
        fu_c  = fu_by_agent.get(aid, 0)
        rows.append({
            'agent_name': meta.get('agent_name', str(aid)),
            'email':      meta.get('agent_email', ''),
            'department': meta.get('department', 'Unknown'),
            'doctor':     meta.get('doctor_name', ''),
            'new':        new_c,
            'fu':         fu_c,
            'total':      new_c + fu_c,
        })

    # Group by department, sort dept by total DESC, agents by total DESC
    dept_totals = defaultdict(int)
    for r in rows:
        dept_totals[r['department']] += r['total']
    rows.sort(key=lambda r: (-dept_totals[r['department']], r['department'].upper(), -r['total']))

    data_row = 3
    grand_new = grand_fu = 0

    from itertools import groupby
    for dept_name, dept_group in groupby(rows, key=lambda r: r['department']):
        dept_rows = list(dept_group)
        d_new = sum(r['new'] for r in dept_rows)
        d_fu  = sum(r['fu']  for r in dept_rows)
        d_tot = d_new + d_fu

        # Dept band row (merged cols 1–2, label in col 1)
        ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row, end_column=2)
        _cell(ws, data_row, 1, f"{dept_name} — TOTAL",
              bg=COLORS['dept_bg'], bold=True, ah='center')
        _cell(ws, data_row, 3, '',    bg=COLORS['dept_bg'], bold=True)
        _cell(ws, data_row, 4, dept_name, bg=COLORS['dept_bg'], bold=True)
        _cell(ws, data_row, 5, d_new, bg=COLORS['dept_bg'], bold=True)
        _cell(ws, data_row, 6, d_fu,  bg=COLORS['dept_bg'], bold=True)
        _cell(ws, data_row, 7, d_tot, bg=COLORS['dept_bg'], bold=True)
        ws.row_dimensions[data_row].height = 20
        data_row += 1

        for i, r in enumerate(dept_rows):
            bg = COLORS['alt_row'] if i % 2 else None
            _cell(ws, data_row, 1, r['agent_name'], bg=bg, ah='left')
            _cell(ws, data_row, 2, r['email'],      bg=bg, ah='left')
            _cell(ws, data_row, 3, r['doctor'],     bg=bg, ah='left')
            _cell(ws, data_row, 4, r['department'], bg=bg)
            _cell(ws, data_row, 5, r['new'],        bg=bg, bold=True)
            _cell(ws, data_row, 6, r['fu'],         bg=bg, bold=True)
            _cell(ws, data_row, 7, r['total'],      bg=bg, bold=True)
            data_row += 1

        grand_new += d_new
        grand_fu  += d_fu

    # Grand total
    ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row, end_column=3)
    _cell(ws, data_row, 1, 'TOTAL', bg=COLORS['total_bg'], bold=True)
    _cell(ws, data_row, 4, '',      bg=COLORS['total_bg'], bold=True)
    _cell(ws, data_row, 5, grand_new,            bg=COLORS['total_bg'], bold=True)
    _cell(ws, data_row, 6, grand_fu,             bg=COLORS['total_bg'], bold=True)
    _cell(ws, data_row, 7, grand_new + grand_fu, bg=COLORS['total_bg'], bold=True)
    ws.row_dimensions[data_row].height = 22

    _auto_width(ws, N_COLS)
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
    print(f"\nFetching pending data as of {end_date.strftime('%d-%m-%Y')} ...\n")

    with get_db_connection() as conn:
        ipd_df = pd.read_sql(IPD_PENDING_SQL, conn)
        opd_df = pd.read_sql(OPD_PENDING_SQL, conn)

    print(f"  IPD rows fetched : {len(ipd_df)}")
    print(f"  OPD rows fetched : {len(opd_df)}")

    wb = Workbook()
    wb.remove(wb.active)  # remove default empty sheet

    # IPD: new-new cutoff = 4 days
    build_pending_sheet(wb, "IPD Pending", ipd_df, end_date, new_new_cutoff_days=4)

    # OPD: new-new cutoff = 1 day (standard)
    build_pending_sheet(wb, "OPD Pending", opd_df, end_date, new_new_cutoff_days=1)

    out_file = f"Parmanand_Pending_Opportunities_{end_date.strftime('%d-%m-%Y')}.xlsx"
    wb.save(out_file)
    print(f"\nSaved: {out_file}")


if __name__ == '__main__':
    main()
