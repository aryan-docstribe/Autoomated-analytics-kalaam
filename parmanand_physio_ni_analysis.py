r"""
Parmanand - Physiotherapy & Not Interested Raw Data
Exact same logic as daily_analytics.py:
  - Source: call_history joined to visits_actions via meta_data->'selected_actions'
  - Date filter: call_history.created_at (IST) BETWEEN start AND end
  - Physiotherapy: all call rows where action_type = 'physiotherapy'
  - Not Interested: connected calls where workflow_status = 'not_interested'
                    OR workflow_secondary_status = 'not_interested'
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

# May 2026 — same date range you ran daily_analytics for
START_DATE = date(2026, 5, 1)
END_DATE   = date(2026, 5, 31)

COLORS = {
    'dark_blue':  '1F4E78',
    'light_blue': 'D6E4F5',
    'light_green':'C6E0B4',
    'green':      '70AD47',
    'red':        'C00000',
    'peach':      'FCE4D6',
    'orange':     'FFC000',
    'white':      'FFFFFF',
    'black':      '000000',
    'gray':       'D9D9D9',
}

# ── DB ────────────────────────────────────────────────────────────────────────

def get_conn():
    host    = os.getenv('DB_HOST', 'localhost')
    port    = os.getenv('DB_PORT', '5432')
    timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"Cannot reach {host}:{port} — {e}") from e
    return psycopg2.connect(
        host=host, database=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
        port=port, connect_timeout=timeout,
    )

# ── Base call_history query (mirrors daily_analytics.fetch_patient_engagement_data) ──

BASE_QUERY = """
SELECT
    ch.id                                                               AS call_history_id,
    ch.patient_id,
    ch.created_by_id,
    TRIM(COALESCE(u.first_name,'') || ' ' || COALESCE(u.last_name,'')) AS agent_name,
    u.email                                                             AS agent_email,
    (ch.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
    ch.call_status,
    ch.call_reason,
    sa.action_id                                                        AS selected_action_id,
    va.action_type,
    va.workflow_status,
    va.workflow_secondary_status,
    va.workflow_sub_status,
    va.workflow_secondary_sub_status,
    va.description                                                      AS remarks,
    va.follow_up_date,
    (va.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')      AS action_created_ist,
    pat.name                                                            AS patient_name,
    pat.phone                                                           AS mobile,
    pat.uhid,
    pat.is_active,
    c.name                                                              AS center_name,
    h.name                                                              AS hospital_name,
    pv.department,
    pv.doctor_name,
    (pv.visit_date AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')      AS visit_date_ist

FROM public.call_history ch

LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'

LEFT JOIN public.visits_actions va
    ON va.id::text = sa.action_id

LEFT JOIN public.patient_visits pv
    ON pv.id = va.visit_id

LEFT JOIN public.prescriptions pr
    ON pr.id = pv.prescription_id

LEFT JOIN public.centers c
    ON c.id = pr.center_id

LEFT JOIN public.hospitals h
    ON h.id = c.hospital_id

LEFT JOIN public.users u
    ON u.id = ch.created_by_id

LEFT JOIN public.patients pat
    ON pat.id = ch.patient_id

WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
  AND va.action_type IS NOT NULL

ORDER BY ch.patient_id, ch.id, sa.action_id
"""

# ── Styling helpers ───────────────────────────────────────────────────────────

def _thin():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def hdr(cell, text, bg=COLORS['dark_blue'], fc=COLORS['white']):
    cell.value = text
    cell.fill  = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font  = Font(name='Calibri', size=11, bold=True, color=fc)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = _thin()

def dat(cell, value, bg=None, bold=False):
    cell.value = value
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font  = Font(name='Calibri', size=10, bold=bold)
    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
    cell.border = _thin()

STATUS_BG = {
    'visited':       COLORS['light_green'],
    'booking':       COLORS['light_blue'],
    'not_interested':COLORS['peach'],
    'follow_up':     'B4C7E7',
}

def write_df_sheet(ws, df: pd.DataFrame, title: str, highlight_col: str = None):
    headers = list(df.columns)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    tc = ws.cell(row=1, column=1, value=title)
    tc.fill = PatternFill(start_color=COLORS['dark_blue'], end_color=COLORS['dark_blue'], fill_type='solid')
    tc.font = Font(name='Calibri', size=13, bold=True, color=COLORS['white'])
    tc.alignment = Alignment(horizontal='center', vertical='center')

    for ci, col in enumerate(headers, 1):
        hdr(ws.cell(row=2, column=ci), col)

    for ri, row in enumerate(df.itertuples(index=False), 3):
        vals = list(row)
        bg = None
        if highlight_col and highlight_col in headers:
            v = str(vals[headers.index(highlight_col)] or '').lower()
            bg = STATUS_BG.get(v)
        for ci, v in enumerate(vals, 1):
            if hasattr(v, 'strftime') and not pd.isnull(v):
                v = v.strftime('%d-%m-%Y %H:%M') if hasattr(v, 'hour') else v.strftime('%d-%m-%Y')
            elif hasattr(v, 'strftime') and pd.isnull(v):
                v = ''
            dat(ws.cell(row=ri, column=ci), v, bg=bg)

    for ci, col in enumerate(headers, 1):
        col_letter = get_column_letter(ci)
        max_len = max(
            len(str(col)),
            *(len(str(ws.cell(row=r, column=ci).value or '')) for r in range(3, ws.max_row + 1))
        )
        ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 36
    ws.freeze_panes = 'A3'


def add_summary(ws, physio_df, ni_df):
    rows = [
        ('Metric', 'Value'),
        ('Date Range', f"{START_DATE.strftime('%d %b %Y')}  –  {END_DATE.strftime('%d %b %Y')}"),
        ('Source', 'call_history → visits_actions (same as daily_analytics.py)'),
        ('', ''),
        ('── PHYSIOTHERAPY ──', ''),
        ('Unique Patients Outreached (Physio)', physio_df['patient_id'].nunique()),
        ('Total Call Rows (Physio)', len(physio_df)),
        ('', ''),
    ]
    if not physio_df.empty:
        for s, c in physio_df['workflow_status'].fillna('(null)').value_counts().items():
            rows.append((f'  workflow_status = {s}', c))

    rows += [
        ('', ''),
        ('── NOT INTERESTED ──', ''),
        ('Unique NI Patients (all task types)', ni_df['patient_id'].nunique()),
        ('Total NI Call Rows', len(ni_df)),
        ('', ''),
    ]
    if not ni_df.empty:
        for t, c in ni_df['action_type'].value_counts().items():
            rows.append((f'  NI – {t}', c))

    ws.title = 'Summary'
    ws.column_dimensions['A'].width = 52
    ws.column_dimensions['B'].width = 22
    for ri, (a, b) in enumerate(rows, 1):
        ca = ws.cell(row=ri, column=1, value=a)
        cb = ws.cell(row=ri, column=2, value=b)
        if ri == 1 or str(a).startswith('──'):
            for cell in (ca, cb):
                cell.fill = PatternFill(start_color=COLORS['dark_blue'], end_color=COLORS['dark_blue'], fill_type='solid')
                cell.font = Font(name='Calibri', size=11, bold=True, color=COLORS['white'])
        else:
            ca.font = Font(name='Calibri', size=11)
            cb.font = Font(name='Calibri', size=11, bold=True)
        ca.alignment = Alignment(horizontal='left',   vertical='center')
        cb.alignment = Alignment(horizontal='center', vertical='center')
    ws.freeze_panes = 'A2'


def main():
    print(f"DB: {os.getenv('DB_HOST')} / {os.getenv('DB_NAME')}")
    print(f"Date range: {START_DATE} to {END_DATE}  (call_history.created_at IST)")
    conn = get_conn()
    try:
        print("Fetching all call_history rows with action_type …")
        df = pd.read_sql(BASE_QUERY, conn, params=(START_DATE, END_DATE))
        print(f"  -> {len(df):,} total rows, {df['patient_id'].nunique():,} unique patients")
    finally:
        conn.close()

    # ── Normalize (mirrors daily_analytics) ──────────────────────────────────
    df['call_status_norm'] = df['call_status'].fillna('').str.strip().str.lower()
    df['call_status_norm'] = df['call_status_norm'].replace(
        {'connect': 'connected', 'connectec': 'connected'}
    )
    df['workflow_status_norm'] = (
        df['workflow_status'].fillna('')
        .str.strip().str.lower()
        .str.replace('-', '_').str.replace(' ', '_')
    )
    df['workflow_secondary_status_norm'] = (
        df['workflow_secondary_status'].fillna('')
        .str.strip().str.lower()
        .str.replace('-', '_').str.replace(' ', '_')
    )

    # ── Sheet 1: Physiotherapy raw data ──────────────────────────────────────
    physio_df = df[df['action_type'] == 'physiotherapy'].copy()
    print(f"\nPhysiotherapy rows : {len(physio_df):,}")
    print(f"  Unique patients  : {physio_df['patient_id'].nunique():,}")
    print("  workflow_status breakdown:")
    print(physio_df['workflow_status'].value_counts().to_string())

    # ── Sheet 2: Not Interested (all action types, connected calls only) ──────
    # Mirrors daily_analytics lines 1165-1170:
    #   (workflow_status_norm == 'not_interested') OR
    #   (workflow_secondary_status_norm == 'not_interested')
    ni_df = df[
        (df['call_status_norm'] == 'connected') &
        (
            (df['workflow_status_norm'] == 'not_interested') |
            (df['workflow_secondary_status_norm'] == 'not_interested')
        )
    ].copy()
    print(f"\nNot Interested rows (all types): {len(ni_df):,}")
    print(f"  Unique patients              : {ni_df['patient_id'].nunique():,}")
    print("  action_type breakdown:")
    print(ni_df['action_type'].value_counts().to_string())

    # NI – physio only
    ni_physio = ni_df[ni_df['action_type'] == 'physiotherapy'].copy()
    print(f"\nNI – Physiotherapy only: {ni_physio['patient_id'].nunique():,} unique patients, {len(ni_physio):,} rows")

    # ── Build Excel ───────────────────────────────────────────────────────────
    wb = Workbook()
    add_summary(wb.active, physio_df, ni_df)

    ws1 = wb.create_sheet('Physiotherapy Raw Data')
    write_df_sheet(
        ws1, physio_df.drop(columns=['call_status_norm','workflow_status_norm','workflow_secondary_status_norm'], errors='ignore'),
        f'Physiotherapy – All Call Rows  ({START_DATE.strftime("%d %b %Y")} to {END_DATE.strftime("%d %b %Y")})',
        highlight_col='workflow_status',
    )

    ws2 = wb.create_sheet('Not Interested – All Types')
    write_df_sheet(
        ws2, ni_df.drop(columns=['call_status_norm','workflow_status_norm','workflow_secondary_status_norm'], errors='ignore'),
        f'Not Interested – All Action Types  ({START_DATE.strftime("%d %b %Y")} to {END_DATE.strftime("%d %b %Y")})',
        highlight_col='workflow_status',
    )

    if not ni_physio.empty:
        ws3 = wb.create_sheet('NI – Physiotherapy Only')
        write_df_sheet(
            ws3, ni_physio.drop(columns=['call_status_norm','workflow_status_norm','workflow_secondary_status_norm'], errors='ignore'),
            f'Not Interested – Physiotherapy Only  ({START_DATE.strftime("%d %b %Y")} to {END_DATE.strftime("%d %b %Y")})',
            highlight_col='workflow_status',
        )

    out = f'Parmanand_Physio_NI_{START_DATE.strftime("%d%b%Y")}_to_{END_DATE.strftime("%d%b%Y")}.xlsx'
    wb.save(out)
    print(f"\nSaved: {out}")


if __name__ == '__main__':
    main()
