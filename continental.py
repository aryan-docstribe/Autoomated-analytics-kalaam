r"""
Continental Report Generator
Generates department-wise and counsellor-wise Patient Engagement Performance
for all IPD workflow types (ip_admission, procedure, etc.).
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
    'peach': 'FCE4D6'
}

# IDs to exclude (rishav + transfer team)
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


def get_date_input():
    while True:
        try:
            start_str = input("Enter START date (DD-MM-YYYY): ")
            start_date = datetime.strptime(start_str, "%d-%m-%Y").date()

            end_str = input("Enter END date (DD-MM-YYYY): ")
            end_date = datetime.strptime(end_str, "%d-%m-%Y").date()

            if start_date > end_date:
                print("Start date cannot be after end date. Try again.\n")
                continue

            center_name = input("Enter Center Name (optional, press Enter for all): ").strip()
            center_name = center_name if center_name else None
            print(f"\nFetching data from: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
            return start_date, end_date, center_name
        except ValueError:
            print("Invalid date format. Please use DD-MM-YYYY format.\n")


def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False,
                     align_h='left', align_v='center', border=True):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    if border:
        thin = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
        cell.border = thin


def _pct_int(numerator, denominator):
    if not denominator:
        return 0
    return int(((numerator / denominator) * 100) + 0.5)


# ---------------------------------------------------------------------------
# DATA FETCHING
# ---------------------------------------------------------------------------

def fetch_continental_data(start_date, end_date, center_name=None):
    """
    Fetch call_history joined with visits_actions (workflow_type='ipd').
    Returns: df (call-level data), pending_df, ni_df
    """
    conn = None
    try:
        conn = get_db_connection()

        # Main query: call_history joined to visits_actions for ipd workflow
        query = """
        SELECT
            ch.id                AS call_history_id,
            ch.patient_id,
            ch.created_by_id,
            TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))) AS counsellor_name,
            (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
            ch.call_status,
            ch.call_reason,
            sa.action_id         AS selected_action_id,
            va.action_type,
            va.workflow_type,
            COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown') AS department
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

        LEFT JOIN public.users u
            ON u.id = ch.created_by_id

        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.created_by_id != ALL(%s)
          AND va.workflow_type = 'ipd'
        """
        params = [start_date, end_date, EXCLUDED_IDS]

        if center_name:
            query += "  AND c.name = %s\n"
            params.append(center_name)

        query += "ORDER BY ch.patient_id, ch.id, sa.action_id"

        df = pd.read_sql(query, conn, params=params)

        # Pending data for ipd workflow
        pending_query = """
        SELECT
            va.patient_id,
            va.action_type,
            va.agent_id,
            TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))) AS counsellor_name,
            COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown') AS department,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at
        FROM public.visits_actions va
        LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
        LEFT JOIN public.prescriptions pr ON pr.id = pv.prescription_id
        LEFT JOIN public.centers c ON c.id = pr.center_id
        LEFT JOIN public.users u ON u.id = va.agent_id
        WHERE va.workflow_type = 'ipd'
          AND va.agent_id != ALL(%s)
        """
        p_params = [EXCLUDED_IDS]
        if center_name:
            pending_query += "  AND c.name = %s\n"
            p_params.append(center_name)

        pending_df = pd.read_sql(pending_query, conn, params=p_params)

        # Not Interested patient details
        ni_query = """
        SELECT DISTINCT
            ch.patient_id,
            TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))) AS counsellor_name,
            (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
            ch.call_status,
            COALESCE(ch.remarks, '') AS remarks
        FROM public.call_history ch
        LEFT JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa ON ch.meta_data ? 'selected_actions'
        LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
        LEFT JOIN public.users u ON u.id = ch.created_by_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.created_by_id != ALL(%s)
          AND ch.call_reason IN ('not_interested', 'notinterested')
          AND va.workflow_type = 'ipd'
        ORDER BY counsellor_name, call_date DESC
        """
        ni_df = pd.read_sql(ni_query, conn, params=(start_date, end_date, EXCLUDED_IDS))

        return df, pending_df, ni_df

    except Exception as e:
        print(f"Error fetching data: {e}")
        raise
    finally:
        if conn:
            conn.close()


def calculate_metrics_for_calls(calls_df):
    """
    Calculate metrics from a deduplicated calls dataframe.
    calls_df should have one row per (call_history_id) — already deduplicated.
    Returns dict with outreach, connected, completed, bookings, follow_up, not_interested, etc.
    """
    if calls_df.empty:
        return {
            'outreach': 0, 'connected': 0, 'connected_pct': 0,
            'not_connected': 0, 'not_connected_pct': 0,
            'completed': 0, 'bookings': 0, 'care_impact_rate': 0,
            'follow_up': 0, 'not_interested': 0, 'pending': 0,
        }

    outreach = int(calls_df['patient_id'].nunique())

    # Connected = unique patients with at least one connected call
    connected_mask = calls_df['call_status'].str.lower().isin(['connected', 'connect', 'connectec'])
    connected_patients = calls_df[connected_mask]['patient_id'].unique()
    connected = len(connected_patients)
    not_connected = max(0, outreach - connected)

    # For connected patients, take the latest call_reason per patient
    connected_calls = calls_df[connected_mask].copy()
    connected_calls = connected_calls.sort_values('call_date', ascending=False)
    latest = connected_calls.drop_duplicates(subset=['patient_id'], keep='first')

    # Normalize call_reason
    reason_map = {
        'notinterested': 'not_interested',
        'followup': 'follow_up',
        'follow_up_call': 'follow_up',
    }
    latest['reason_norm'] = latest['call_reason'].str.lower().str.strip().str.replace('-', '_').str.replace(' ', '_')
    latest['reason_norm'] = latest['reason_norm'].map(lambda x: reason_map.get(x, x))

    completed = int((latest['reason_norm'] == 'visited').sum())
    bookings = int((latest['reason_norm'] == 'booking').sum())
    not_interested = int((latest['reason_norm'] == 'not_interested').sum())
    follow_up = max(0, connected - completed - bookings - not_interested)

    return {
        'outreach': outreach,
        'connected': connected,
        'connected_pct': _pct_int(connected, outreach),
        'not_connected': not_connected,
        'not_connected_pct': _pct_int(not_connected, outreach),
        'completed': completed,
        'bookings': bookings,
        'care_impact_rate': _pct_int(completed + bookings, connected),
        'follow_up': follow_up,
        'not_interested': not_interested,
        'pending': 0,
    }


def calculate_pending_count(pending_df_subset, end_date):
    """Calculate pending count from pending data subset."""
    if pending_df_subset.empty:
        return 0
    ap_df = pending_df_subset.copy()
    ap_df['created_at'] = pd.to_datetime(ap_df['created_at'], utc=True)
    ap_df['follow_up_date'] = pd.to_datetime(ap_df['follow_up_date'], errors='coerce')

    cutoff_new_new = (pd.Timestamp(end_date) - pd.Timedelta(days=1)).tz_localize('UTC')
    cutoff_followup = pd.Timestamp(end_date) - pd.Timedelta(days=1)

    pending_filtered = ap_df[
        (
            (ap_df['workflow_status'] == 'new') &
            (ap_df['workflow_secondary_status'] == 'new') &
            (ap_df['created_at'].notna()) &
            (ap_df['created_at'] < cutoff_new_new)
        ) |
        (
            (ap_df['workflow_status'].isin([
                'follow_up', 'booking', 'insurance_loan_pending',
                'waiting_for_doctor_reports', 'second_opinion', 'cost_help'
            ])) &
            (ap_df['follow_up_date'].notna()) &
            (ap_df['follow_up_date'].dt.date <= cutoff_followup.date())
        ) |
        (
            (ap_df['workflow_status'] == 'new') &
            (ap_df['workflow_secondary_status'] == 'couldnt_reach_patient') &
            (ap_df['follow_up_date'].notna()) &
            (ap_df['follow_up_date'].dt.date <= cutoff_followup.date())
        )
    ]
    return int(pending_filtered['patient_id'].nunique())


# ---------------------------------------------------------------------------
# REPORT GENERATION
# ---------------------------------------------------------------------------

def generate_continental_report(start_date, end_date, center_name=None):
    print("Fetching data...")
    df, pending_df, ni_df = fetch_continental_data(start_date, end_date, center_name)

    if df.empty:
        print("No data found for the given date range.")
        return

    # CRITICAL: Deduplicate — each call has multiple rows (one per selected_action).
    # Keep one row per call_history_id for metric counts.
    # But first, get department mapping per counsellor (pick most frequent dept).
    df['counsellor_name'] = df['counsellor_name'].fillna('Unknown').str.strip().replace('', 'Unknown')
    df['department'] = df['department'].fillna('Unknown').str.strip().replace('', 'Unknown')

    # Department mapping: per created_by_id, pick most frequent department
    dept_map = (df.groupby('created_by_id')['department']
                .agg(lambda x: x.value_counts().index[0])
                .to_dict())

    # Deduplicate to one row per call
    calls = df.drop_duplicates(subset=['call_history_id']).copy()

    # Map department to each counsellor
    calls['department'] = calls['created_by_id'].map(dept_map).fillna('Unknown')

    print(f"Total unique calls: {len(calls)}, unique patients: {calls['patient_id'].nunique()}")

    wb = Workbook()
    # Use the default sheet as "IPD Report"
    wb.active.title = "IPD Report"

    def sc(cell, bg=None, fc='000000', bold=False, ah='center'):
        apply_cell_style(cell, bg_color=bg, font_color=fc, bold=bold, align_h=ah)

    # ------------------------------------------------------------------
    # COLUMN DEFINITIONS
    # ------------------------------------------------------------------
    METRIC_COLS = [
        ('Unique Patient\nOutreach', 'outreach', None, COLORS['black'], True),
        ('Total Patient Educated\n(Connected)',
         lambda m: f"{m['connected']} ({m['connected_pct']}%)",
         COLORS['light_blue'], COLORS['black'], True),
        ('Not Connected',
         lambda m: f"{m['not_connected']} ({m['not_connected_pct']}%)",
         COLORS['peach'], COLORS['black'], True),
        ('Completed', 'completed', COLORS['light_green'], COLORS['black'], True),
        ('Bookings', 'bookings', COLORS['light_green'], COLORS['black'], True),
        ('Care Impact\nRate',
         lambda m: f"{m['care_impact_rate']}%",
         COLORS['green'], COLORS['white'], True),
        ('Follow Up', 'follow_up', COLORS['light_blue'], COLORS['black'], False),
        ('Not Interested', 'not_interested', COLORS['red'], COLORS['white'], True),
        ('Total Pending', 'pending', COLORS['orange'], COLORS['black'], True),
    ]
    n_metrics = len(METRIC_COLS)
    total_cols = 2 + n_metrics
    last_col = get_column_letter(total_cols)

    # ------------------------------------------------------------------
    # Build counsellor metrics (deduplicated calls)
    # ------------------------------------------------------------------
    all_counsellor_metrics = []  # (dept, name, agent_id, metrics)
    seen_agent_ids = set()

    for agent_id in calls['created_by_id'].unique():
        agent_calls = calls[calls['created_by_id'] == agent_id]
        name = agent_calls.iloc[0]['counsellor_name']
        dept = agent_calls.iloc[0]['department']
        m = calculate_metrics_for_calls(agent_calls)

        # Add pending
        agent_pending = pending_df[pending_df['agent_id'] == agent_id] if not pending_df.empty else pending_df.iloc[0:0]
        m['pending'] = calculate_pending_count(agent_pending, end_date)

        all_counsellor_metrics.append((dept, name, agent_id, m))
        seen_agent_ids.add(agent_id)

    # Add pending-only counsellors (no calls but have pending)
    if not pending_df.empty:
        for agent_id in set(pending_df['agent_id'].unique()) - seen_agent_ids:
            agent_pending = pending_df[pending_df['agent_id'] == agent_id]
            pending_count = calculate_pending_count(agent_pending, end_date)
            if pending_count == 0:
                continue
            name = agent_pending.iloc[0]['counsellor_name'] or str(agent_id)
            dept = agent_pending.iloc[0]['department']
            m = {
                'outreach': 0, 'connected': 0, 'connected_pct': 0,
                'not_connected': 0, 'not_connected_pct': 0,
                'completed': 0, 'bookings': 0, 'care_impact_rate': 0,
                'follow_up': 0, 'not_interested': 0, 'pending': pending_count,
            }
            all_counsellor_metrics.append((dept, name, agent_id, m))

    # Sort by outreach descending
    all_counsellor_metrics.sort(key=lambda x: x[3]['outreach'], reverse=True)

    # Group by department
    from collections import defaultdict
    dept_groups = defaultdict(list)
    for dept, name, agent_id, m in all_counsellor_metrics:
        dept_groups[dept].append((name, m))

    # Sort departments by total outreach
    dept_data = sorted(dept_groups.items(), key=lambda x: sum(m['outreach'] for _, m in x[1]), reverse=True)

    # Compute totals
    totals = {k: 0 for k in ['outreach', 'connected', 'not_connected', 'completed',
                              'bookings', 'follow_up', 'not_interested', 'pending']}
    for _, _, _, m in all_counsellor_metrics:
        for k in totals:
            totals[k] += m[k]
    totals['connected_pct'] = _pct_int(totals['connected'], totals['outreach'])
    totals['not_connected_pct'] = _pct_int(totals['not_connected'], totals['outreach'])
    totals['care_impact_rate'] = _pct_int(totals['completed'] + totals['bookings'], totals['connected'])

    # ==================================================================
    # SHEET 1: IPD Report (dept-wise)
    # ==================================================================
    ws = wb["IPD Report"]

    row = 1
    ws.merge_cells(f'A{row}:{last_col}{row}')
    ws[f'A{row}'] = (
        f"IPD \u2013 Patient Engagement Performance "
        f"({start_date.strftime('%d %b')} \u2013 {end_date.strftime('%d %b %Y')})"
    )
    sc(ws[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws.row_dimensions[row].height = 30
    row += 1

    # Header
    ws[f'A{row}'] = 'Department'
    sc(ws[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws[f'B{row}'] = 'Counsellor'
    sc(ws[f'B{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    for mi, (header, _, bg, fc, bold) in enumerate(METRIC_COLS):
        col = get_column_letter(3 + mi)
        ws[f'{col}{row}'] = header
        sc(ws[f'{col}{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws.row_dimensions[row].height = 35
    row += 1

    # Data rows per department
    for dept, c_list in dept_data:
        dept_start = row
        for counsellor, m in c_list:
            ws[f'B{row}'] = counsellor
            sc(ws[f'B{row}'], bg=COLORS['light_blue_2'], bold=True)
            for mi, (_, key, bg, fc, bold) in enumerate(METRIC_COLS):
                col = get_column_letter(3 + mi)
                if callable(key):
                    ws[f'{col}{row}'] = key(m)
                else:
                    ws[f'{col}{row}'] = m.get(key, 0)
                sc(ws[f'{col}{row}'], bg=bg, fc=fc, bold=bold)
            row += 1
        dept_end = row - 1
        if dept_start != dept_end:
            ws.merge_cells(f'A{dept_start}:A{dept_end}')
        ws[f'A{dept_start}'] = dept
        apply_cell_style(ws[f'A{dept_start}'],
                         bg_color=COLORS['dark_green'], font_color=COLORS['white'],
                         bold=True, align_h='center', align_v='center')

    # TOTAL row
    ws[f'A{row}'] = 'TOTAL'
    sc(ws[f'A{row}'], bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
    ws[f'B{row}'] = ''
    sc(ws[f'B{row}'], bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)
    for mi, (_, key, bg, fc, bold) in enumerate(METRIC_COLS):
        col = get_column_letter(3 + mi)
        if callable(key):
            ws[f'{col}{row}'] = key(totals)
        else:
            ws[f'{col}{row}'] = totals.get(key, 0)
        sc(ws[f'{col}{row}'], bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)

    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 20
    for mi in range(n_metrics):
        ws.column_dimensions[get_column_letter(3 + mi)].width = 18

    # ==================================================================
    # SHEET 2: Not Interested Patients
    # ==================================================================
    ws_ni = wb.create_sheet("Not Interested Patients")

    ni_unique = ni_df.drop_duplicates(subset=['patient_id']) if not ni_df.empty else ni_df
    ni_count = len(ni_unique)

    ni_row = 1
    ws_ni.merge_cells(f'A{ni_row}:E{ni_row}')
    ws_ni[f'A{ni_row}'] = f"Not Interested Patients \u2014 Total: {ni_count} unique patients"
    sc(ws_ni[f'A{ni_row}'], bg=COLORS['red'], fc=COLORS['white'], bold=True)
    ws_ni.row_dimensions[ni_row].height = 28
    ni_row += 1

    ni_headers = ['Patient ID', 'Counsellor', 'Call Date', 'Call Status', 'Remarks']
    for ci, h in enumerate(ni_headers, 1):
        cell = ws_ni.cell(row=ni_row, column=ci, value=h)
        sc(cell, bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ni_row += 1

    if not ni_df.empty:
        for _, nrow in ni_df.iterrows():
            ws_ni.cell(row=ni_row, column=1, value=str(nrow['patient_id']))
            ws_ni.cell(row=ni_row, column=2, value=str(nrow['counsellor_name']))
            call_date_val = nrow['call_date']
            if hasattr(call_date_val, 'strftime'):
                call_date_val = call_date_val.strftime('%d-%m-%Y')
            ws_ni.cell(row=ni_row, column=3, value=str(call_date_val))
            ws_ni.cell(row=ni_row, column=4, value=str(nrow['call_status']))
            ws_ni.cell(row=ni_row, column=5, value=str(nrow['remarks']))
            for ci in range(1, 6):
                sc(ws_ni.cell(row=ni_row, column=ci))
            ni_row += 1

    ni_row += 1

    ws_ni.merge_cells(f'A{ni_row}:E{ni_row}')
    ws_ni[f'A{ni_row}'] = "Not Interested \u2014 Summary by Counsellor"
    sc(ws_ni[f'A{ni_row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ni_row += 1

    sum_headers = ['Counsellor', 'Not Interested Count', '% of Total NI']
    for ci, h in enumerate(sum_headers, 1):
        cell = ws_ni.cell(row=ni_row, column=ci, value=h)
        sc(cell, bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ni_row += 1

    if not ni_df.empty and ni_count > 0:
        ni_summary = ni_unique.groupby('counsellor_name').size().reset_index(name='count')
        ni_summary = ni_summary.sort_values('count', ascending=False)
        for _, srow in ni_summary.iterrows():
            ws_ni.cell(row=ni_row, column=1, value=srow['counsellor_name'])
            sc(ws_ni.cell(row=ni_row, column=1))
            ws_ni.cell(row=ni_row, column=2, value=int(srow['count']))
            sc(ws_ni.cell(row=ni_row, column=2))
            ws_ni.cell(row=ni_row, column=3, value=f"{_pct_int(int(srow['count']), ni_count)}%")
            sc(ws_ni.cell(row=ni_row, column=3))
            ni_row += 1

        ws_ni.cell(row=ni_row, column=1, value='TOTAL')
        sc(ws_ni.cell(row=ni_row, column=1), bold=True)
        ws_ni.cell(row=ni_row, column=2, value=ni_count)
        sc(ws_ni.cell(row=ni_row, column=2), bold=True)
        ws_ni.cell(row=ni_row, column=3, value='100%')
        sc(ws_ni.cell(row=ni_row, column=3), bold=True)

    ws_ni.column_dimensions['A'].width = 40
    ws_ni.column_dimensions['B'].width = 22
    ws_ni.column_dimensions['C'].width = 18
    ws_ni.column_dimensions['D'].width = 16
    ws_ni.column_dimensions['E'].width = 60

    # ==================================================================
    # SHEET 3: Counsellor Wise Performance Stats
    # ==================================================================
    ws_perf = wb.create_sheet("Counsellor Wise Performance Stats")

    perf_headers = [
        'Counsellor', 'Unique\nOutreach', 'Connected', 'Connected %',
        'Not Connected', 'Visited', 'Booking', 'Follow Up',
        'Not Interested', 'Care Impact\nRate',
    ]

    perf_row = 1
    ws_perf.merge_cells(f'A{perf_row}:{get_column_letter(len(perf_headers))}{perf_row}')
    ws_perf[f'A{perf_row}'] = "Counsellor Wise Performance Stats"
    sc(ws_perf[f'A{perf_row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    perf_row += 1

    for ci, h in enumerate(perf_headers, 1):
        cell = ws_perf.cell(row=perf_row, column=ci, value=h)
        sc(cell, bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws_perf.row_dimensions[perf_row].height = 35
    perf_row += 1

    for _, name, _, m in all_counsellor_metrics:
        row_vals = [
            name, m['outreach'], m['connected'], f"{m['connected_pct']}%",
            m['not_connected'], m['completed'], m['bookings'],
            m['follow_up'], m['not_interested'], f"{m['care_impact_rate']}%",
        ]
        cir = m['care_impact_rate']
        cir_bg = COLORS['red'] if cir == 0 else (COLORS['green'] if cir >= 20 else COLORS['peach'])
        cir_fc = COLORS['white'] if cir == 0 or cir >= 20 else COLORS['black']

        for ci, val in enumerate(row_vals, 1):
            cell = ws_perf.cell(row=perf_row, column=ci, value=val)
            if ci == 1:
                sc(cell, bg=COLORS['light_blue_2'], bold=True)
            elif ci == 10:
                sc(cell, bg=cir_bg, fc=cir_fc, bold=True)
            elif ci in (6, 7):
                sc(cell, bg=COLORS['light_green'], bold=True)
            elif ci == 5:
                sc(cell, bg=COLORS['peach'])
            elif ci == 9:
                sc(cell, bg=COLORS['peach'])
            else:
                sc(cell)
        perf_row += 1

    # TOTAL row
    total_vals = [
        'TOTAL', totals['outreach'], totals['connected'], f"{totals['connected_pct']}%",
        totals['not_connected'], totals['completed'], totals['bookings'],
        totals['follow_up'], totals['not_interested'], f"{totals['care_impact_rate']}%",
    ]
    for ci, val in enumerate(total_vals, 1):
        cell = ws_perf.cell(row=perf_row, column=ci, value=val)
        sc(cell, bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)

    ws_perf.column_dimensions['A'].width = 20
    for ci in range(2, len(perf_headers) + 1):
        ws_perf.column_dimensions[get_column_letter(ci)].width = 16

    # ==================================================================
    # SHEET 4: Counsellor Unique Patient Breakdown
    # ==================================================================
    ws_ab = wb.create_sheet("Counsellor Breakdown")

    # Prepare data — use full df (with action rows) for priority-based dedup
    bd_df = df.copy()
    bd_df['call_status'] = bd_df['call_status'].str.lower().str.strip()
    bd_df['call_reason'] = bd_df['call_reason'].str.lower().str.strip().str.replace('-', '_').str.replace(' ', '_')
    bd_reason_map = {'notinterested': 'not_interested', 'followup': 'follow_up', 'follow_up_call': 'follow_up'}
    bd_df['call_reason'] = bd_df['call_reason'].map(lambda x: bd_reason_map.get(x, x))

    ab_row = 1
    ab_headers = [
        'Counsellor', 'Unique\nOutreach', 'Connected', 'Connected %',
        'Not Connected', 'Not Connected %', 'Completed', 'Bookings',
        'Follow Up', 'Not Interested', 'Care Impact\nRate',
    ]
    last_ab_col = get_column_letter(len(ab_headers))
    ws_ab.merge_cells(f'A{ab_row}:{last_ab_col}{ab_row}')
    ws_ab[f'A{ab_row}'] = (
        f"Counsellor Unique Patient Breakdown "
        f"({start_date.strftime('%d %b')} \u2013 {end_date.strftime('%d %b %Y')})"
    )
    sc(ws_ab[f'A{ab_row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws_ab.row_dimensions[ab_row].height = 30
    ab_row += 1

    for ci, h in enumerate(ab_headers, 1):
        cell = ws_ab.cell(row=ab_row, column=ci, value=h)
        sc(cell, bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws_ab.row_dimensions[ab_row].height = 35
    ab_row += 1

    priority_map = {'visited': 1, 'booking': 2, 'follow_up': 3, 'not_interested': 4}
    bd_totals = {'outreach': 0, 'connected': 0, 'not_connected': 0,
                 'completed': 0, 'bookings': 0, 'follow_up': 0, 'not_interested': 0}

    for agent_id in calls['created_by_id'].unique():
        agent_df = bd_df[bd_df['created_by_id'] == agent_id]
        if agent_df.empty:
            continue
        agent_name = agent_df.iloc[0]['counsellor_name']

        # Priority-based dedup: per patient, pick the best call_reason
        agent_p = agent_df.copy()
        agent_p['priority'] = agent_p['call_reason'].map(priority_map).fillna(99)
        priority_df = (
            agent_p.sort_values(['patient_id', 'call_date', 'priority', 'call_history_id'],
                                ascending=[True, False, True, False])
            .drop_duplicates(subset=['patient_id'], keep='first')
        )
        # For connected: latest call per patient
        latest_df = (
            agent_df.sort_values(['patient_id', 'call_date', 'call_history_id'],
                                 ascending=[True, False, False])
            .drop_duplicates(subset=['patient_id'], keep='first')
        )

        outreach = int(priority_df['patient_id'].nunique())
        connected = int(latest_df[latest_df['call_status'].str.lower().isin(['connected', 'connect', 'connectec'])]['patient_id'].nunique())
        not_connected = max(0, outreach - connected)
        completed = int(priority_df[priority_df['call_reason'] == 'visited']['patient_id'].nunique())
        bookings = int(priority_df[priority_df['call_reason'] == 'booking']['patient_id'].nunique())
        follow_up = int(priority_df[priority_df['call_reason'] == 'follow_up']['patient_id'].nunique())
        not_interested = int(priority_df[priority_df['call_reason'] == 'not_interested']['patient_id'].nunique())
        cir = _pct_int(completed + bookings, connected)

        for k, v in [('outreach', outreach), ('connected', connected), ('not_connected', not_connected),
                      ('completed', completed), ('bookings', bookings), ('follow_up', follow_up),
                      ('not_interested', not_interested)]:
            bd_totals[k] += v

        row_vals = [
            agent_name, outreach, connected, f"{_pct_int(connected, outreach)}%",
            not_connected, f"{_pct_int(not_connected, outreach)}%",
            completed, bookings, follow_up, not_interested, f"{cir}%",
        ]

        cir_bg = COLORS['red'] if cir == 0 else (COLORS['green'] if cir >= 20 else COLORS['peach'])
        cir_fc = COLORS['white'] if cir == 0 or cir >= 20 else COLORS['black']

        for ci, val in enumerate(row_vals, 1):
            cell = ws_ab.cell(row=ab_row, column=ci, value=val)
            if ci == 1:
                sc(cell, bg=COLORS['light_blue_2'], bold=True, ah='left')
            elif ci == 11:
                sc(cell, bg=cir_bg, fc=cir_fc, bold=True)
            elif ci in (7, 8):
                sc(cell, bg=COLORS['light_green'], bold=True)
            elif ci in (5, 6):
                sc(cell, bg=COLORS['peach'])
            elif ci == 10:
                sc(cell, bg=COLORS['peach'])
            else:
                sc(cell)
        ab_row += 1

    # TOTAL row
    t_cir = _pct_int(bd_totals['completed'] + bd_totals['bookings'], bd_totals['connected'])
    total_row_vals = [
        'TOTAL', bd_totals['outreach'], bd_totals['connected'],
        f"{_pct_int(bd_totals['connected'], bd_totals['outreach'])}%",
        bd_totals['not_connected'], f"{_pct_int(bd_totals['not_connected'], bd_totals['outreach'])}%",
        bd_totals['completed'], bd_totals['bookings'], bd_totals['follow_up'],
        bd_totals['not_interested'], f"{t_cir}%",
    ]
    for ci, val in enumerate(total_row_vals, 1):
        cell = ws_ab.cell(row=ab_row, column=ci, value=val)
        sc(cell, bg=COLORS['dark_green'], fc=COLORS['white'], bold=True)

    ws_ab.column_dimensions['A'].width = 25
    for ci in range(2, len(ab_headers) + 1):
        ws_ab.column_dimensions[get_column_letter(ci)].width = 16

    # ==================================================================
    # SAVE
    # ==================================================================
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    center_tag = f"_{center_name}" if center_name else ""
    filename = (
        f"reports/Continental_Report"
        f"_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}"
        f"{center_tag}_{timestamp}.xlsx"
    )
    os.makedirs("reports", exist_ok=True)
    wb.active = 0  # Set first sheet as active to fix workbook.xml properties
    wb.save(filename)
    print(f"\nReport saved: {filename}")
    return filename


if __name__ == "__main__":
    start_date, end_date, center_name = get_date_input()
    generate_continental_report(start_date, end_date, center_name)
