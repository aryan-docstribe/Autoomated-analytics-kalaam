r"""
Continental Report Generator
Generates department-wise and counsellor-wise Patient Engagement Performance
for IP Admission and Procedure action types.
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

# Color scheme (same as daily_analytics)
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

ACTION_TYPE = 'ip_admission'
ACTION_LABEL = 'IP Admission'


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


def _normalize_call_status(value):
    v = str(value or "").strip().lower()
    if v in {"connected", "connect", "connectec"}:
        return "connected"
    return v


def _normalize_call_reason(value):
    v = str(value or "").strip().lower().replace("-", "_").replace(" ", "_")
    mapping = {"followup": "follow_up", "follow_up_call": "follow_up", "notinterested": "not_interested"}
    return mapping.get(v, v)


def _pct_int(numerator, denominator):
    if not denominator:
        return 0
    return int(((numerator / denominator) * 100) + 0.5)


# ---------------------------------------------------------------------------
# DATA FETCHING
# ---------------------------------------------------------------------------

def fetch_continental_data(start_date, end_date, center_name=None):
    """
    Fetch call_history joined with visits_actions, patient_visits (for department),
    and users (for counsellor first_name).
    Only for ip_admission and procedure action types.
    """
    conn = None
    try:
        conn = get_db_connection()

        query = """
        SELECT
            ch.id                AS call_history_id,
            ch.patient_id,
            ch.created_by_id,
            u.first_name         AS counsellor_name,
            ch.created_at::date  AS call_date,
            ch.call_status,
            ch.call_reason,
            ch.meta_data,
            sa.action_id         AS selected_action_id,
            va.action_type,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at        AS action_created_at,
            va.agent_id,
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
          AND (%s IS NULL OR c.name = %s)
          AND va.action_type = 'ip_admission'

        ORDER BY ch.patient_id, ch.id, sa.action_id
        """

        df = pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))

        # Fetch pending data per agent for ip_admission and procedure
        pending_query = """
        SELECT
            va.patient_id,
            va.action_type,
            va.agent_id,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at
        FROM public.visits_actions va
        LEFT JOIN public.patient_visits pv
            ON pv.id = va.visit_id
        LEFT JOIN public.prescriptions pr
            ON pr.id = pv.prescription_id
        LEFT JOIN public.centers c
            ON c.id = pr.center_id
        WHERE va.action_type = 'ip_admission'
          AND (%s IS NULL OR c.name = %s)
        """

        pending_df = pd.read_sql(pending_query, conn, params=(center_name, center_name))

        return df, pending_df

    except Exception as e:
        print(f"Error fetching data: {e}")
        raise
    finally:
        if conn:
            conn.close()


def calculate_engagement_metrics(df_subset, pending_df_subset, start_date, end_date):
    """
    Calculate IP Admission patient engagement metrics for a data subset.
    Returns dict with all metric values.
    """
    action_df = df_subset[df_subset['action_type'] == ACTION_TYPE].copy()

    unique_outreach = int(action_df['patient_id'].nunique())

    action_df['call_status_norm'] = action_df['call_status'].apply(_normalize_call_status)
    connected_df = action_df[action_df['call_status_norm'] == 'connected'].copy()
    unique_connected = int(connected_df['patient_id'].nunique())
    unique_not_connected = max(0, unique_outreach - unique_connected)

    connected_df['wf_status_norm'] = connected_df['workflow_status'].apply(_normalize_call_reason)
    connected_df['wf_secondary_norm'] = connected_df['workflow_secondary_status'].apply(_normalize_call_reason)

    completed = int(connected_df[connected_df['wf_status_norm'] == 'visited']['patient_id'].nunique())
    bookings = int(connected_df[connected_df['wf_status_norm'] == 'booking']['patient_id'].nunique())
    follow_up = int(connected_df[connected_df['wf_status_norm'] == 'follow_up']['patient_id'].nunique())
    not_interested = int(connected_df[
        (connected_df['wf_status_norm'] == 'not_interested') |
        (connected_df['wf_secondary_norm'] == 'not_interested')
    ]['patient_id'].nunique())

    care_impact_rate = _pct_int(completed + bookings, unique_connected)
    connected_pct = _pct_int(unique_connected, unique_outreach)
    not_connected_pct = _pct_int(unique_not_connected, unique_outreach)

    # Pending calculation — ip_admission: new+new cutoff = 7 days before start
    ap_df = pending_df_subset[pending_df_subset['action_type'] == ACTION_TYPE].copy()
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

    pending_count = int(pending_filtered['patient_id'].nunique())

    return {
        'outreach': unique_outreach,
        'connected': unique_connected,
        'connected_pct': connected_pct,
        'not_connected': unique_not_connected,
        'not_connected_pct': not_connected_pct,
        'completed': completed,
        'bookings': bookings,
        'care_impact_rate': care_impact_rate,
        'follow_up': follow_up,
        'not_interested': not_interested,
        'pending': pending_count,
    }


# ---------------------------------------------------------------------------
# EXCEL — one vertical table, IP Admission only
# Col A = Department (merged), Col B = metric label, Col C+ = counsellor columns
# ---------------------------------------------------------------------------

def generate_continental_report(start_date, end_date, center_name=None):
    print("Fetching data...")
    df, pending_df = fetch_continental_data(start_date, end_date, center_name)

    if df.empty:
        print("No data found for the given date range.")
        return

    df['counsellor_name'] = df['counsellor_name'].fillna('Unknown').str.strip().replace('', 'Unknown')
    df['department'] = df['department'].fillna('Unknown').str.strip().replace('', 'Unknown')

    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("IP Admission Report")

    def sc(cell, bg=None, fc='000000', bold=False, ah='center'):
        apply_cell_style(cell, bg_color=bg, font_color=fc, bold=bold, align_h=ah)

    # ------------------------------------------------------------------
    # COLUMN DEFINITIONS (metric columns C onwards)
    # ------------------------------------------------------------------
    METRIC_COLS = [
        # (header, key_or_lambda, bg, fc, bold)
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
    total_cols = 2 + n_metrics  # A=dept, B=counsellor, C..=metrics
    last_col = get_column_letter(total_cols)

    # ------------------------------------------------------------------
    # Pre-compute: dept → [(counsellor, metrics)]
    # ------------------------------------------------------------------
    departments = sorted(df['department'].unique())
    dept_data = []  # list of (dept_name, [(counsellor, metrics)])
    for dept in departments:
        dept_df = df[df['department'] == dept]
        counsellors = sorted(dept_df['counsellor_name'].unique())
        c_list = []
        for counsellor in counsellors:
            c_df = dept_df[dept_df['counsellor_name'] == counsellor]
            c_agent_ids = c_df['created_by_id'].dropna().unique().tolist()
            c_pending = (pending_df[pending_df['agent_id'].isin(c_agent_ids)]
                         if not pending_df.empty else pending_df)
            m = calculate_engagement_metrics(c_df, c_pending, start_date, end_date)
            c_list.append((counsellor, m))
        dept_data.append((dept, c_list))

    # ------------------------------------------------------------------
    # ROW 1: TITLE
    # ------------------------------------------------------------------
    row = 1
    ws.merge_cells(f'A{row}:{last_col}{row}')
    ws[f'A{row}'] = (
        f"IP Admission – Patient Engagement Performance "
        f"({start_date.strftime('%d %b')} – {end_date.strftime('%d %b %Y')})"
    )
    sc(ws[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws.row_dimensions[row].height = 30
    row += 1

    # ------------------------------------------------------------------
    # ROW 2: HEADER — Department | Counsellor | Metric1 | Metric2 | ...
    # ------------------------------------------------------------------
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

    # ------------------------------------------------------------------
    # DATA ROWS — one row per counsellor, dept merged vertically
    # ------------------------------------------------------------------
    for dept, c_list in dept_data:
        dept_start = row

        for counsellor, m in c_list:
            # Col B: counsellor name
            ws[f'B{row}'] = counsellor
            sc(ws[f'B{row}'], bg=COLORS['light_blue_2'], bold=True)

            # Col C+: metric values
            for mi, (_, key, bg, fc, bold) in enumerate(METRIC_COLS):
                col = get_column_letter(3 + mi)
                if callable(key):
                    ws[f'{col}{row}'] = key(m)
                else:
                    ws[f'{col}{row}'] = m.get(key, 0)
                sc(ws[f'{col}{row}'], bg=bg, fc=fc, bold=bold)

            row += 1

        # Merge col A for department
        dept_end = row - 1
        if dept_start != dept_end:
            ws.merge_cells(f'A{dept_start}:A{dept_end}')
        ws[f'A{dept_start}'] = dept
        apply_cell_style(ws[f'A{dept_start}'],
                         bg_color=COLORS['dark_green'], font_color=COLORS['white'],
                         bold=True, align_h='center', align_v='center')

    # ------------------------------------------------------------------
    # Column widths
    # ------------------------------------------------------------------
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 20
    for mi in range(n_metrics):
        ws.column_dimensions[get_column_letter(3 + mi)].width = 18

    # Save
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    center_tag = f"_{center_name}" if center_name else ""
    filename = (
        f"reports/Continental_Report"
        f"_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}"
        f"{center_tag}_{timestamp}.xlsx"
    )
    os.makedirs("reports", exist_ok=True)
    wb.save(filename)
    print(f"\nReport saved: {filename}")
    return filename


if __name__ == "__main__":
    start_date, end_date, center_name = get_date_input()
    generate_continental_report(start_date, end_date, center_name)
