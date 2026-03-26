"""
Monthly Metrics Report Generator
Generates an Excel report with month-wise metrics (Nov, Dec, Jan, Feb, Mar + Total)
matching the dashboard format with colored cells.
"""

import os
import socket
import psycopg2
import calendar
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# Workflow IDs
OPD_WORKFLOW_ID = '6c5aff0f-ca94-4d82-a87b-fa7cb8c3f215'
IPD_WORKFLOW_ID = '8498276c-1f83-4057-bfd5-f2d427f910c5'

# Months config: (label, year, month)
MONTHS = [
    ('November', 2025, 11),
    ('December', 2025, 12),
    ('January', 2026, 1),
    ('February', 2026, 2),
    ('March', 2026, 3),
]

# Colors for connectivity cells (based on value ranges)
CONNECTIVITY_COLORS = {
    'green': '70AD47',
    'yellow': 'FFC000',
    'orange': 'ED7D31',
    'red': 'FF0000',
}

# Theme colors
HEADER_BG = '1A7A6D'
HEADER_FONT_COLOR = 'FFFFFF'
ROW_BG_LIGHT = 'E2F0D9'
ROW_BG_WHITE = 'FFFFFF'
TOTAL_BG = '70AD47'
TOTAL_FONT = 'FFFFFF'
ADMISSIONS_BG = '92D050'
ADMISSIONS_HEADER_BG = '548235'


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


def get_month_range(year, month):
    last_day = calendar.monthrange(year, month)[1]
    start = f'{year}-{month:02d}-01'
    end = f'{year}-{month:02d}-{last_day:02d}'
    return start, end


def fetch_metrics(conn):
    cur = conn.cursor()
    results = {}

    for label, year, month in MONTHS:
        start, end = get_month_range(year, month)

        # Total Call Attempts: count of unique call IDs per day, summed across the month
        # Each row in call_history is a call attempt; we count unique id per day then sum
        cur.execute("""
            SELECT COALESCE(SUM(daily_count), 0)
            FROM (
                SELECT (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
                       COUNT(DISTINCT ch.id) AS daily_count
                FROM call_history ch
                WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
                GROUP BY (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ) sub
        """, (start, end))
        total_attempts = cur.fetchone()[0]

        # Connected Calls: same logic but only where call_status is 'connected' (case-insensitive)
        cur.execute("""
            SELECT COALESCE(SUM(daily_count), 0)
            FROM (
                SELECT (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
                       COUNT(DISTINCT ch.id) AS daily_count
                FROM call_history ch
                WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
                  AND LOWER(ch.call_status) = 'connected'
                GROUP BY (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ) sub
        """, (start, end))
        connected_calls = cur.fetchone()[0]

        # Connectivity %
        connectivity = round((connected_calls / total_attempts * 100), 0) if total_attempts > 0 else 0

        # Unique Patients Outreached (unique patient_id in the entire month)
        cur.execute("""
            SELECT COUNT(DISTINCT patient_id)
            FROM call_history ch
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
        """, (start, end))
        unique_patients = cur.fetchone()[0]

        # Patients Educated (Connected) - unique patients with connected status
        cur.execute("""
            SELECT COUNT(DISTINCT patient_id)
            FROM call_history ch
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
              AND LOWER(ch.call_status) = 'connected'
        """, (start, end))
        patients_educated = cur.fetchone()[0]

        # OPD Appointments (booking with OPD workflow + non-ip_admission tasks from IPD workflow)
        cur.execute("""
            SELECT COUNT(DISTINCT patient_id) FROM (
                SELECT patient_id
                FROM call_history ch
                WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
                  AND ch.workflow_id = %s
                  AND ch.call_reason = 'booking'
                UNION
                SELECT ch.patient_id
                FROM call_history ch
                JOIN LATERAL jsonb_array_elements_text(ch.meta_data->'selected_actions') AS sa(action_id) ON true
                JOIN visits_actions va ON va.id = sa.action_id::uuid
                WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
                  AND ch.workflow_id = %s
                  AND va.action_type != 'ip_admission'
                  AND va.workflow_status = 'booking'
            ) combined
        """, (start, end, OPD_WORKFLOW_ID, start, end, IPD_WORKFLOW_ID))
        opd_appointments = cur.fetchone()[0]

        # OPD Visits (visited with OPD workflow + non-ip_admission tasks from IPD workflow)
        cur.execute("""
            SELECT COUNT(DISTINCT patient_id) FROM (
                SELECT patient_id
                FROM call_history ch
                WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
                  AND ch.workflow_id = %s
                  AND ch.call_reason = 'visited'
                UNION
                SELECT ch.patient_id
                FROM call_history ch
                JOIN LATERAL jsonb_array_elements_text(ch.meta_data->'selected_actions') AS sa(action_id) ON true
                JOIN visits_actions va ON va.id = sa.action_id::uuid
                WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
                  AND ch.workflow_id = %s
                  AND va.action_type != 'ip_admission'
                  AND va.workflow_status = 'visited'
            ) combined
        """, (start, end, OPD_WORKFLOW_ID, start, end, IPD_WORKFLOW_ID))
        opd_visits = cur.fetchone()[0]

        # IPD Appointments (booking): join call_history -> meta_data.selected_actions -> visits_actions
        # where action_type='ip_admission' and workflow_status='booking'
        cur.execute("""
            SELECT COUNT(DISTINCT ch.patient_id)
            FROM call_history ch
            JOIN LATERAL jsonb_array_elements_text(ch.meta_data->'selected_actions') AS sa(action_id) ON true
            JOIN visits_actions va ON va.id = sa.action_id::uuid
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
              AND ch.workflow_id = %s
              AND va.action_type = 'ip_admission'
              AND va.workflow_status = 'booking'
        """, (start, end, IPD_WORKFLOW_ID))
        ipd_appointments = cur.fetchone()[0]

        # IPD Visits: same join but workflow_status='visited'
        cur.execute("""
            SELECT COUNT(DISTINCT ch.patient_id)
            FROM call_history ch
            JOIN LATERAL jsonb_array_elements_text(ch.meta_data->'selected_actions') AS sa(action_id) ON true
            JOIN visits_actions va ON va.id = sa.action_id::uuid
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
              AND ch.workflow_id = %s
              AND va.action_type = 'ip_admission'
              AND va.workflow_status = 'visited'
        """, (start, end, IPD_WORKFLOW_ID))
        ipd_visits = cur.fetchone()[0]

        # Care Impact Rate = opd_appointments / patients_educated (connected) * 100
        care_impact = round((opd_appointments / patients_educated * 100), 0) if patients_educated > 0 else 0

        # Admissions Booked = IPD bookings
        admissions_booked = ipd_appointments

        # Admissions Done = IPD visits
        admissions = ipd_visits

        results[label] = {
            'total_attempts': total_attempts,
            'connected_calls': connected_calls,
            'connectivity': connectivity,
            'unique_patients': unique_patients,
            'patients_educated': patients_educated,
            'opd_appointments': opd_appointments,
            'opd_visits': opd_visits,
            'care_impact': care_impact,
            'admissions_booked': admissions_booked,
            'admissions': admissions,
        }

    # Cross-month unique patients for Total column (not sum of monthly)
    all_start = get_month_range(MONTHS[0][1], MONTHS[0][2])[0]
    all_end = get_month_range(MONTHS[-1][1], MONTHS[-1][2])[1]

    cur.execute("""
        SELECT COUNT(DISTINCT patient_id)
        FROM call_history ch
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
    """, (all_start, all_end))
    results['_total_unique_patients'] = cur.fetchone()[0]

    cur.execute("""
        SELECT COUNT(DISTINCT patient_id)
        FROM call_history ch
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND LOWER(ch.call_status) = 'connected'
    """, (all_start, all_end))
    results['_total_patients_educated'] = cur.fetchone()[0]

    cur.close()
    return results


def get_connectivity_color(value):
    if value >= 35:
        return CONNECTIVITY_COLORS['green']
    elif value >= 30:
        return CONNECTIVITY_COLORS['yellow']
    elif value >= 25:
        return CONNECTIVITY_COLORS['orange']
    else:
        return CONNECTIVITY_COLORS['red']


def create_excel(results):
    wb = Workbook()
    ws = wb.active
    ws.title = "Monthly Metrics"

    # Column widths
    ws.column_dimensions['A'].width = 32
    for i, _ in enumerate(MONTHS):
        col = get_column_letter(i + 2)
        ws.column_dimensions[col].width = 15
    ws.column_dimensions[get_column_letter(len(MONTHS) + 2)].width = 15  # Total column

    thin_border = Border(
        left=Side(style='thin', color='AAAAAA'),
        right=Side(style='thin', color='AAAAAA'),
        top=Side(style='thin', color='AAAAAA'),
        bottom=Side(style='thin', color='AAAAAA'),
    )

    header_font = Font(name='Calibri', bold=True, size=13, color=HEADER_FONT_COLOR)
    header_fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type='solid')
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')

    # Row 1: Header
    row = 1
    headers = ['Months'] + [m[0] for m in MONTHS] + ['Total']
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border
    ws.row_dimensions[row].height = 35

    # Metric rows
    metrics = [
        ('Total Call Attempts', 'total_attempts', False),
        ('Connected Calls', 'connected_calls', False),
        ('Connectivity', 'connectivity', True),
        ('Unique Patients Outreached', 'unique_patients', False),
        ('Patients Educated (Connected)', 'patients_educated', False),
        ('OPD Appointments', 'opd_appointments', False),
        ('OPD Visits', 'opd_visits', False),
        ('Care Impact Rate', 'care_impact', True),
        ('Admissions Booked', 'admissions_booked', False),
        ('Admissions Done', 'admissions', False),
    ]

    for m_idx, (metric_label, metric_key, is_pct) in enumerate(metrics):
        row = m_idx + 2
        ws.row_dimensions[row].height = 30

        is_last = metric_key in ('admissions_booked', 'admissions')

        # Metric name cell
        cell = ws.cell(row=row, column=1, value=metric_label)
        cell.alignment = left_align
        cell.border = thin_border
        if is_last:
            cell.font = Font(name='Calibri', bold=True, size=12, color='FFFFFF')
            cell.fill = PatternFill(start_color=ADMISSIONS_HEADER_BG, end_color=ADMISSIONS_HEADER_BG, fill_type='solid')
        else:
            cell.font = Font(name='Calibri', size=12)
            bg = ROW_BG_WHITE if m_idx % 2 == 0 else ROW_BG_LIGHT
            cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')

        # Month values
        total_val = 0
        month_values = []
        for i, (label, _, _) in enumerate(MONTHS):
            val = results[label][metric_key]
            month_values.append(val)
            if not is_pct:
                total_val += val

        # Total column value
        if metric_key == 'unique_patients':
            total_val = results['_total_unique_patients']
        elif metric_key == 'patients_educated':
            total_val = results['_total_patients_educated']
        elif is_pct and metric_key == 'connectivity':
            total_attempts_sum = sum(results[m[0]]['total_attempts'] for m in MONTHS)
            total_connected_sum = sum(results[m[0]]['connected_calls'] for m in MONTHS)
            total_val = round(total_connected_sum / total_attempts_sum * 100) if total_attempts_sum > 0 else 0
        elif is_pct and metric_key == 'care_impact':
            total_opd_appts = sum(results[m[0]]['opd_appointments'] for m in MONTHS)
            total_educated = results['_total_patients_educated']
            total_val = round(total_opd_appts / total_educated * 100) if total_educated > 0 else 0

        for i, val in enumerate(month_values):
            col_idx = i + 2
            display = f"{int(val)}%" if is_pct else int(val)
            cell = ws.cell(row=row, column=col_idx, value=display)
            cell.alignment = center_align
            cell.border = thin_border
            cell.font = Font(name='Calibri', size=12, bold=is_last)

            if is_last:
                cell.fill = PatternFill(start_color=ADMISSIONS_BG, end_color=ADMISSIONS_BG, fill_type='solid')
            elif metric_key == 'connectivity':
                color = get_connectivity_color(val)
                cell.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
            elif metric_key == 'care_impact':
                # Color based on value
                if val >= 30:
                    color = CONNECTIVITY_COLORS['green']
                elif val >= 20:
                    color = CONNECTIVITY_COLORS['yellow']
                elif val >= 15:
                    color = CONNECTIVITY_COLORS['orange']
                else:
                    color = CONNECTIVITY_COLORS['red']
                cell.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
            else:
                bg = ROW_BG_WHITE if m_idx % 2 == 0 else ROW_BG_LIGHT
                cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')

        # Total column
        total_col = len(MONTHS) + 2
        display_total = f"{int(total_val)}%" if is_pct else int(total_val)
        cell = ws.cell(row=row, column=total_col, value=display_total)
        cell.alignment = center_align
        cell.border = thin_border
        cell.font = Font(name='Calibri', bold=True, size=13, color=TOTAL_FONT if not is_last else 'FFFFFF')
        if is_last:
            cell.fill = PatternFill(start_color=ADMISSIONS_BG, end_color=ADMISSIONS_BG, fill_type='solid')
        else:
            cell.fill = PatternFill(start_color=TOTAL_BG, end_color=TOTAL_BG, fill_type='solid')

    # Save
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f'Monthly_Metrics_Report_{timestamp}.xlsx'
    wb.save(filename)
    print(f"Report saved: {filename}")
    return filename


def main():
    print("Connecting to database...")
    conn = get_db_connection()
    print("Fetching metrics...")
    results = fetch_metrics(conn)
    conn.close()

    print("\nMetrics Summary:")
    for label, _, _ in MONTHS:
        m = results[label]
        print(f"\n{label}:")
        print(f"  Total Call Attempts: {m['total_attempts']}")
        print(f"  Connected Calls: {m['connected_calls']}")
        print(f"  Connectivity: {m['connectivity']}%")
        print(f"  Unique Patients: {m['unique_patients']}")
        print(f"  Patients Educated: {m['patients_educated']}")
        print(f"  OPD Appointments: {m['opd_appointments']}")
        print(f"  OPD Visits: {m['opd_visits']}")
        print(f"  Care Impact Rate: {m['care_impact']}%")
        print(f"  Admissions: {m['admissions']}")

    create_excel(results)


if __name__ == '__main__':
    main()
