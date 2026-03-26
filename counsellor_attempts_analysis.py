"""
Counsellor Attempts Analysis Script
- Daily counsellor-wise attempt count
- Week-on-week average attempts
"""

import os
import psycopg2
import pandas as pd
from datetime import datetime, timedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

load_dotenv()

# Color scheme
COLORS = {
    'header_blue': '1F4E78',
    'dark_blue': '1F4E78',
    'light_blue': 'D6E4F5',
    'light_blue_2': 'D6E4F5',
    'light_orange': 'FFE4CC',
    'peach': 'FFE4CC',
    'green': '70AD47',
    'light_green': 'C6E0B4',
    'teal': '4472C4',
    'red': 'C00000',
    'orange': 'FFC000',
    'white': 'FFFFFF',
    'black': '000000',
    'gray': 'D9D9D9'
}

L2_USER_IDS = {
    '5oyms7zoVub9ItIp24O02Br3KLk2',
    'DiO4ADDVHQNMvk6J7qBsMbte9293',
    'jvx0QCUiE2PEdBCrgspc8ofhim83',
    't9PhlPUuLlP2MlVO0PbH7hKNCQq1',
}

def get_db_connection():
    return psycopg2.connect(
        host=os.getenv('DB_HOST'),
        database=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'),
        password=os.getenv('DB_PASSWORD'),
        port=os.getenv('DB_PORT', 5432)
    )

def validate_date(date_str):
    try:
        return datetime.strptime(date_str, '%d-%m-%Y')
    except ValueError:
        return None

def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False, align_h='left', align_v='center', border=True):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    if border:
        cell.border = Border(
            left=Side(style='thin', color='000000'),
            right=Side(style='thin', color='000000'),
            top=Side(style='thin', color='000000'),
            bottom=Side(style='thin', color='000000')
        )

def set_column_width(ws, column, width):
    ws.column_dimensions[get_column_letter(column)].width = width

def fetch_counsellor_daily_attempts(start_date, end_date):
    """
    Fetch daily counsellor-wise attempt counts.
    Align with daily_analytics engagement logic by de-duplicating to the
    latest call per counsellor-patient-day inside the selected IST date range.
    """
    query = """
    WITH latest_calls AS (
        SELECT
            ch.id AS call_history_id,
            ch.patient_id,
            ch.created_by_id,
            (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
            ROW_NUMBER() OVER (
                PARTITION BY ch.created_by_id, ch.patient_id, (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
                ORDER BY ch.id DESC
            ) AS rn
        FROM public.call_history ch
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
    )
    SELECT
        lc.call_date,
        COALESCE(NULLIF(TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))), ''), 'Unknown') AS counsellor_name,
        COUNT(*) AS attempt_count
    FROM latest_calls lc
    LEFT JOIN public.users u
        ON u.id = lc.created_by_id
    WHERE lc.rn = 1
    GROUP BY lc.call_date, counsellor_name
    ORDER BY lc.call_date, counsellor_name
    """
    conn = get_db_connection()
    df = pd.read_sql(query, conn, params=(start_date, end_date))
    conn.close()
    return df

def fetch_agent_action_breakdown(start_date, end_date):
    """
    Fetch call history records with selected action ids mapped to visits_actions.
    Source of truth:
    - call_history for attempts / outreach / connection
    - call_history.meta_data.selected_actions -> visits_actions.id for action_type mapping
    """
    query = """
    SELECT
        ch.id AS call_history_id,
        ch.patient_id,
        ch.created_by_id,
        COALESCE(NULLIF(TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))), ''), 'Unknown') AS counsellor_name,
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
        LOWER(COALESCE(ch.call_status, '')) AS call_status,
        LOWER(COALESCE(ch.call_reason, '')) AS call_reason,
        sa.action_id AS selected_action_id,
        va.action_type
    FROM public.call_history ch
    LEFT JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa
        ON ch.meta_data ? 'selected_actions'
    LEFT JOIN public.visits_actions va
        ON va.id::text = sa.action_id
    LEFT JOIN public.users u
        ON u.id = ch.created_by_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
    ORDER BY counsellor_name, ch.patient_id, ch.id, sa.action_id
    """
    conn = get_db_connection()
    df = pd.read_sql(query, conn, params=(start_date, end_date))
    conn.close()
    return df

def _safe_pct(numerator, denominator):
    return int(((numerator / denominator) * 100) + 0.5) if denominator else 0

def _normalize_action_name_for_arf(action_name):
    v = str(action_name or "").strip().lower().replace("-", "_").replace(" ", "_")
    mapping = {
        "radiology_test": "Radiology_Test",
        "radiology": "Radiology_Test",
        "lab_test": "Lab_Test",
        "lab_tests": "Lab_Test",
        "lab": "Lab_Test",
    }
    return mapping.get(v, str(action_name or "").strip().title())

def build_agent_metrics(agent_actions_df):
    """
    Build agent-wise summary and action-wise performance using daily_analytics rules:
    - latest call per patient/day decides connected vs not connected
    - priority resolve for call_reason: visited > booking > follow_up > not_interested > others
    """
    if agent_actions_df.empty:
        return pd.DataFrame(), pd.DataFrame(), {'total_attempts': 0, 'mapped_action_rows': 0}

    df = agent_actions_df.copy()
    df['call_date'] = pd.to_datetime(df['call_date'])

    # Remove action-expansion duplicates for call-level metrics.
    call_level = df.sort_values(['call_history_id']).drop_duplicates(subset=['call_history_id'], keep='first')

    summary_rows = []
    action_rows = []
    priority_map = {'visited': 1, 'booking': 2, 'follow_up': 3, 'not_interested': 4}

    for agent, agent_calls in call_level.groupby('counsellor_name', dropna=False):
        latest = (
            agent_calls.sort_values(['patient_id', 'call_date', 'call_history_id'], ascending=[True, True, False])
                     .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
        )
        outreach = int(latest['patient_id'].nunique())
        connected = int(latest[latest['call_status'] == 'connected']['patient_id'].nunique())
        not_connected = max(0, outreach - connected)

        summary_rows.append({
            'counsellor_name': agent if pd.notna(agent) else 'Unknown',
            'attempts': outreach,
            'connected': connected,
            'connected_pct': _safe_pct(connected, outreach),
            'not_connected': not_connected,
            'not_connected_pct': _safe_pct(not_connected, outreach)
        })

    # Action-wise metrics are derived from mapped rows only.
    action_df = df[df['action_type'].notna()].copy()
    if not action_df.empty:
        action_df['priority'] = action_df['call_reason'].map(priority_map).fillna(99)
        action_df['action_name'] = action_df['action_type'].apply(_normalize_action_name_for_arf)

        for (agent, action), grp in action_df.groupby(['counsellor_name', 'action_name'], dropna=False):
            priority_df = (
                grp.sort_values(['patient_id', 'call_date', 'priority', 'call_history_id'], ascending=[True, True, True, False])
                   .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
            )
            latest_action = (
                grp.sort_values(['patient_id', 'call_date', 'call_history_id'], ascending=[True, True, False])
                   .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
            )

            outreach = int(priority_df['patient_id'].nunique())
            connected = int(latest_action[latest_action['call_status'] == 'connected']['patient_id'].nunique())
            not_connected = max(0, outreach - connected)
            completed = int(priority_df[priority_df['call_reason'] == 'visited']['patient_id'].nunique())
            bookings = int(priority_df[priority_df['call_reason'] == 'booking']['patient_id'].nunique())
            follow_up = int(priority_df[priority_df['call_reason'] == 'follow_up']['patient_id'].nunique())
            not_interested = int(priority_df[priority_df['call_reason'] == 'not_interested']['patient_id'].nunique())

            action_rows.append({
                'counsellor_name': agent if pd.notna(agent) else 'Unknown',
                'action_name': action,
                'outreach': outreach,
                'connected': connected,
                'connected_pct': _safe_pct(connected, outreach),
                'not_connected': not_connected,
                'not_connected_pct': _safe_pct(not_connected, outreach),
                'completed': completed,
                'bookings': bookings,
                'follow_up': follow_up,
                'not_interested': not_interested,
                'care_impact_rate': _safe_pct(completed + bookings, connected)
            })

    summary_df = pd.DataFrame(summary_rows).sort_values(['attempts', 'counsellor_name'], ascending=[False, True]).reset_index(drop=True)
    action_metrics_df = pd.DataFrame(action_rows)
    if not action_metrics_df.empty:
        action_metrics_df = action_metrics_df.sort_values(['counsellor_name', 'outreach'], ascending=[True, False]).reset_index(drop=True)

    validation = {
        'total_attempts': int(call_level.sort_values(['counsellor_name', 'patient_id', 'call_date', 'call_history_id'], ascending=[True, True, True, False])
                                    .drop_duplicates(subset=['counsellor_name', 'patient_id', 'call_date'], keep='first')
                                    .shape[0]),
        'mapped_action_rows': int(action_df.shape[0])
    }

    return summary_df, action_metrics_df, validation

def build_level_arf_metrics(agent_actions_df):
    action_order = ['Radiology_Test', 'Lab_Test']
    empty_action_metrics = {
        action: {
            'outreach': 0,
            'connected': 0,
            'connected_pct': 0,
            'not_connected': 0,
            'not_connected_pct': 0,
            'completed': 0,
            'bookings': 0,
            'care_impact_rate': 0,
            'follow_up': 0,
            'not_interested': 0,
        }
        for action in action_order
    }
    if agent_actions_df.empty:
        return {
            'outreach': 0,
            'connected': 0,
            'connected_pct': 0,
            'not_connected': 0,
            'not_connected_pct': 0,
            'actions': empty_action_metrics,
        }

    df = agent_actions_df.copy()
    df['call_date'] = pd.to_datetime(df['call_date'])
    call_level = df.sort_values(['call_history_id']).drop_duplicates(subset=['call_history_id'], keep='first')
    latest = (
        call_level.sort_values(['patient_id', 'call_date', 'call_history_id'], ascending=[True, True, False])
        .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
    )
    outreach = int(latest['patient_id'].nunique())
    connected = int(latest[latest['call_status'] == 'connected']['patient_id'].nunique())
    not_connected = max(0, outreach - connected)

    action_df = df[df['action_type'].notna()].copy()
    priority_map = {'visited': 1, 'booking': 2, 'follow_up': 3, 'not_interested': 4}
    action_metrics = empty_action_metrics.copy()
    if not action_df.empty:
        action_df['priority'] = action_df['call_reason'].map(priority_map).fillna(99)
        action_df['action_name'] = action_df['action_type'].apply(_normalize_action_name_for_arf)

        for action in action_order:
            grp = action_df[action_df['action_name'] == action].copy()
            if grp.empty:
                continue
            priority_df = (
                grp.sort_values(['patient_id', 'call_date', 'priority', 'call_history_id'], ascending=[True, True, True, False])
                .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
            )
            latest_action = (
                grp.sort_values(['patient_id', 'call_date', 'call_history_id'], ascending=[True, True, False])
                .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
            )
            a_outreach = int(priority_df['patient_id'].nunique())
            a_connected = int(latest_action[latest_action['call_status'] == 'connected']['patient_id'].nunique())
            a_not_connected = max(0, a_outreach - a_connected)
            completed = int(priority_df[priority_df['call_reason'] == 'visited']['patient_id'].nunique())
            bookings = int(priority_df[priority_df['call_reason'] == 'booking']['patient_id'].nunique())
            follow_up = int(priority_df[priority_df['call_reason'] == 'follow_up']['patient_id'].nunique())
            not_interested = int(priority_df[priority_df['call_reason'] == 'not_interested']['patient_id'].nunique())
            action_metrics[action] = {
                'outreach': a_outreach,
                'connected': a_connected,
                'connected_pct': _safe_pct(a_connected, a_outreach),
                'not_connected': a_not_connected,
                'not_connected_pct': _safe_pct(a_not_connected, a_outreach),
                'completed': completed,
                'bookings': bookings,
                'care_impact_rate': _safe_pct(completed + bookings, a_connected),
                'follow_up': follow_up,
                'not_interested': not_interested,
            }

    return {
        'outreach': outreach,
        'connected': connected,
        'connected_pct': _safe_pct(connected, outreach),
        'not_connected': not_connected,
        'not_connected_pct': _safe_pct(not_connected, outreach),
        'actions': action_metrics,
    }


def create_agent_arf_engagement_sheet(wb, level_metrics, level_label, end_date):
    ws = wb.create_sheet(f'Agent_ARF_Engagement_{level_label}')
    action_order = ['Radiology_Test', 'Lab_Test']

    ws.merge_cells('A1:D1')
    ws['A1'] = f"Patient Engagement Performance ({end_date.strftime('%d %b')}) - {level_label}"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    top_rows = [
        (2, 'Unique Patient Outreach', level_metrics['outreach'], None),
        (3, 'Total Patient Educated (Connected)', f"{level_metrics['connected']} ({level_metrics['connected_pct']}%)", COLORS['light_blue_2']),
        (4, 'Not Connected', f"{level_metrics['not_connected']} ({level_metrics['not_connected_pct']}%)", COLORS['peach']),
    ]
    for row, label, value, color in top_rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=3, value=value)
        apply_cell_style(ws.cell(row=row, column=1), bg_color=color, bold=True, align_h='center')
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color)
        apply_cell_style(ws.cell(row=row, column=3), bg_color=color, bold=True, align_h='center')
        apply_cell_style(ws.cell(row=row, column=4), bg_color=color)

    ws.merge_cells('A5:B5')
    ws['A5'] = 'Action Type'
    apply_cell_style(ws['A5'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    apply_cell_style(ws['B5'], bg_color=COLORS['dark_blue'])
    for col, action in enumerate(action_order, start=3):
        ws.cell(row=5, column=col, value=action)
        apply_cell_style(ws.cell(row=5, column=col), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    section_rows = [
        (6, 'Unique Patients Outreached', 'outreach', None, False),
        (7, 'Unique Patients Educated (Connected)', 'connected', COLORS['light_blue_2'], True),
        (8, 'Not Connected', 'not_connected', COLORS['peach'], True),
    ]
    for row, label, key, color, with_pct in section_rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value=label)
        apply_cell_style(ws.cell(row=row, column=1), bg_color=color, bold=False, align_h='center')
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color)
        for col, action in enumerate(action_order, start=3):
            metric = level_metrics['actions'][action]
            value = metric[key]
            display = f"{value} ({metric['connected_pct' if key == 'connected' else 'not_connected_pct']}%)" if with_pct else value
            ws.cell(row=row, column=col, value=display)
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, bold=False, align_h='center')

    connected_rows = [
        (9, 'Completed', 'completed', COLORS['light_green'], COLORS['black'], False),
        (10, 'Bookings', 'bookings', COLORS['light_green'], COLORS['black'], False),
        (11, 'Care Impact\nRate', 'care_impact_rate', COLORS['green'], COLORS['white'], True),
        (12, 'Follow Up', 'follow_up', COLORS['light_blue'], COLORS['black'], False),
        (13, 'Not Interested', 'not_interested', COLORS['red'], COLORS['white'], False),
    ]
    for row, label, key, color, font_color, is_pct in connected_rows:
        ws.cell(row=row, column=2, value=label)
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color, font_color=font_color, bold=True, align_h='center')
        for col, action in enumerate(action_order, start=3):
            value = level_metrics['actions'][action][key]
            ws.cell(row=row, column=col, value=f'{value}%' if is_pct else value)
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, font_color=font_color, bold=is_pct, align_h='center')

    ws.merge_cells(start_row=9, start_column=1, end_row=13, end_column=1)
    ws.cell(row=9, column=1, value='Connected\nOpportunities')
    apply_cell_style(ws.cell(row=9, column=1), bold=True, align_h='center', align_v='center')

    for col, width in {'A': 22, 'B': 28, 'C': 18, 'D': 18}.items():
        ws.column_dimensions[col].width = width

def calculate_week_on_week_avg(df):
    """
    Calculate week-on-week average attempts per counsellor
    Starting from Dec 12, 2025 as anchor date
    """
    df['call_date'] = pd.to_datetime(df['call_date'])
    
    # Define the anchor date: Dec 12, 2025
    anchor_date = pd.Timestamp('2025-12-12')
    
    # Calculate days since anchor
    df['days_since_anchor'] = (df['call_date'] - anchor_date).dt.days
    
    # Calculate week number (0-indexed) - each week is 7 days starting from Dec 12
    df['week_num'] = (df['days_since_anchor'] // 7)
    
    # Calculate week start and end dates
    df['week_start'] = anchor_date + pd.to_timedelta(df['week_num'] * 7, unit='d')
    df['week_end'] = df['week_start'] + pd.Timedelta(days=6)
    
    # Format week label
    df['week_label'] = df['week_start'].dt.strftime('%b %d') + ' - ' + df['week_end'].dt.strftime('%b %d')
    
    # Calculate weekly totals per counsellor
    weekly_counsellor = df.groupby(['week_start', 'week_label', 'counsellor_name'])['attempt_count'].sum().reset_index()
    
    # Calculate average attempts per day per counsellor per week
    weekly_counsellor['avg_attempts_per_day'] = weekly_counsellor['attempt_count'] / 7
    
    # Calculate overall weekly average (all counsellors combined)
    weekly_total = df.groupby(['week_start', 'week_label'])['attempt_count'].sum().reset_index()
    
    # Count unique counsellors per week
    counsellors_per_week = df.groupby(['week_start', 'week_label'])['counsellor_name'].nunique().reset_index()
    counsellors_per_week.columns = ['week_start', 'week_label', 'counsellor_count']
    
    # Merge and calculate average
    weekly_total = weekly_total.merge(counsellors_per_week, on=['week_start', 'week_label'])
    weekly_total['avg_attempts_per_day'] = weekly_total['attempt_count'] / 7
    
    return weekly_counsellor, weekly_total

def create_daily_attempts_sheet(wb, df):
    """
    Sheet 1: Daily Counsellor-wise Attempts
    """
    ws = wb.create_sheet("Daily_Counsellor_Attempts")
    
    # Title
    ws.merge_cells('A1:C1')
    ws['A1'] = "Daily Counsellor-wise Attempt Count"
    apply_cell_style(ws['A1'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[1].height = 25
    
    # Headers
    ws['A2'] = 'Date'
    ws['B2'] = 'Counsellor Name'
    ws['C2'] = 'Attempt Count'
    for col in ['A', 'B', 'C']:
        apply_cell_style(ws[f'{col}2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    
    # Data
    row = 3
    current_date = None
    for _, record in df.iterrows():
        date_val = record['call_date']
        counsellor = record['counsellor_name'] if record['counsellor_name'] else 'Unknown'
        count = int(record['attempt_count'])
        
        # Format date
        if isinstance(date_val, str):
            date_obj = pd.to_datetime(date_val)
        else:
            date_obj = date_val
        date_str = date_obj.strftime('%d %b %Y')
        
        # Add date in first column (merge cells for same date)
        if current_date != date_str:
            ws[f'A{row}'] = date_str
            apply_cell_style(ws[f'A{row}'], COLORS['light_blue'], align_h='center', bold=True)
            current_date = date_str
        else:
            ws[f'A{row}'] = ''
            apply_cell_style(ws[f'A{row}'], COLORS['light_blue'])
        
        ws[f'B{row}'] = counsellor
        ws[f'C{row}'] = count
        
        apply_cell_style(ws[f'B{row}'], align_h='left')
        apply_cell_style(ws[f'C{row}'], COLORS['teal'], COLORS['white'], bold=True, align_h='center')
        row += 1
    
    set_column_width(ws, 1, 18)
    set_column_width(ws, 2, 25)
    set_column_width(ws, 3, 18)

def create_weekly_avg_sheet(wb, weekly_counsellor_df, weekly_total_df):
    """
    Sheet 2: Week-on-Week Average Attempts - Counsellor-wise (Pivot Format)
    """
    ws = wb.create_sheet("Counsellor_Weekly_Breakdown")
    
    # Pivot the data: weeks as rows, counsellors as columns
    pivot_df = weekly_counsellor_df.pivot(
        index=['week_start', 'week_label'], 
        columns='counsellor_name', 
        values='avg_attempts_per_day'
    ).reset_index()
    
    # Sort by week_start
    pivot_df = pivot_df.sort_values('week_start')
    
    # Get counsellor names (columns)
    counsellor_columns = [col for col in pivot_df.columns if col not in ['week_start', 'week_label']]
    
    # Title
    num_cols = len(counsellor_columns) + 1
    ws.merge_cells(f'A1:{get_column_letter(num_cols)}1')
    ws['A1'] = "Counsellor-wise Weekly Average Attempts per Day"
    apply_cell_style(ws['A1'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[1].height = 25
    
    # Headers
    ws['A2'] = 'Week Period'
    for idx, counsellor in enumerate(counsellor_columns, start=2):
        col_letter = get_column_letter(idx)
        ws[f'{col_letter}2'] = counsellor if counsellor else 'Unknown'
        apply_cell_style(ws[f'{col_letter}2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    apply_cell_style(ws['A2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='left')
    
    # Data
    row = 3
    for _, record in pivot_df.iterrows():
        week_label = record['week_label']
        ws[f'A{row}'] = week_label
        apply_cell_style(ws[f'A{row}'], align_h='left', bold=True)
        
        for idx, counsellor in enumerate(counsellor_columns, start=2):
            col_letter = get_column_letter(idx)
            value = record[counsellor]
            if pd.notna(value):
                ws[f'{col_letter}{row}'] = int(round(value))
                apply_cell_style(ws[f'{col_letter}{row}'], COLORS['light_blue'], align_h='center')
            else:
                ws[f'{col_letter}{row}'] = '-'
                apply_cell_style(ws[f'{col_letter}{row}'], align_h='center')
        row += 1
    
    # Set column widths
    set_column_width(ws, 1, 25)
    for idx in range(2, num_cols + 1):
        set_column_width(ws, idx, 18)

def create_weekly_summary_sheet(wb, weekly_total_df):
    """
    Sheet 3: Weekly Summary (All Counsellors Combined) - Simplified Format
    """
    ws = wb.create_sheet("Weekly_Summary")
    
    # Title
    ws.merge_cells('A1:B1')
    overall_avg = weekly_total_df['avg_attempts_per_day'].mean()
    ws['A1'] = f"Week-on-week average attempts / day trend (avg {int(overall_avg)} attempts/day)"
    apply_cell_style(ws['A1'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[1].height = 25
    
    # Headers
    ws['A2'] = 'Row Labels'
    ws['B2'] = 'Attempts / Day'
    for col in ['A', 'B']:
        apply_cell_style(ws[f'{col}2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='left')
    
    # Data
    row = 3
    for _, record in weekly_total_df.iterrows():
        week_label = record['week_label']
        avg_attempts = int(round(record['avg_attempts_per_day']))
        
        ws[f'A{row}'] = week_label
        ws[f'B{row}'] = avg_attempts
        
        apply_cell_style(ws[f'A{row}'], align_h='left')
        apply_cell_style(ws[f'B{row}'], COLORS['teal'], COLORS['white'], bold=True, align_h='center')
        row += 1
    
    set_column_width(ws, 1, 25)
    set_column_width(ws, 2, 18)

def create_counsellor_summary_sheet(wb, df):
    """
    Sheet 4: Counsellor Summary (Total attempts per counsellor)
    """
    ws = wb.create_sheet("Counsellor_Summary")
    
    # Calculate total attempts per counsellor
    counsellor_totals = df.groupby('counsellor_name')['attempt_count'].sum().reset_index()
    counsellor_totals = counsellor_totals.sort_values('attempt_count', ascending=False)
    
    # Title
    ws.merge_cells('A1:D1')
    total_attempts = counsellor_totals['attempt_count'].sum()
    ws['A1'] = f"Counsellor-wise Total Attempts (Total: {total_attempts})"
    apply_cell_style(ws['A1'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[1].height = 25
    
    # Headers
    ws['A2'] = 'Counsellor Name'
    ws['B2'] = 'Total Attempts'
    ws['C2'] = 'Distribution %'
    ws['D2'] = 'Visual'
    for col in ['A', 'B', 'C', 'D']:
        apply_cell_style(ws[f'{col}2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')
    
    # Data
    row = 3
    for _, record in counsellor_totals.iterrows():
        counsellor = record['counsellor_name'] if record['counsellor_name'] else 'Unknown'
        count = int(record['attempt_count'])
        distribution = (count / total_attempts * 100) if total_attempts > 0 else 0
        
        ws[f'A{row}'] = counsellor
        ws[f'B{row}'] = count
        ws[f'C{row}'] = f"{distribution:.1f}%"
        ws[f'D{row}'] = '#' * min(int(count / 10), 50)
        
        apply_cell_style(ws[f'A{row}'], align_h='left', bold=True)
        apply_cell_style(ws[f'B{row}'], COLORS['teal'], COLORS['white'], bold=True, align_h='center')
        apply_cell_style(ws[f'C{row}'], align_h='center')
        apply_cell_style(ws[f'D{row}'], COLORS['teal'], COLORS['white'], align_h='left')
        row += 1
    
    # Total row
    ws[f'A{row}'] = 'TOTAL'
    ws[f'B{row}'] = total_attempts
    ws[f'C{row}'] = '100.0%'
    ws[f'D{row}'] = ''
    for col in ['A', 'B', 'C', 'D']:
        apply_cell_style(ws[f'{col}{row}'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center' if col != 'A' else 'left')
    
    set_column_width(ws, 1, 25)
    set_column_width(ws, 2, 18)
    set_column_width(ws, 3, 18)
    set_column_width(ws, 4, 50)

def create_agent_breakdown_sheet(wb, summary_df, action_metrics_df, validation, expected_total_attempts):
    """
    Sheet 5: Agent wise performance from call_history + selected_actions mapping.
    Includes a reconciliation check.
    """
    ws = wb.create_sheet("Agent_Breakdown")

    ws.merge_cells('A1:L1')
    ws['A1'] = "Agent Performance (call_history + selected_actions -> visits_actions)"
    apply_cell_style(ws['A1'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')

    ws['A2'] = 'Validation'
    ws['B2'] = 'Value'
    apply_cell_style(ws['A2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='left')
    apply_cell_style(ws['B2'], COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')

    ws['A3'] = 'Expected Attempts (Daily_Counsellor_Attempts total)'
    ws['B3'] = int(expected_total_attempts)
    ws['A4'] = 'Computed Attempts (Agent summary total)'
    ws['B4'] = int(summary_df['attempts'].sum()) if not summary_df.empty else 0
    ws['A5'] = 'Validation Status'
    is_match = (ws['B3'].value == ws['B4'].value)
    ws['B5'] = 'MATCH' if is_match else 'MISMATCH'
    ws['A6'] = 'Mapped action rows (selected_actions joined to visits_actions)'
    ws['B6'] = int(validation.get('mapped_action_rows', 0))

    for cell in ['A3', 'A4', 'A5', 'A6']:
        apply_cell_style(ws[cell], align_h='left', bold=True)
    for cell in ['B3', 'B4', 'B6']:
        apply_cell_style(ws[cell], align_h='center')
    apply_cell_style(
        ws['B5'],
        COLORS['light_green'] if is_match else COLORS['light_orange'],
        bold=True,
        align_h='center'
    )

    start_row = 8
    summary_headers = ['Counsellor', 'Attempts', 'Connected', 'Connected %', 'Not Connected', 'Not Connected %']
    for idx, h in enumerate(summary_headers, 1):
        ws.cell(row=start_row, column=idx, value=h)
        apply_cell_style(ws.cell(row=start_row, column=idx), COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')

    row = start_row + 1
    for _, r in summary_df.iterrows():
        ws.cell(row=row, column=1, value=r['counsellor_name'])
        ws.cell(row=row, column=2, value=int(r['attempts']))
        ws.cell(row=row, column=3, value=int(r['connected']))
        ws.cell(row=row, column=4, value=f"{int(r['connected_pct'])}%")
        ws.cell(row=row, column=5, value=int(r['not_connected']))
        ws.cell(row=row, column=6, value=f"{int(r['not_connected_pct'])}%")
        for c in range(1, 7):
            apply_cell_style(ws.cell(row=row, column=c), align_h='center' if c != 1 else 'left')
        row += 1

    row += 1
    action_headers = [
        'Counsellor', 'Action', 'Outreach', 'Connected', 'Connected %', 'Not Connected',
        'Not Connected %', 'Completed', 'Bookings', 'Follow Up', 'Not Interested', 'Care Impact Rate'
    ]
    for idx, h in enumerate(action_headers, 1):
        ws.cell(row=row, column=idx, value=h)
        apply_cell_style(ws.cell(row=row, column=idx), COLORS['header_blue'], COLORS['white'], bold=True, align_h='center')

    row += 1
    for _, r in action_metrics_df.iterrows():
        ws.cell(row=row, column=1, value=r['counsellor_name'])
        ws.cell(row=row, column=2, value=r['action_name'])
        ws.cell(row=row, column=3, value=int(r['outreach']))
        ws.cell(row=row, column=4, value=int(r['connected']))
        ws.cell(row=row, column=5, value=f"{int(r['connected_pct'])}%")
        ws.cell(row=row, column=6, value=int(r['not_connected']))
        ws.cell(row=row, column=7, value=f"{int(r['not_connected_pct'])}%")
        ws.cell(row=row, column=8, value=int(r['completed']))
        ws.cell(row=row, column=9, value=int(r['bookings']))
        ws.cell(row=row, column=10, value=int(r['follow_up']))
        ws.cell(row=row, column=11, value=int(r['not_interested']))
        ws.cell(row=row, column=12, value=f"{int(r['care_impact_rate'])}%")
        for c in range(1, 13):
            apply_cell_style(ws.cell(row=row, column=c), align_h='center' if c > 2 else 'left')
        row += 1

    widths = {1: 26, 2: 20, 3: 12, 4: 12, 5: 13, 6: 14, 7: 15, 8: 12, 9: 12, 10: 12, 11: 14, 12: 16}
    for col, width in widths.items():
        set_column_width(ws, col, width)

def main():
    print("\n" + "=" * 100)
    print("COUNSELLOR ATTEMPTS ANALYSIS - DAILY & WEEK-ON-WEEK".center(100))
    print("=" * 100 + "\n")
    
    while True:
        start_date_str = input("Enter START date (DD-MM-YYYY): ").strip()
        start_date = validate_date(start_date_str)
        if start_date:
            break
        print("Invalid date format. Please use DD-MM-YYYY format.\n")
    
    while True:
        end_date_str = input("Enter END date (DD-MM-YYYY): ").strip()
        end_date = validate_date(end_date_str)
        if end_date:
            if end_date >= start_date:
                break
            print("End date must be after or equal to start date.\n")
        print("Invalid date format. Please use DD-MM-YYYY format.\n")
    
    print("\nGenerating counsellor attempts analysis...")
    print("Please wait...\n")
    
    try:
        print("[1/4] Fetching daily counsellor attempts data...")
        df = fetch_counsellor_daily_attempts(start_date.date(), end_date.date())
        print(f"      Fetched {len(df)} records")
        
        if df.empty:
            print("\nNo data found for the specified date range.")
            return
        
        print("[2/4] Calculating week-on-week averages...")
        weekly_counsellor_df, weekly_total_df = calculate_week_on_week_avg(df)
        print(f"      Calculated {len(weekly_total_df)} weeks of data")

        print("[3/4] Fetching agent-wise call/action breakdown...")
        agent_actions_df = fetch_agent_action_breakdown(start_date.date(), end_date.date())
        agent_summary_df, agent_action_metrics_df, validation = build_agent_metrics(agent_actions_df)
        print(f"      Fetched {len(agent_actions_df)} call/action mapped rows")

        print("[4/4] Creating Excel workbook...")
        wb = Workbook()
        wb.remove(wb.active)

        print("  [1/5] Creating Daily Attempts sheet...")
        create_daily_attempts_sheet(wb, df)

        print("  [2/5] Creating Weekly Average sheet...")
        create_weekly_avg_sheet(wb, weekly_counsellor_df, weekly_total_df)

        print("  [3/5] Creating Weekly Summary sheet...")
        create_weekly_summary_sheet(wb, weekly_total_df)

        print("  [4/5] Creating Counsellor Summary sheet...")
        create_counsellor_summary_sheet(wb, df)

        print("  [5/6] Creating Agent Breakdown sheet...")
        create_agent_breakdown_sheet(
            wb,
            agent_summary_df,
            agent_action_metrics_df,
            validation,
            expected_total_attempts=int(df['attempt_count'].sum())
        )
        print("  [6/6] Creating Agent ARF Engagement sheets...")
        agent_actions_l2 = agent_actions_df[agent_actions_df['created_by_id'].astype(str).isin(L2_USER_IDS)].copy()
        agent_actions_l1 = agent_actions_df[~agent_actions_df['created_by_id'].astype(str).isin(L2_USER_IDS)].copy()
        level_metrics_l2 = build_level_arf_metrics(agent_actions_l2)
        level_metrics_l1 = build_level_arf_metrics(agent_actions_l1)
        create_agent_arf_engagement_sheet(wb, level_metrics_l2, 'L2', end_date)
        create_agent_arf_engagement_sheet(wb, level_metrics_l1, 'L1', end_date)
        
        # Display week-on-week summary in console BEFORE saving
        print("\n" + "=" * 100)
        print("WEEK-ON-WEEK AVERAGE ATTEMPTS / DAY TREND".center(100))
        print("=" * 100 + "\n")
        
        overall_weekly_avg = weekly_total_df['avg_attempts_per_day'].mean()
        print(f"Overall Average: {int(overall_weekly_avg)} attempts/day\n")
        
        # Print table header
        print(f"{'Row Labels':<20} {'Attempts / Day':>15}")
        print("-" * 40)
        
        # Print weekly data
        for _, record in weekly_total_df.iterrows():
            week_label = record['week_label']
            avg_attempts = int(round(record['avg_attempts_per_day']))
            print(f"{week_label:<20} {avg_attempts:>15}")
        
        print("\n" + "=" * 100 + "\n")
        
        # Save file
        reports_dir = 'reports'
        if not os.path.exists(reports_dir):
            os.makedirs(reports_dir)
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"{reports_dir}/Counsellor_Attempts_Analysis_{start_date_str}_to_{end_date_str}_{timestamp}.xlsx"
        
        wb.save(filename)
        
        print("=" * 100)
        print("EXCEL REPORT GENERATED SUCCESSFULLY!".center(100))
        print("=" * 100)
        print(f"\nFile saved: {filename}")
        print(f"\nReport contains {len(wb.sheetnames)} sheets:")
        for i, sheet_name in enumerate(wb.sheetnames, 1):
            print(f"  {i}. {sheet_name}")
        
        # Display summary stats
        print("\n" + "-" * 100)
        print("SUMMARY STATISTICS".center(100))
        print("-" * 100)
        total_attempts = df['attempt_count'].sum()
        total_counsellors = df['counsellor_name'].nunique()
        avg_daily_attempts = df.groupby('call_date')['attempt_count'].sum().mean()
        
        print(f"\nTotal Attempts: {total_attempts}")
        print(f"Total Counsellors: {total_counsellors}")
        print(f"Average Daily Attempts: {avg_daily_attempts:.1f}")
        print(f"Average Weekly Attempts/Day: {int(overall_weekly_avg)}")
        print("\n" + "=" * 100 + "\n")
        
    except Exception as e:
        print(f"\nError: {str(e)}\n")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
