r"""
Daily Analytics Report Generator
Generates a comprehensive Excel report with:
1. Daily Prescription Upload Trend (MTD)
2. Department-wise Prescription Distribution
3. Patient Engagement Performance
4. Agent-wise Performance Summary
5. Opportunities Captured
6. Uploader-wise Distribution
7. Average Patient Outreached/Day/Counsellor
"""

import os
import socket
import psycopg2
import pandas as pd
from collections import Counter
from datetime import datetime, timedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

# Load environment variabless
load_dotenv()

# Color scheme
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

ADMIN_USER_IDS = [
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',  # Admin User
]

ACTION_NAME_MAPPING = {
    'ip_admission': 'Admission',
    'vaccination': 'Vaccination',
    'radiology_test': 'Radiology',
    'lab_test': 'Lab Test',
    'follow_up': 'Follow Up',
    'obstetrics': 'Obstetrics',
    'procedure': 'Procedure',
    'physiotherapy': 'Physiotherapy'
}

def get_db_connection():
    """Create and return database connection"""
    try:
        host = os.getenv('DB_HOST', 'localhost')
        port = os.getenv('DB_PORT', '5432')
        connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
        sslmode = os.getenv('DB_SSLMODE')

        try:
            with socket.create_connection((host, int(port)), timeout=connect_timeout):
                pass
        except OSError as socket_error:
            raise ConnectionError(
                "Database server is not reachable over TCP. "
                f"host={host}, port={port}, timeout={connect_timeout}s. "
                "Possible causes: DB IP is not publicly reachable from this machine, "
                "client IP is not whitelisted, VPN is required, local firewall is blocking, "
                "or PostgreSQL is not listening on the public interface. "
                f"Original socket error: {socket_error}"
            ) from socket_error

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

        conn = psycopg2.connect(
            **conn_kwargs
        )
        return conn
    except Exception as e:
        print(
            f"Error connecting to database "
            f"(host={host}, port={port}, timeout={connect_timeout}s): {e}"
        )
        raise

def get_date_input():
    """Get date range input from user"""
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
            if center_name:
                print(f"Center filter: {center_name}")
            else:
                print("Center filter: ALL")
            return start_date, end_date, center_name
        except ValueError:
            print("Invalid date format. Please use DD-MM-YYYY format.\n")

def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False, align_h='left', align_v='center', border=True):
    """Apply styling to a cell"""
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    if border:
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        cell.border = thin_border

# ============================================================================
# DATA FETCHING FUNCTIONS
# ============================================================================

def fetch_daily_prescription_count(start_date, end_date, center_name=None):
    """Fetch daily prescription counts grouped by IST date.

    p.created_at is a timestamptz, so a single ``AT TIME ZONE 'Asia/Kolkata'``
    converts the UTC moment to a naive IST timestamp before ::date — this
    keeps early-morning IST uploads on the right calendar day instead of
    leaking into the previous UTC day.
    """
    conn = None
    try:
        conn = get_db_connection()

        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

        query = """
            SELECT
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date
                    AS prescription_date,
                COUNT(DISTINCT p.id) AS unique_count
            FROM public.prescriptions p
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND (%s IS NULL OR c.name = %s)
            GROUP BY (p.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ORDER BY (p.created_at AT TIME ZONE 'Asia/Kolkata')::date ASC;
        """

        df = pd.read_sql(
            query,
            conn,
            params=(start_datetime, end_datetime, center_name, center_name)
        )
        return df

    except Exception as e:
        print(f"Error fetching prescription data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def fetch_manual_uploader_wise(start_date, end_date, center_name=None):
    """Fetch uploader-wise prescription counts AND day-wise uploader counts, both excluding admin IDs."""
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

        summary_query = """
            SELECT
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by) AS uploader,
                COUNT(DISTINCT p.id) AS prescriptions_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND (%s IS NULL OR c.name = %s)
              AND p.uploaded_by IS NOT NULL
              AND p.uploaded_by != ALL(%s::text[])
              AND NULLIF(TRIM(COALESCE(u.first_name, '')), '') IS NOT NULL
            GROUP BY COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by)
            ORDER BY COUNT(DISTINCT p.id) DESC, uploader ASC;
        """

        daywise_query = """
            SELECT
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date AS upload_date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by) AS uploader,
                COUNT(DISTINCT p.id) AS prescriptions_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND (%s IS NULL OR c.name = %s)
              AND p.uploaded_by IS NOT NULL
              AND p.uploaded_by != ALL(%s::text[])
              AND NULLIF(TRIM(COALESCE(u.first_name, '')), '') IS NOT NULL
            GROUP BY
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by)
            ORDER BY
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date ASC,
                uploader ASC;
        """

        summary_df = pd.read_sql(summary_query, conn,
                                 params=(start_datetime, end_datetime, center_name, center_name, ADMIN_USER_IDS))
        daywise_df = pd.read_sql(daywise_query, conn,
                                 params=(start_datetime, end_datetime, center_name, center_name, ADMIN_USER_IDS))
        return summary_df, daywise_df

    except Exception as e:
        print(f"Error fetching manual uploader data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def fetch_manual_prescription_count(start_date, end_date, center_name=None):
    """Same as fetch_daily_prescription_count but excludes uploads made by admin user IDs."""
    conn = None
    try:
        conn = get_db_connection()

        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

        query = """
            SELECT
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date
                    AS prescription_date,
                COUNT(DISTINCT p.id) AS unique_count
            FROM public.prescriptions p
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND (%s IS NULL OR c.name = %s)
              AND p.uploaded_by IS NOT NULL
              AND p.uploaded_by != ALL(%s::text[])
            GROUP BY (p.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ORDER BY (p.created_at AT TIME ZONE 'Asia/Kolkata')::date ASC;
        """

        df = pd.read_sql(
            query,
            conn,
            params=(start_datetime, end_datetime, center_name, center_name, ADMIN_USER_IDS)
        )
        return df

    except Exception as e:
        print(f"Error fetching manual prescription data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def fetch_daily_workflow_prescription_trend(start_date, end_date, center_name=None):
    """Fetch day-wise workflow prescription buckets for selected IST date range.

    Bucketing mirrors the reference query:
      - upload_prescription_workflow -> Other OPD
      - upload_gynae_obs_workflow    -> Gynaecology OPD
      - anything else                -> Unknown
    """
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
        query = """
            WITH base AS (
                SELECT
                    p.id,
                    (p.created_at AT TIME ZONE 'Asia/Kolkata')::date AS created_date_ist,
                    p.form_data->>'workflow_code' AS workflow_code
                FROM public.prescriptions p
                LEFT JOIN public.centers c
                    ON c.id = p.center_id
                WHERE p.created_at >= (
                    TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
                )
                  AND p.created_at < (
                    TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
                )
                  AND (%s IS NULL OR c.name = %s)
            )
            SELECT
                created_date_ist,
                COUNT(CASE WHEN workflow_code = 'upload_gynae_obs_workflow' THEN 1 END) AS gynaecology_opd,
                COUNT(CASE WHEN workflow_code = 'upload_prescription_workflow' THEN 1 END) AS other_opd,
                COUNT(CASE WHEN workflow_code IS NULL
                            OR workflow_code NOT IN ('upload_prescription_workflow', 'upload_gynae_obs_workflow')
                           THEN 1 END) AS unknown_workflow
            FROM base
            GROUP BY created_date_ist
            ORDER BY created_date_ist ASC;
        """
        return pd.read_sql(query, conn, params=(start_datetime, end_datetime, center_name, center_name))
    finally:
        if conn:
            conn.close()

def fetch_total_prescription_count(start_date, end_date, center_name=None):
    """Fetch total prescription count for the IST date range (inclusive)."""
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
        query = """
            SELECT COUNT(p.id)
            FROM public.prescriptions p
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND (%s IS NULL OR c.name = %s);
        """
        cur = conn.cursor()
        cur.execute(query, (start_datetime, end_datetime, center_name, center_name))
        count = cur.fetchone()[0]
        return count
        
    except Exception as e:
        print(f"Error fetching total prescription count: {e}")
        return 0
    finally:
        if conn:
            conn.close()

def fetch_department_wise_uploads(start_date, end_date, center_name=None):
    """Fetch prescription uploads grouped by patient visit department"""
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
        query = """
            WITH base AS (
                SELECT
                    p.id,
                    NULLIF(TRIM(pv.department), '') AS department
                FROM public.prescriptions p
                LEFT JOIN public.patient_visits pv
                    ON pv.prescription_id = p.id
                LEFT JOIN public.centers c
                    ON c.id = p.center_id
                WHERE p.created_at >= (
                    TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
                )
                  AND p.created_at < (
                    TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
                )
                  AND (%s IS NULL OR c.name = %s)
            )
            SELECT
                department,
                COUNT(DISTINCT id) AS prescriptions_count
            FROM base
            GROUP BY department
            ORDER BY COUNT(DISTINCT id) DESC, department NULLS LAST;
        """
        return pd.read_sql(query, conn, params=(start_datetime, end_datetime, center_name, center_name))
    finally:
        if conn:
            conn.close()

def fetch_agent_wise_uploads(start_date, end_date, center_name=None):
    """Fetch uploader-wise prescription count (sorted desc) AND the day-wise
    uploader breakdown. Returns (summary_df, daywise_df)."""
    conn = None
    try:
        conn = get_db_connection()
        query = """
            SELECT
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown') AS uploader,
                COUNT(DISTINCT p.id) AS prescriptions_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE DATE(p.created_at) >= %s
              AND DATE(p.created_at) <= %s
              AND (%s IS NULL OR c.name = %s)
            GROUP BY COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown')
            ORDER BY COUNT(DISTINCT p.id) DESC, uploader ASC;
        """
        daywise_query = """
            SELECT
                DATE(p.created_at) AS upload_date,
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown') AS uploader,
                COUNT(DISTINCT p.id) AS prescriptions_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE DATE(p.created_at) >= %s
              AND DATE(p.created_at) <= %s
              AND (%s IS NULL OR c.name = %s)
            GROUP BY
                DATE(p.created_at),
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown')
            ORDER BY DATE(p.created_at) ASC, uploader ASC;
        """
        summary_df = pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
        daywise_df = pd.read_sql(daywise_query, conn, params=(start_date, end_date, center_name, center_name))
        return summary_df, daywise_df
    finally:
        if conn:
            conn.close()

def fetch_opportunities_count(start_date, end_date, center_name=None):
    """Fetch opportunities breakdown by action type"""
    conn = None
    try:
        conn = get_db_connection()
        
        # Convert dates to datetime strings for IST-window query (end exclusive)
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
        
        query = """
        WITH base AS (
            SELECT
                va.visit_id,
                va.patient_id,
                va.agent_id,
                va.action_type AS task_type,
                
                -- STATUS LOGIC
                CASE
                    WHEN va.workflow_status = 'visited' THEN 'visited'
                    WHEN va.workflow_status = 'booking' THEN 'booking'
                    WHEN va.workflow_status = 'cost_help' THEN 'cost_help'
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 'insurance_loan_pending'
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 'waiting_for_doctor_reports'
                    WHEN va.workflow_status = 'fitness_awaited' THEN 'fitness_awaited'
                    WHEN va.workflow_status = 'on_medications' THEN 'on_medications'
                    WHEN va.workflow_status = 'second_opinion' THEN 'second_opinion'
                    WHEN va.workflow_status = 'follow_up' THEN 'follow_up'
                    WHEN va.workflow_status = 'not_interested' THEN 'not_interested'
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach'
                         THEN 'not_connected'
                    ELSE 'pending'
                END AS status,
                
                -- PRIORITY LOGIC
                CASE
                    WHEN va.workflow_status = 'visited' THEN 1
                    WHEN va.workflow_status = 'booking' THEN 2
                    WHEN va.workflow_status = 'cost_help' THEN 3
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 4
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 5
                    WHEN va.workflow_status = 'fitness_awaited' THEN 6
                    WHEN va.workflow_status = 'on_medications' THEN 7
                    WHEN va.workflow_status = 'second_opinion' THEN 8
                    WHEN va.workflow_status = 'follow_up' THEN 9
                    WHEN va.workflow_status = 'not_interested' THEN 10
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach'
                         THEN 11
                    ELSE 12
                END AS priority,
                
                va.created_at
                
            FROM public.visits_actions va
            INNER JOIN public.patient_visits pv
                ON va.visit_id = pv.id
            LEFT JOIN public.prescriptions pr
                ON pv.prescription_id = pr.id
            LEFT JOIN public.centers c
                ON pr.center_id = c.id
            
            WHERE va.action_type IN (
                'ip_admission',
                'obstetrics',
                'radiology_test',
                'lab_test',
                'follow_up',
                'referral',
                'medication',
                'procedure',
                'vaccination',
                'physiotherapy'
            )
            AND va.workflow_status <> 'not_advised'

            -- Filter using IST date range converted to UTC
            AND pv.visit_date >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND pv.visit_date < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND (%s IS NULL OR c.name = %s)
        ),
        
        -- Patient-level tasks (DISTINCT first)
        patient_level_tasks AS (
            SELECT DISTINCT ON (b.patient_id, b.task_type)
                b.visit_id,
                b.patient_id,
                b.task_type,
                b.agent_id,
                b.status,
                b.created_at
            FROM base b
            WHERE b.task_type IN ('ip_admission', 'obstetrics')
            ORDER BY
                b.patient_id,
                b.task_type,
                b.priority,
                b.created_at DESC
        ),
        
        -- Visit-level tasks (DISTINCT first)
        visit_level_tasks AS (
            SELECT DISTINCT ON (b.visit_id, b.task_type)
                b.visit_id,
                b.patient_id,
                b.task_type,
                b.agent_id,
                b.status,
                b.created_at
            FROM base b
            WHERE b.task_type IN (
                'radiology_test',
                'lab_test',
                'follow_up',
                'referral',
                'medication',
                'procedure',
                'vaccination',
                'physiotherapy'
            )
            ORDER BY
                b.visit_id,
                b.task_type,
                b.priority,
                b.created_at DESC
        ),

        -- Combined tasks after distinct (includes active + inactive patients)
        all_tasks_with_patient AS (
            SELECT
                t.visit_id,
                t.patient_id,
                t.task_type,
                t.agent_id,
                t.status,
                t.created_at,
                p.is_active
            FROM (
                SELECT * FROM patient_level_tasks
                UNION ALL
                SELECT * FROM visit_level_tasks
            ) t
            LEFT JOIN public.patients p
                   ON t.patient_id = p.id
        )
        
        -- Count distinct task_types
        SELECT
            task_type,
            COUNT(*) as count
        FROM all_tasks_with_patient
        GROUP BY task_type
        ORDER BY task_type;
        """
        
        df = pd.read_sql(query, conn, params=(start_datetime, end_datetime, center_name, center_name))
        return df
        
    except Exception as e:
        print(f"Error fetching opportunities data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def fetch_opportunities_detail_rows(start_date, end_date, center_name=None):
    """Fetch detailed opportunity rows for extended Opportunities Captured sheet."""
    conn = None
    try:
        conn = get_db_connection()

        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

        query = """
        WITH base AS (
            SELECT
                va.visit_id,
                va.patient_id,
                va.agent_id,
                va.action_type AS task_type,
                CASE
                    WHEN va.workflow_status = 'visited' THEN 'visited'
                    WHEN va.workflow_status = 'booking' THEN 'booking'
                    WHEN va.workflow_status = 'cost_help' THEN 'cost_help'
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 'insurance_loan_pending'
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 'waiting_for_doctor_reports'
                    WHEN va.workflow_status = 'fitness_awaited' THEN 'fitness_awaited'
                    WHEN va.workflow_status = 'on_medications' THEN 'on_medications'
                    WHEN va.workflow_status = 'second_opinion' THEN 'second_opinion'
                    WHEN va.workflow_status = 'follow_up' THEN 'follow_up'
                    WHEN va.workflow_status = 'not_interested' THEN 'not_interested'
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach'
                         THEN 'not_connected'
                    ELSE 'pending'
                END AS status,
                CASE
                    WHEN va.workflow_status = 'visited' THEN 1
                    WHEN va.workflow_status = 'booking' THEN 2
                    WHEN va.workflow_status = 'cost_help' THEN 3
                    WHEN va.workflow_status = 'insurance_loan_pending' THEN 4
                    WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 5
                    WHEN va.workflow_status = 'fitness_awaited' THEN 6
                    WHEN va.workflow_status = 'on_medications' THEN 7
                    WHEN va.workflow_status = 'second_opinion' THEN 8
                    WHEN va.workflow_status = 'follow_up' THEN 9
                    WHEN va.workflow_status = 'not_interested' THEN 10
                    WHEN va.workflow_status = 'new'
                         AND va.workflow_secondary_status = 'couldnt_reach'
                         THEN 11
                    ELSE 12
                END AS priority,
                va.created_at
            FROM public.visits_actions va
            INNER JOIN public.patient_visits pv
                ON va.visit_id = pv.id
            LEFT JOIN public.prescriptions pr
                ON pv.prescription_id = pr.id
            LEFT JOIN public.centers c
                ON pr.center_id = c.id
            WHERE va.action_type IN (
                'ip_admission',
                'obstetrics',
                'radiology_test',
                'lab_test',
                'follow_up',
                'referral',
                'medication',
                'procedure',
                'vaccination',
                'physiotherapy'
            )
            AND va.workflow_status <> 'not_advised'
            AND pv.visit_date >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND pv.visit_date < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
            AND (%s IS NULL OR c.name = %s)
        ),
        patient_level_tasks AS (
            SELECT DISTINCT ON (b.patient_id, b.task_type)
                b.visit_id,
                b.patient_id,
                b.task_type,
                b.agent_id,
                b.status,
                b.created_at
            FROM base b
            WHERE b.task_type IN ('ip_admission', 'obstetrics')
            ORDER BY
                b.patient_id,
                b.task_type,
                b.priority,
                b.created_at DESC
        ),
        visit_level_tasks AS (
            SELECT DISTINCT ON (b.visit_id, b.task_type)
                b.visit_id,
                b.patient_id,
                b.task_type,
                b.agent_id,
                b.status,
                b.created_at
            FROM base b
            WHERE b.task_type IN (
                'radiology_test',
                'lab_test',
                'follow_up',
                'referral',
                'medication',
                'procedure',
                'vaccination',
                'physiotherapy'
            )
            ORDER BY
                b.visit_id,
                b.task_type,
                b.priority,
                b.created_at DESC
        )
        SELECT
            t.task_type,
            t.status,
            CASE
                WHEN t.status IN (
                    'cost_help',
                    'insurance_loan_pending',
                    'waiting_for_doctor_reports',
                    'fitness_awaited',
                    'on_medications',
                    'second_opinion'
                ) THEN 'follow_up'
                ELSE t.status
            END AS final_status,
            CASE
                WHEN t.task_type = 'ip_admission'
                THEN p.clinical_summary->'medical_tags'->>'admission_type'
                ELSE NULL
            END AS admission_type,
            CASE
                WHEN t.task_type = 'ip_admission'
                THEN p.clinical_summary->'medical_tags'->>'admission_plan_type'
                ELSE NULL
            END AS admission_plan_type,
            CASE
                WHEN t.task_type = 'obstetrics'
                THEN p.clinical_summary->'pregnancy_dating'->>'trimester'
                ELSE NULL
            END AS trimester,
            CASE
                WHEN t.task_type = 'obstetrics' AND
                     ROW_NUMBER() OVER (
                        PARTITION BY t.patient_id, t.task_type
                        ORDER BY pv.visit_date, t.created_at
                     ) = 1
                THEN true
                ELSE false
            END AS first_visit
        FROM (
            SELECT * FROM patient_level_tasks
            UNION ALL
            SELECT * FROM visit_level_tasks
        ) t
        LEFT JOIN public.patient_visits pv
               ON t.visit_id = pv.id
        LEFT JOIN public.prescriptions pr
               ON pv.prescription_id = pr.id
        LEFT JOIN public.centers c
               ON pr.center_id = c.id
        LEFT JOIN public.patients p
               ON t.patient_id = p.id
        WHERE p.is_active = true
          AND (%s IS NULL OR c.name = %s);
        """

        return pd.read_sql(
            query,
            conn,
            params=(start_datetime, end_datetime, center_name, center_name, center_name, center_name),
        )
    finally:
        if conn:
            conn.close()

def fetch_daily_ipd_advised_counts(start_date, end_date, center_name=None):
    """Fetch day-wise OPD count and IPD advised count for the selected range."""
    conn = None
    try:
        conn = get_db_connection()
        query = """
            WITH visit_task_flags AS (
                SELECT
                    pv.id AS visit_id,
                    (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date AS visit_date_ist,
                    COUNT(DISTINCT CASE
                        WHEN va.action_type NOT IN ('ip_admission', 'obstetrics')
                             AND va.workflow_status <> 'not_advised'
                        THEN va.action_type
                        ELSE NULL
                    END) AS opd_task_type_count,
                    MAX(CASE
                        WHEN va.action_type = 'ip_admission'
                             AND va.workflow_status <> 'not_advised'
                        THEN 1
                        ELSE 0
                    END) AS ipd_advised_flag
                FROM public.patient_visits pv
                LEFT JOIN public.prescriptions p
                    ON p.id = pv.prescription_id
                LEFT JOIN public.centers c
                    ON c.id = p.center_id
                LEFT JOIN public.visits_actions va
                    ON va.visit_id = pv.id
                WHERE (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date >= %s
                  AND (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date <= %s
                  AND (%s IS NULL OR c.name = %s)
                GROUP BY
                    pv.id,
                    (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date
            )
            SELECT
                vf.visit_date_ist,
                COALESCE(SUM(vf.opd_task_type_count), 0) AS opd_count,
                COALESCE(SUM(vf.ipd_advised_flag), 0) AS ipd_advised_count
            FROM visit_task_flags vf
            GROUP BY vf.visit_date_ist
            ORDER BY vf.visit_date_ist ASC;
        """
        return pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
    finally:
        if conn:
            conn.close()

def fetch_department_ipd_advised_counts(start_date, end_date, center_name=None):
    """Fetch department-wise OPD count and IPD advised count using IST->UTC window."""
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
        query = """
            WITH base AS (
                SELECT
                    p.id AS prescription_id,
                    COALESCE(NULLIF(TRIM(pv.department), ''), '(Blank)') AS department
                FROM public.prescriptions p
                LEFT JOIN public.patient_visits pv
                    ON p.id = pv.prescription_id
                LEFT JOIN public.centers c
                    ON c.id = p.center_id
                WHERE p.created_at >= (
                    TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
                )
                  AND p.created_at < (
                    TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
                )
                  AND (%s IS NULL OR c.name = %s)
            ),
            ipd_advised AS (
                SELECT DISTINCT
                    va.visit_id
                FROM public.visits_actions va
                WHERE va.action_type = 'ip_admission'
                  AND va.workflow_status <> 'not_advised'
            )
            SELECT
                b.department,
                COUNT(DISTINCT b.prescription_id) AS opd_count,
                COUNT(DISTINCT CASE WHEN ia.visit_id IS NOT NULL THEN b.prescription_id END) AS ipd_advised_count
            FROM base b
            LEFT JOIN public.patient_visits pv
                ON pv.prescription_id = b.prescription_id
            LEFT JOIN ipd_advised ia
                ON ia.visit_id = pv.id
            GROUP BY b.department
            ORDER BY opd_count DESC, b.department;
        """
        return pd.read_sql(query, conn, params=(start_datetime, end_datetime, center_name, center_name))
    finally:
        if conn:
            conn.close()

def _normalize_trimester(value):
    v = str(value or "").strip().lower()
    if v in {"t1", "1", "first", "first trimester", "trimester 1"}:
        return "T1"
    if v in {"t2", "2", "second", "second trimester", "trimester 2"}:
        return "T2"
    if v in {"t3", "3", "third", "third trimester", "trimester 3"}:
        return "T3"
    return "Others"

def _normalize_admission_bucket(admission_type, admission_plan_type):
    text = f"{str(admission_type or '').lower()} {str(admission_plan_type or '').lower()}"
    if "medical" in text:
        return "Medical Management"
    return "Others"

def _pct_int(numerator, denominator):
    if not denominator:
        return 0
    return int(((numerator / denominator) * 100) + 0.5)

def _normalize_department_for_ipd_trend(value):
    raw = str(value or "").strip()
    if not raw or raw.lower() in {"(blank)", "blank", "none", "null", "nan"}:
        return "Others"

    norm = raw.lower()
    for token in [".", ",", "&", "-", "_", "(", ")", "/"]:
        norm = norm.replace(token, " ")
    norm = " ".join(norm.split())

    if "obstetric" in norm or "gynaec" in norm or "gynae" in norm:
        return "Obstetrics & Gynaecology"
    if "ortho" in norm:
        return "Orthopaedics"
    if "endocr" in norm:
        return "Endocrinology"
    # genito-urinary must come before plain urology check
    if "genito" in norm or "genito urinary" in norm:
        return "Genito-Urinary Surgery"
    if "neuro surgery" in norm or "neurosurgery" in norm or "neuro surg" in norm:
        return "Neurosurgery"
    if "neuro" in norm:
        return "Neurology"
    if "uro" in norm:
        return "Urology"
    if "ent" in norm or "oto rhino" in norm or "laryngo" in norm:
        return "ENT"
    if "ophthal" in norm or "eye" in norm:
        return "Ophthalmology"
    if "derma" in norm or "skin" in norm:
        return "Dermatology"
    if "dental" in norm:
        return "Dental"
    if "ctvs" in norm:
        return "CTVS"
    if "nephro" in norm:
        return "Nephrology"
    if "onco" in norm:
        return "Oncology"
    if "pediatric" in norm or "paediatric" in norm or "child" in norm:
        return "Pediatrics"
    if "gastro" in norm:
        return "Gastroenterology"
    if "surgery" in norm:
        return "General Surgery"
    if "medicine" in norm:
        return "Medicine"
    if "psychi" in norm:
        return "Others"
    if "consultant" in norm or "multi specialty" in norm or "excellence" in norm:
        return "Others"
    return "Others"

def _normalize_call_status(value):
    v = str(value or "").strip().lower()
    if v in {"connected", "connect", "connectec"}:
        return "connected"
    return v

def _normalize_call_reason(value):
    v = str(value or "").strip().lower().replace("-", "_").replace(" ", "_")
    mapping = {
        "followup": "follow_up",
        "follow_up_call": "follow_up",
        "notinterested": "not_interested",
    }
    return mapping.get(v, v)

def _build_latest_patient_scope(df, group_cols):
    """Keep the latest call row for each patient-level grouping."""
    if df.empty:
        return df.copy()
    sort_cols = list(group_cols) + ['call_date', 'call_history_id']
    ascending = [True] * len(group_cols) + [True, False]
    return (
        df.sort_values(sort_cols, ascending=ascending)
          .drop_duplicates(subset=group_cols, keep='first')
    )

def _resolve_engagement_bucket(call_reason, workflow_status, workflow_secondary_status):
    # Resolve to a single business bucket used in connected breakup.
    reason = _normalize_call_reason(call_reason)
    status = _normalize_call_reason(workflow_status)
    secondary = _normalize_call_reason(workflow_secondary_status)
    allowed = {"visited", "booking", "follow_up", "not_interested"}

    if reason in allowed:
        return reason
    if status in allowed:
        return status
    if secondary == "not_interested":
        return "not_interested"
    # Connected calls with non-final reasons are operationally follow-up.
    return "follow_up"

def fetch_patient_engagement_data(start_date, end_date, center_name=None, user_emails=None, exclude_emails=None, visit_before=None):
    """Fetch patient engagement metrics.

    visit_before: optional date string/date. When set, only patients whose
    underlying visit (patient_visits.visit_date) is strictly before this date
    are included (e.g. '2026-06-01' = visit happened before June).
    """
    conn = None
    try:
        conn = get_db_connection()
        normalized_user_emails = [str(email).strip().lower() for email in (user_emails or []) if str(email).strip()]
        normalized_exclude_emails = [str(email).strip().lower() for email in (exclude_emails or []) if str(email).strip()]

        # Fetch call history data
        query = """
        SELECT
            ch.id                AS call_history_id,
            ch.patient_id,
            ch.created_by_id,
            u.first_name         AS agent_first_name,
            u.email              AS agent_email,
            ch.created_at::date  AS call_date,
            ch.call_status,
            ch.call_reason,
            ch.meta_data,
            sa.action_id         AS selected_action_id,
            va.action_type,
            va.status            AS visit_action_status,
            va.workflow_id,
            va.workflow_type,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at        AS action_created_at

        FROM public.call_history ch

        LEFT JOIN LATERAL (
            SELECT
                jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa
        ON ch.meta_data ? 'selected_actions'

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
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) = ANY(%s::text[])
          )
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) != ALL(%s::text[])
          )
          AND (%s::date IS NULL OR pv.visit_date < %s::date)

        ORDER BY
            ch.patient_id,
            ch.id,
            sa.action_id
        """

        df = pd.read_sql(
            query,
            conn,
            params=(start_date, end_date, center_name, center_name,
                    normalized_user_emails, normalized_user_emails,
                    normalized_exclude_emails, normalized_exclude_emails,
                    visit_before, visit_before)
        )

        # Fetch pending opportunities
        pending_query = """
        SELECT
            va.patient_id,
            va.action_type,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at
        FROM public.visits_actions va
        LEFT JOIN public.users u
            ON u.id = va.agent_id
        LEFT JOIN public.patient_visits pv
            ON pv.id = va.visit_id
        LEFT JOIN public.prescriptions pr
            ON pr.id = pv.prescription_id
        LEFT JOIN public.centers c
            ON c.id = pr.center_id
        WHERE va.workflow_status IN ('new', 'follow_up', 'followup')
          AND va.workflow_secondary_status NOT IN ('visited', 'booking', 'not_interested', 'done', 'completed')
          AND (%s IS NULL OR c.name = %s)
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) = ANY(%s::text[])
          )
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) != ALL(%s::text[])
          )
          AND (%s::date IS NULL OR pv.visit_date < %s::date)
        """

        pending_df = pd.read_sql(
            pending_query,
            conn,
            params=(center_name, center_name,
                    normalized_user_emails, normalized_user_emails,
                    normalized_exclude_emails, normalized_exclude_emails,
                    visit_before, visit_before)
        )

        return df, pending_df

    except Exception as e:
        print(f"Error fetching patient engagement data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def fetch_patient_engagement_topline_counts(start_date, end_date, center_name=None, user_emails=None, exclude_emails=None, visit_before=None):  # noqa: ARG001
    """
    Fetch top-line patient engagement counts directly from call_history so
    outreach/connected exactly follows DISTINCT patient_id SQL logic.

    visit_before: optional date. When set, restricts to patients whose visit
    (patient_visits.visit_date) is strictly before this date, joining through
    the same selected_actions -> visits_actions -> patient_visits chain.
    """
    conn = None
    try:
        conn = get_db_connection()
        normalized_user_emails = [str(email).strip().lower() for email in (user_emails or []) if str(email).strip()]
        normalized_exclude_emails = [str(email).strip().lower() for email in (exclude_emails or []) if str(email).strip()]

        # When filtering on visit_before, join through to patient_visits so the
        # topline counts match the detail rows. Otherwise keep the lean query.
        visit_join = ""
        visit_filter = ""
        if visit_before is not None:
            visit_join = """
        LEFT JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa ON ch.meta_data ? 'selected_actions'
        LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
        LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
        """
            visit_filter = "\n          AND pv.visit_date < %s::date"

        query = """
        SELECT
            COUNT(DISTINCT ch.patient_id) AS patients_outreached,
            COUNT(DISTINCT CASE
                WHEN ch.call_status = 'connected'
                THEN ch.patient_id
            END) AS connected,
            COUNT(DISTINCT CASE
                WHEN ch.call_reason = 'visited'
                THEN ch.patient_id
            END) AS completed,
            COUNT(DISTINCT CASE
                WHEN ch.call_reason = 'booking'
                THEN ch.patient_id
            END) AS bookings
        FROM public.call_history ch
        LEFT JOIN public.users u ON u.id = ch.created_by_id
        """ + visit_join + """
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) = ANY(%s::text[])
          )
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) != ALL(%s::text[])
          )""" + visit_filter + """
        """

        params = [start_date, end_date, normalized_user_emails, normalized_user_emails,
                  normalized_exclude_emails, normalized_exclude_emails]
        if visit_before is not None:
            params.append(visit_before)

        cur = conn.cursor()
        cur.execute(query, tuple(params))
        row = cur.fetchone() or (0, 0, 0, 0)
        return {
            'patients_outreached': int(row[0] or 0),
            'connected': int(row[1] or 0),
            'completed': int(row[2] or 0),
            'bookings': int(row[3] or 0),
        }
    except Exception as e:
        print(f"Error fetching patient engagement topline counts: {e}")
        return {
            'patients_outreached': 0,
            'connected': 0,
            'completed': 0,
            'bookings': 0,
        }
    finally:
        if conn:
            conn.close()

def calculate_patient_engagement_metrics(df, pending_df, start_date, end_date, topline_counts=None):
    """Calculate patient engagement metrics"""
    df = df.copy()
    df['call_status_norm'] = df['call_status'].apply(_normalize_call_status)
    df['call_reason_norm'] = df['call_reason'].apply(_normalize_call_reason)
    df['resolved_bucket'] = df.apply(
        lambda r: _resolve_engagement_bucket(
            r.get('call_reason'),
            r.get('workflow_status'),
            r.get('workflow_secondary_status')
        ),
        axis=1
    )

    # Action types to analyze (all actionables present in patient engagement data)
    preferred_order = ['ip_admission', 'vaccination', 'radiology_test', 'lab_test', 'follow_up', 'obstetrics', 'procedure', 'physiotherapy']
    present_actions = [a for a in df['action_type'].dropna().unique().tolist() if a]
    remaining_actions = sorted([a for a in present_actions if a not in preferred_order])
    action_keys = [a for a in preferred_order if a in present_actions] + remaining_actions

    action_name_mapping = {
        'ip_admission': 'Admission',
        'vaccination': 'Vaccination',
        'radiology_test': 'Radiology',
        'lab_test': 'Lab Test',
        'follow_up': 'Follow Up',
        'obstetrics': 'Obstetrics',
        'procedure': 'Procedure',
        'physiotherapy': 'Physiotherapy'
    }

    def format_action_name(action_key):
        if action_key in action_name_mapping:
            return action_name_mapping[action_key]
        return action_key.replace('_', ' ').title()
    
    metrics = {}

    action_level_df = df[df['action_type'].notna()].copy()

    # Top-level metrics must match:
    # COUNT(DISTINCT patient_id),
    # COUNT(DISTINCT CASE WHEN call_status = 'connected' THEN patient_id END)
    # from call_history for the selected IST date range.
    if topline_counts is not None:
        total_outreach = int(topline_counts.get('patients_outreached', 0))
        total_connected = int(topline_counts.get('connected', 0))
    else:
        total_outreach = int(df['patient_id'].nunique())
        call_status_exact = (
            df['call_status']
              .fillna('')
              .astype(str)
              .str.strip()
              .str.lower()
        )
        total_connected = int(df.loc[call_status_exact == 'connected', 'patient_id'].nunique())

    metrics['Total Opportunities'] = total_outreach
    metrics['Unique Patient Outreach'] = total_outreach
    metrics['Total Patient Educated (Connected)'] = total_connected

    # 4. Not Connected = Total - Connected
    metrics['Not Connected'] = total_outreach - total_connected
    
    # Calculate percentage
    connected_pct = (total_connected / total_outreach * 100) if total_outreach > 0 else 0
    not_connected_pct = 100 - connected_pct
    
    # Action type wise metrics
    action_metrics = {}
    
    action_names = []

    for action_key in action_keys:
        action_name = format_action_name(action_key)
        action_names.append(action_name)
        action_df = action_level_df[action_level_df['action_type'] == action_key].copy()

        # Unique outreach for this actionable:
        # distinct patients where selected_actions mapped to visits_actions.action_type
        unique_outreach = int(action_df['patient_id'].nunique())

        # Connected per actionable:
        # distinct patients where call_status is connected.
        connected_action_df = action_df[action_df['call_status_norm'] == 'connected'].copy()
        unique_connected = int(connected_action_df['patient_id'].nunique())

        # Not connected
        unique_not_connected = max(0, unique_outreach - unique_connected)

        # Connected breakup should come from mapped visits_actions.workflow_status
        connected_action_df['workflow_status_norm'] = connected_action_df['workflow_status'].apply(_normalize_call_reason)
        connected_action_df['workflow_secondary_status_norm'] = connected_action_df['workflow_secondary_status'].apply(_normalize_call_reason)

        completed_patients = set(
            connected_action_df[connected_action_df['workflow_status_norm'] == 'visited']['patient_id'].dropna().unique().tolist()
        )
        booking_patients = set(
            connected_action_df[connected_action_df['workflow_status_norm'] == 'booking']['patient_id'].dropna().unique().tolist()
        )
        not_interested_patients = set(
            connected_action_df[
                (connected_action_df['workflow_status_norm'] == 'not_interested') |
                (connected_action_df['workflow_secondary_status_norm'] == 'not_interested')
            ]['patient_id'].dropna().unique().tolist()
        )
        all_connected_patients = set(
            connected_action_df['patient_id'].dropna().unique().tolist()
        )
        # Follow Up = all connected minus visited, booking, not_interested
        follow_up_patients = all_connected_patients - completed_patients - booking_patients - not_interested_patients

        completed = int(len(completed_patients))
        bookings = int(len(booking_patients))
        not_interested = int(len(not_interested_patients))
        follow_up = int(len(follow_up_patients))
        
        # Care Impact Rate
        care_impact_rate = ((completed + bookings) / unique_connected * 100) if unique_connected > 0 else 0
        
        # Calculate percentages
        connected_pct_action = (unique_connected / unique_outreach * 100) if unique_outreach > 0 else 0
        not_connected_pct_action = (unique_not_connected / unique_outreach * 100) if unique_outreach > 0 else 0
        
        # Calculate Pending Opportunities
        action_pending_df = pending_df[pending_df['action_type'] == action_key].copy()
        action_pending_df['created_at'] = pd.to_datetime(action_pending_df['created_at'], utc=True)
        action_pending_df['follow_up_date'] = pd.to_datetime(action_pending_df['follow_up_date'], errors='coerce')
        
        if action_key == 'ip_admission':
            cutoff_date_new_new = pd.Timestamp(start_date) - pd.Timedelta(days=7)
        else:
            cutoff_date_new_new = pd.Timestamp(start_date)
        
        cutoff_date_new_new = cutoff_date_new_new.tz_localize('UTC')
        
        pending_filtered = action_pending_df[
            (
                (action_pending_df['workflow_status'] == 'new') &
                (action_pending_df['workflow_secondary_status'] == 'new') &
                (action_pending_df['created_at'].notna()) &
                (action_pending_df['created_at'] < cutoff_date_new_new)
            ) |
            (
                (action_pending_df['workflow_status'].isin([
                    'follow_up', 'booking', 'insurance_loan_pending',
                    'waiting_for_doctor_reports', 'second_opinion', 'cost_help'
                ])) &
                (action_pending_df['follow_up_date'].notna()) &
                (action_pending_df['follow_up_date'].dt.date < start_date)
            ) |
            (
                (action_pending_df['workflow_status'] == 'new') &
                (action_pending_df['workflow_secondary_status'] == 'couldnt_reach_patient') &
                (action_pending_df['follow_up_date'].notna()) &
                (action_pending_df['follow_up_date'].dt.date < start_date)
            )
        ]
        
        pending_opportunities = pending_filtered['patient_id'].nunique()
        
        action_metrics[action_name] = {
            'Unique Patients Outreached': unique_outreach,
            'Unique Patients Educated (Connected)': unique_connected,
            'Connected %': int(connected_pct_action + 0.5),
            'Not Connected': unique_not_connected,
            'Not Connected %': int(not_connected_pct_action + 0.5),
            'Completed': completed,
            'Bookings': bookings,
            'Care Impact Rate': int(care_impact_rate + 0.5),
            'Follow Up': follow_up,
            'Not Interested': not_interested,
            'Pending Opportunities': pending_opportunities
        }
    
    return metrics, action_metrics, int(connected_pct + 0.5), int(not_connected_pct + 0.5), action_names

# ============================================================================
# EXCEL SHEET CREATION FUNCTIONS
# ============================================================================

def create_prescription_trend_sheet(wb, df, start_date, end_date):
    """Create Sheet 1: Daily Prescription Upload Trend (Clean Bar Chart with Trendline)"""
    
    ws = wb.create_sheet("Prescription Trend", 0)
    
    # Title - Bold and Larger Font
    ws.merge_cells('A1:B1')
    title_cell = ws['A1']
    title_cell.value = "Daily Prescription Upload Trend"
    title_cell.font = Font(name='Calibri', size=16, bold=True, color='000000')
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    # Add empty row for spacing between title and chart
    ws.row_dimensions[2].height = 10
    
    # Headers
    ws['A3'] = 'Date'
    ws['B3'] = 'Prescriptions'
    
    for col in ['A3', 'B3']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    
    # Data
    row = 4
    for _, data_row in df.iterrows():
        date_val = pd.to_datetime(data_row['prescription_date'])
        
        # Date
        ws[f'A{row}'] = date_val.strftime('%d %b')
        apply_cell_style(ws[f'A{row}'], align_h='center')
        
        # Count
        ws[f'B{row}'] = int(data_row['unique_count'])
        apply_cell_style(ws[f'B{row}'], align_h='center')
        
        row += 1
    
    # Column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    
    # ---------------------------------------------------------
    # Create Bar Chart with Trendline
    # ---------------------------------------------------------
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.trendline import Trendline
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = None  # Remove chart title since we have cell title
    chart.y_axis.title = 'Prescriptions'
    chart.x_axis.title = 'Date'
    chart.height = 10  # Reduced height for more compact chart
    chart.width = 25
    # Remove legend as it's just one series
    chart.legend = None 
    
    # Data
    data = Reference(ws, min_col=2, min_row=3, max_row=row-1, max_col=2)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row-1)
    
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    
    # 1. Custom Bar Color (Dark Blue)
    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = COLORS['dark_blue'] # Solid Dark Blue
        
        # 2. Data Labels (Value Only - positioned above bars)
        from openpyxl.chart.label import DataLabelList
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True          # Show value
        s.dLbls.showCatName = False     # Hide category name (date)
        s.dLbls.showSerName = False     # Hide series name
        s.dLbls.showPercent = False     # Hide percent
        s.dLbls.showLegendKey = False   # Hide legend key
        s.dLbls.position = 'outEnd'     # Position above bars
        
        # 3. Add Linear Trendline (Light Grey, No Equation)
        tline = Trendline(trendlineType='linear')
        tline.spPr = GraphicalProperties(ln=LineProperties(solidFill="D3D3D3", w=25400)) # Light grey line
        tline.dispRSqr = False  # Hide R² value
        tline.dispEq = False    # Hide equation
        s.trendline = tline
    
    ws.add_chart(chart, "D3")
    
    print("Sheet 1: Prescription Trend created")

def create_workflow_prescription_trend_sheet(wb, df):
    """Create day-wise workflow bucket trend sheet with graph."""
    ws = wb.create_sheet("Workflow Rx Trend", 1)
    ws.merge_cells('A1:F1')
    ws['A1'] = "Daily Workflow Prescription Trend"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    headers = [
        'Date',
        'Gynaecology OPD',
        'Other OPD',
        'Unknown',
        'Total Prescriptions',
        'Total Label'
    ]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=i, value=h)
        apply_cell_style(c, bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    if df.empty:
        ws['A4'] = 'No data available for selected date range'
        apply_cell_style(ws['A4'], align_h='left')
        ws.column_dimensions['A'].width = 40
        return

    tdf = df.copy()
    tdf['created_date_ist'] = pd.to_datetime(tdf['created_date_ist'])
    for col in ['gynaecology_opd', 'other_opd', 'unknown_workflow']:
        tdf[col] = pd.to_numeric(tdf[col], errors='coerce').fillna(0).astype(int)
    tdf['total_prescriptions'] = (
        tdf['gynaecology_opd']
        + tdf['other_opd']
        + tdf['unknown_workflow']
    )

    row = 4
    for _, r in tdf.iterrows():
        ws[f'A{row}'] = r['created_date_ist'].strftime('%d-%b')
        ws[f'B{row}'] = int(r['gynaecology_opd'])
        ws[f'C{row}'] = int(r['other_opd'])
        ws[f'D{row}'] = int(r['unknown_workflow'])
        ws[f'E{row}'] = int(r['total_prescriptions'])
        ws[f'F{row}'] = f"{int(r['total_prescriptions'])}"
        for col in ['A', 'B', 'C', 'D', 'E', 'F']:
            apply_cell_style(ws[f'{col}{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 12

    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = None
    bar.y_axis.title = "Prescriptions"
    bar.height = 9
    bar.width = 22

    data = Reference(ws, min_col=2, min_row=3, max_col=4, max_row=row - 1)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)

    if len(bar.series) > 0:
        bar.series[0].graphicalProperties.solidFill = "4F81BD"
    if len(bar.series) > 1:
        bar.series[1].graphicalProperties.solidFill = "C0504D"
    if len(bar.series) > 2:
        bar.series[2].graphicalProperties.solidFill = "9BBB59"

    line = LineChart()
    line.y_axis.title = "Total"
    line.y_axis.axId = 200
    line.y_axis.crosses = "max"
    line_data = Reference(ws, min_col=5, min_row=3, max_col=5, max_row=row - 1)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(cats)
    if line.series:
        line.series[0].graphicalProperties.solidFill = "ED7D31"
        line.series[0].graphicalProperties.line.solidFill = "ED7D31"

    bar += line
    ws.add_chart(bar, "H3")

def create_manual_prescription_trend_sheet(wb, df, start_date, end_date):
    """Create Manual Prescription Upload sheet — same layout as Prescription Trend but excludes admin uploads."""
    ws = wb.create_sheet("Manual Prescription Upload")

    ws.merge_cells('A1:B1')
    title_cell = ws['A1']
    title_cell.value = "Manual Prescription Upload Trend"
    title_cell.font = Font(name='Calibri', size=16, bold=True, color='000000')
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    ws.row_dimensions[2].height = 10

    ws['A3'] = 'Date'
    ws['B3'] = 'Prescriptions'

    for col in ['A3', 'B3']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    row = 4
    for _, data_row in df.iterrows():
        date_val = pd.to_datetime(data_row['prescription_date'])

        ws[f'A{row}'] = date_val.strftime('%d %b')
        apply_cell_style(ws[f'A{row}'], align_h='center')

        ws[f'B{row}'] = int(data_row['unique_count'])
        apply_cell_style(ws[f'B{row}'], align_h='center')

        row += 1

    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20

    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.trendline import Trendline
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = None
    chart.y_axis.title = 'Prescriptions'
    chart.x_axis.title = 'Date'
    chart.height = 10
    chart.width = 25
    chart.legend = None

    data = Reference(ws, min_col=2, min_row=3, max_row=row - 1, max_col=2)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)

    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = COLORS['dark_blue']

        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.showCatName = False
        s.dLbls.showSerName = False
        s.dLbls.showPercent = False
        s.dLbls.showLegendKey = False
        s.dLbls.position = 'outEnd'

        tline = Trendline(trendlineType='linear')
        tline.spPr = GraphicalProperties(ln=LineProperties(solidFill="D3D3D3", w=25400))
        tline.dispRSqr = False
        tline.dispEq = False
        s.trendline = tline

    ws.add_chart(chart, "D3")

    print("Sheet: Manual Prescription Upload created")

def render_uploader_daywise_table(ws, daywise_df, start_row, start_date, end_date):
    """Render the uploader-wise day-wise prescription table on `ws` starting at
    `start_row`. Rows = uploaders (sorted by total desc), columns = dates,
    trailing Total column + Grand Total row. Returns the next free row index.

    `daywise_df` must have columns: upload_date, uploader, prescriptions_count.
    Used by both the Manual Upload and the Uploader Wise sheets so the layout
    stays identical."""
    row = start_row

    if daywise_df is None or daywise_df.empty:
        ws.cell(row=row, column=1, value='No day-wise data available.')
        apply_cell_style(ws.cell(row=row, column=1), align_h='left')
        return row + 1

    daywise_df = daywise_df.copy()
    daywise_df['upload_date'] = pd.to_datetime(daywise_df['upload_date'])
    dates = sorted(daywise_df['upload_date'].unique().tolist())

    # Pivot: rows = uploaders, columns = dates
    pivot = daywise_df.pivot_table(
        index='uploader', columns='upload_date',
        values='prescriptions_count', aggfunc='sum', fill_value=0
    ).reindex(columns=dates, fill_value=0)

    # Row totals per uploader, then sort uploaders by total descending
    pivot['__total__'] = pivot[dates].sum(axis=1)
    pivot = pivot.sort_values('__total__', ascending=False)
    uploaders = pivot.index.tolist()

    # ── Title bar ────────────────────────────────────────────────────────────
    total_pivot_cols = 1 + len(dates) + 1  # Uploader + dates + Total
    last_col = get_column_letter(total_pivot_cols)
    ws.merge_cells(f'A{row}:{last_col}{row}')
    ws[f'A{row}'] = (
        f"Uploader-wise Day-wise Prescription Count  |  "
        f"{start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}"
    )
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[row].height = 25
    row += 1

    # Header row: Uploader | date1 | date2 | ... | Total
    ws.cell(row=row, column=1, value='Uploader')
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    for col_idx, date in enumerate(dates, start=2):
        ws.cell(row=row, column=col_idx, value=pd.Timestamp(date).strftime('%d-%b'))
        apply_cell_style(ws.cell(row=row, column=col_idx), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    total_col_idx = 2 + len(dates)
    ws.cell(row=row, column=total_col_idx, value='Total')
    apply_cell_style(ws.cell(row=row, column=total_col_idx), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    row += 1

    # Data rows: one row per uploader
    col_totals = {pd.Timestamp(d): 0 for d in dates}
    for uploader in uploaders:
        ws.cell(row=row, column=1, value=str(uploader))
        apply_cell_style(ws.cell(row=row, column=1), align_h='center')
        row_total = 0
        for col_idx, date in enumerate(dates, start=2):
            val = int(pivot.loc[uploader, date])
            # Show a dash for zero, mirroring the reference layout
            ws.cell(row=row, column=col_idx, value=val if val else '-')
            apply_cell_style(ws.cell(row=row, column=col_idx), align_h='center')
            col_totals[pd.Timestamp(date)] += val
            row_total += val
        ws.cell(row=row, column=total_col_idx, value=row_total)
        apply_cell_style(ws.cell(row=row, column=total_col_idx), bg_color=COLORS['light_blue'], bold=True, align_h='center')
        row += 1

    # Grand total row
    ws.cell(row=row, column=1, value='Grand Total')
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    grand_total = 0
    for col_idx, date in enumerate(dates, start=2):
        ct = col_totals[pd.Timestamp(date)]
        ws.cell(row=row, column=col_idx, value=ct)
        apply_cell_style(ws.cell(row=row, column=col_idx), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        grand_total += ct
    ws.cell(row=row, column=total_col_idx, value=grand_total)
    apply_cell_style(ws.cell(row=row, column=total_col_idx), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1

    # Column widths (don't shrink A below what the summary table may need)
    ws.column_dimensions['A'].width = max(ws.column_dimensions['A'].width or 0, 24)
    ws.column_dimensions[get_column_letter(total_pivot_cols)].width = 12
    for col_idx in range(2, total_pivot_cols):
        ws.column_dimensions[get_column_letter(col_idx)].width = 11

    return row

def create_manual_uploader_sheet(wb, summary_df, daywise_df, start_date, end_date):
    """Sheet: uploader-wise summary table + day-wise uploader pivot, both excluding admin uploads."""
    ws = wb.create_sheet("Manual Upload - Uploader Wise")

    # ── Section 1: Summary header ────────────────────────────────────────────
    ws.merge_cells('A1:C1')
    ws['A1'] = f"Manual Prescription Upload – Uploader Wise ({start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')})"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[1].height = 25

    ws['A2'] = 'Uploader'
    ws['B2'] = 'Count'
    ws['C2'] = 'Distribution'
    for col in ['A2', 'B2', 'C2']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    total = int(summary_df['prescriptions_count'].sum()) if not summary_df.empty else 0

    row = 3
    for _, r in summary_df.iterrows():
        count = int(r['prescriptions_count'])
        dist = int((count / total * 100) + 0.5) if total else 0
        ws[f'A{row}'] = str(r['uploader'])
        ws[f'B{row}'] = count
        ws[f'C{row}'] = f"{dist}%"
        apply_cell_style(ws[f'A{row}'], align_h='left')
        apply_cell_style(ws[f'B{row}'], align_h='center')
        apply_cell_style(ws[f'C{row}'], align_h='center')
        row += 1

    # Grand total row
    ws[f'A{row}'] = 'Grand Total'
    ws[f'B{row}'] = total
    ws[f'C{row}'] = '100%'
    for col in ['A', 'B', 'C']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    row += 1

    # ── Section 2: Day-wise uploader table ───────────────────────────────────
    row += 1  # blank spacer row
    render_uploader_daywise_table(ws, daywise_df, row, start_date, end_date)

    print("Sheet: Manual Upload - Uploader Wise created")

def create_opportunities_sheet(wb, df, end_date, total_prescriptions):
    """Create Sheet 2: Opportunities Captured (using total_prescriptions)"""
    
    ws = wb.create_sheet("Opportunities Captured")
    
    # Title with date
    ws.merge_cells('A1:C1')
    title_cell = ws['A1']
    title_cell.value = f"Opportunities Captured - {end_date.strftime('%dth %b')}"
    apply_cell_style(title_cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], 
                    bold=True, align_h='center', align_v='center')
    ws.row_dimensions[1].height = 25
    
    # Headers
    ws['A2'] = 'Actionables'
    ws['B2'] = 'Count'
    ws['C2'] = 'Distribution'
    
    for col in ['A2', 'B2', 'C2']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    
    # Task type mapping
    task_type_mapping = {
        'ip_admission': 'IP Admission',
        'obstetrics': 'Obstetrics',
        'radiology_test': 'Radiology',
        'lab_test': 'Lab tests',
        'follow_up': 'OPD Follow up',
        'referral': 'Referral',
        'medication': 'Medication',
        'procedure': 'Procedure',
        'vaccination': 'Vaccination',
        'physiotherapy': 'Physiotherapy'
    }
    
    # Data rows
    row = 3
    for _, data_row in df.iterrows():
        task_type = data_row['task_type']
        count = int(data_row['count'])
        
        # Calculate distribution based on Total Prescriptions
        distribution = (count / total_prescriptions * 100) if total_prescriptions > 0 else 0
        
        # Actionable name
        ws[f'A{row}'] = task_type_mapping.get(task_type, task_type)
        apply_cell_style(ws[f'A{row}'], align_h='left')
        
        # Count
        ws[f'B{row}'] = count
        apply_cell_style(ws[f'B{row}'], align_h='center')
        
        # Distribution
        ws[f'C{row}'] = f"{int(distribution + 0.5)}%"
        apply_cell_style(ws[f'C{row}'], align_h='center')
        
        row += 1
    
    # Total row - Show Total Prescriptions instead of sum
    ws[f'A{row}'] = 'Total Patients'
    ws[f'B{row}'] = int(total_prescriptions)
    ws[f'C{row}'] = '100%' 
    
    for col in ['A', 'B', 'C']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    
    # Column widths
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15
    
    print("Sheet 2: Opportunities Captured created")

def create_opportunities_captured_detail_sheet(wb, detail_df, end_date, total_prescriptions):
    """Create extra detailed Opportunities Captured sheet."""
    ws = wb.create_sheet("Opportunities Captured Detail")

    ws.merge_cells("A1:E1")
    ws["A1"] = f"Opportunities Captured - {end_date.strftime('%d %b')}"
    apply_cell_style(ws["A1"], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    ws.merge_cells("A2:B2")
    ws["A2"] = "Total Prescriptions"
    ws.merge_cells("C2:E2")
    ws["C2"] = int(total_prescriptions)
    for c in ["A2", "B2", "C2", "D2", "E2"]:
        apply_cell_style(ws[c], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    headers = ["Actionables", "First Visit", "Multiple Visits", "Total", "Distribution"]
    for idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=idx, value=header)
        apply_cell_style(cell, bg_color=COLORS['light_blue'], bold=True, align_h='center')

    row = 4
    task_counts = Counter(detail_df['task_type']) if not detail_df.empty else Counter()

    # Obstetrics block
    obst_df = detail_df[detail_df['task_type'] == 'obstetrics'].copy() if not detail_df.empty else pd.DataFrame()
    obst_total = len(obst_df)
    if obst_total:
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 4, end_column=1)
        ws.cell(row=row, column=1, value="Obstetrics")
        apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['gray'], bold=True, align_h='center')

        trim_order = ["T1", "T2", "T3", "Others"]
        for i, trimester in enumerate(trim_order):
            r = row + i
            tdf = obst_df[obst_df['trimester'].apply(_normalize_trimester) == trimester]
            first_count = int((tdf['first_visit'] == True).sum())
            multiple_count = int((tdf['first_visit'] != True).sum())
            total_count = first_count + multiple_count
            ws.cell(row=r, column=2, value=trimester)
            ws.cell(row=r, column=3, value=first_count if first_count else "")
            ws.cell(row=r, column=4, value=multiple_count if multiple_count else "")
            ws.cell(row=r, column=5, value=f"{total_count} ({_pct_int(total_count, obst_total)}%)" if total_count else "0 (0%)")
            for col in range(2, 6):
                apply_cell_style(ws.cell(row=r, column=col), bg_color=COLORS['gray'], align_h='center')

        total_row = row + 4
        obst_first_total = int((obst_df['first_visit'] == True).sum())
        obst_multiple_total = int((obst_df['first_visit'] != True).sum())
        ws.cell(row=total_row, column=2, value="Total")
        ws.cell(row=total_row, column=3, value=obst_first_total if obst_first_total else "")
        ws.cell(row=total_row, column=4, value=obst_multiple_total if obst_multiple_total else "")
        ws.cell(row=total_row, column=5, value=f"{_pct_int(obst_total, total_prescriptions)}%")
        for col in range(2, 6):
            apply_cell_style(ws.cell(row=total_row, column=col), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
        apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['gray'], bold=True, align_h='center')
        row = total_row + 1

    # IP Admissions block
    ip_df = detail_df[detail_df['task_type'] == 'ip_admission'].copy() if not detail_df.empty else pd.DataFrame()
    ip_total = len(ip_df)
    if ip_total:
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 2, end_column=1)
        ws.cell(row=row, column=1, value="IP Admissions")
        apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['gray'], bold=True, align_h='center')

        for i, bucket in enumerate(["Medical Management", "Others"]):
            r = row + i
            bcount = int(
                ip_df.apply(
                    lambda x: _normalize_admission_bucket(x['admission_type'], x['admission_plan_type']),
                    axis=1
                ).eq(bucket).sum()
            )
            ws.cell(row=r, column=2, value=bucket)
            ws.cell(row=r, column=3, value="")
            ws.cell(row=r, column=4, value="")
            ws.cell(row=r, column=5, value=f"{bcount} ({_pct_int(bcount, ip_total)}%)" if bcount else "0 (0%)")
            for col in range(2, 6):
                apply_cell_style(ws.cell(row=r, column=col), bg_color=COLORS['gray'], align_h='center')

        total_row = row + 2
        ws.cell(row=total_row, column=2, value="Total")
        ws.cell(row=total_row, column=3, value="")
        ws.cell(row=total_row, column=4, value="")
        ws.cell(row=total_row, column=5, value=f"{_pct_int(ip_total, total_prescriptions)}%")
        for col in range(2, 6):
            apply_cell_style(ws.cell(row=total_row, column=col), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
        apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['gray'], bold=True, align_h='center')
        row = total_row + 1

    # Remaining actionables
    remaining = [
        ('Procedure', task_counts.get('procedure', 0)),
        ('Physiotherapy', task_counts.get('physiotherapy', 0)),
        ('Vaccination', task_counts.get('vaccination', 0)),
        ('Follow Up', task_counts.get('follow_up', 0)),
        ('Radiology', task_counts.get('radiology_test', 0)),
        ('Lab Tests', task_counts.get('lab_test', 0)),
        ('Referral', task_counts.get('referral', 0)),
        ('Medications', task_counts.get('medication', 0)),
    ]
    for label, count in remaining:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value="")
        ws.cell(row=row, column=3, value="")
        ws.cell(row=row, column=4, value=count if count else "")
        ws.cell(row=row, column=5, value=f"{_pct_int(count, total_prescriptions)}%")
        for col in range(1, 6):
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['gray'], align_h='center')
        row += 1

    widths = {"A": 28, "B": 20, "C": 18, "D": 16, "E": 14}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

def create_patient_engagement_sheet(
    wb,
    metrics,
    action_metrics,
    connected_pct,
    not_connected_pct,
    end_date,
    action_names,
    sheet_name="Patient Engagement",
    title_prefix="Patient Engagement Performance"
):
    """Create Sheet 3: Patient Engagement Performance with all actionables as columns"""
    
    ws = wb.create_sheet(sheet_name)
    
    # Row 1: Title with date
    total_columns = 2 + max(len(action_names), 1)
    last_col_letter = get_column_letter(total_columns)
    ws.merge_cells(f'A1:{last_col_letter}1')
    ws['A1'] = f"{title_prefix} ({end_date.strftime('%dth %b')})"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], 
                    bold=True, align_h='center', align_v='center')
    ws.row_dimensions[1].height = 25
    
    # Row 2: Empty
    row = 3
    
    # Overall headline metrics
    # Label spans A:B, Value spans C:E

    # Row 3: Unique Patient Outreach
    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:E{row}')
    ws[f'A{row}'] = 'Unique Patient Outreach'
    ws[f'C{row}'] = metrics['Unique Patient Outreach']
    apply_cell_style(ws[f'A{row}'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], align_h='center', bold=True)
    
    apply_cell_style(ws[f'B{row}'])
    apply_cell_style(ws[f'D{row}'])
    apply_cell_style(ws[f'E{row}'])
    row += 1
    
    # Row 4: Total Patient Educated (Connected) - Light Blue
    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:E{row}')
    ws[f'A{row}'] = 'Total Patient Educated (Connected)'
    ws[f'C{row}'] = f"{metrics['Total Patient Educated (Connected)']} ({connected_pct}%)"
    
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['light_blue'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], bg_color=COLORS['light_blue'], align_h='center', bold=True)
    
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_blue'])
    apply_cell_style(ws[f'D{row}'], bg_color=COLORS['light_blue'])
    apply_cell_style(ws[f'E{row}'], bg_color=COLORS['light_blue'])
    row += 1
    
    # Row 5: Not Connected - Peach
    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:E{row}')
    ws[f'A{row}'] = 'Not Connected'
    ws[f'C{row}'] = f"{metrics['Not Connected']} ({not_connected_pct}%)"
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['peach'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], bg_color=COLORS['peach'], align_h='center', bold=True)
    
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['peach'])
    apply_cell_style(ws[f'D{row}'], bg_color=COLORS['peach'])
    apply_cell_style(ws[f'E{row}'], bg_color=COLORS['peach'])
    row += 1
    
    # Row 7: Action Type Header (Dark Blue)
    # "Action Type" spans A:B
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Action Type'
    
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['dark_blue'])
    
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_name
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1
    
    # Row 8: Unique Patients Outreached
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Unique Patients Outreached\nby Actionable'
    apply_cell_style(ws[f'A{row}'], align_h='center')
    apply_cell_style(ws[f'B{row}'], align_h='center')
    
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Unique Patients Outreached', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], align_h='center')
    row += 1
    
    # Row 9: Unique Patients Educated (Light Blue)
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Unique Patients Educated (Connected)\nby Actionable'
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['light_blue'], align_h='center')
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_blue'])
    
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        val = action_metrics.get(action_name, {}).get('Unique Patients Educated (Connected)', 0)
        pct = action_metrics.get(action_name, {}).get('Connected %', 0)
        ws[f'{col_letter}{row}'] = f"{val} ({pct}%)"
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_blue'], align_h='center')
    row += 1
    
    # Row 10: Not Connected (Peach)
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Not Connected'
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['peach'], align_h='center')
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['peach'])
    
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        val = action_metrics.get(action_name, {}).get('Not Connected', 0)
        pct = action_metrics.get(action_name, {}).get('Not Connected %', 0)
        ws[f'{col_letter}{row}'] = f"{val} ({pct}%)"
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['peach'], align_h='center')
    row += 1
    
    # CONNECTED OPPORTUNITIES SECTION (Rows 11-15)
    start_row = row
    
    # Row 11: Completed (Light Green)
    ws[f'B{row}'] = 'Completed'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_green'], align_h='center', bold=True)
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Completed', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_green'], align_h='center')
    row += 1
    
    # Row 12: Bookings (Light Green)
    ws[f'B{row}'] = 'Bookings'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_green'], align_h='center', bold=True)
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Bookings', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_green'], align_h='center')
    row += 1
    
    # Row 13: Care Impact Rate (Dark Green)
    ws[f'B{row}'] = 'Care Impact\nRate'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['green'], font_color=COLORS['white'], bold=True, align_h='center')
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = f"{action_metrics.get(action_name, {}).get('Care Impact Rate', 0)}%"
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['green'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1
    
    # Row 14: Follow Up (Light Blue - per reference image)
    ws[f'B{row}'] = 'Follow Up'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_blue'], align_h='center')
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Follow Up', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_blue'], align_h='center')
    row += 1
    
    # Row 15: Not Interested (Red)
    ws[f'B{row}'] = 'Not Interested'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['red'], font_color=COLORS['white'], align_h='center', bold=True)
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Not Interested', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['red'], font_color=COLORS['white'], align_h='center')
    
    # Merge A column for "Connected Opportunities" now that we have the range
    ws.merge_cells(f'A{start_row}:A{row}')
    ws[f'A{start_row}'] = 'Connected\nOpportunities'
    apply_cell_style(ws[f'A{start_row}'], align_h='center', align_v='center', bold=True)
    
    row += 1
    
    # Row 16: Total Pending Opportunities (Orange)
    # Label spans A:B
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Total Pending Opportunities'
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['orange'], align_h='center', bold=True)
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['orange'])
    
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Pending Opportunities', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['orange'], align_h='center')
        
    # Column widths
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 25
    for idx in range(len(action_names)):
        ws.column_dimensions[get_column_letter(3 + idx)].width = 15
    
    print("Sheet 3: Patient Engagement created")

def create_ipd_admission_impact_sheet(wb, detail_df, start_date, end_date):
    """Create IP Admission impact/performance summary sheet."""
    ws = wb.create_sheet("Admission Impact P1")

    ws.merge_cells("A1:D1")
    ws["A1"] = f"Admission Impact & Performance so far: Part 1 ({start_date.strftime('%d %b')} - {end_date.strftime('%d %b')})"
    apply_cell_style(ws["A1"], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    headers = ["IPD Opportunities", "Count", "Distribution", "Notes"]
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=idx, value=h)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    ip_df = detail_df[detail_df['task_type'] == 'ip_admission'].copy() if not detail_df.empty else pd.DataFrame()
    if ip_df.empty:
        ws.merge_cells("A4:D4")
        ws["A4"] = "No IP admission opportunities found for selected date range."
        apply_cell_style(ws["A4"], align_h='left')
        ws.column_dimensions['A'].width = 46
        ws.column_dimensions['B'].width = 18
        ws.column_dimensions['C'].width = 16
        ws.column_dimensions['D'].width = 36
        return

    total = int(len(ip_df))
    status_counts = ip_df['status'].fillna('pending').value_counts().to_dict()

    admitted = int(status_counts.get('visited', 0))
    bookings = int(status_counts.get('booking', 0))
    follow_up = int(status_counts.get('follow_up', 0))
    insurance_pending = int(status_counts.get('insurance_loan_pending', 0))
    cost_help = int(status_counts.get('cost_help', 0))
    reports_dependency = int(status_counts.get('waiting_for_doctor_reports', 0))
    second_opinion = int(status_counts.get('second_opinion', 0))
    closed = int(status_counts.get('not_interested', 0))
    not_connected = int(status_counts.get('not_connected', 0))
    pending = int(status_counts.get('pending', 0))

    attempted = max(0, total - pending)
    connected = max(0, total - pending - not_connected)
    conversion = int((((admitted + bookings) / connected) * 100) + 0.5) if connected else 0

    rows = [
        ("Total Opportunities", total, "100%", ""),
        ("Attempted", attempted, f"{_pct_int(attempted, total)}%", ""),
        ("Connected", connected, f"{_pct_int(connected, attempted if attempted else total)}%", ""),
        ("Admitted", admitted, f"{_pct_int(admitted, connected)}%", ""),
        ("Future Bookings", bookings, f"{_pct_int(bookings, connected)}%", ""),
        ("Conversion ((Admitted + Bookings) / Connected)", f"{conversion}%", "", ""),
        ("Follow up", follow_up, f"{_pct_int(follow_up, connected)}%", ""),
        ("Insurance Loan Pending", insurance_pending, f"{_pct_int(insurance_pending, connected)}%", ""),
        ("Cost Help", cost_help, f"{_pct_int(cost_help, connected)}%", ""),
        ("Doctors / Reports Dependency", reports_dependency, f"{_pct_int(reports_dependency, connected)}%", ""),
        ("Second Opinion", second_opinion, f"{_pct_int(second_opinion, connected)}%", ""),
        ("Closed", closed, f"{_pct_int(closed, connected)}%", ""),
        ("Not Connected", not_connected, f"{_pct_int(not_connected, attempted if attempted else total)}%", ""),
        ("Pending", pending, f"{_pct_int(pending, total)}%", ""),
    ]

    row = 4
    for label, value, dist, notes in rows:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=value)
        ws.cell(row=row, column=3, value=dist)
        ws.cell(row=row, column=4, value=notes)

        bg = None
        font_color = COLORS['black']
        bold = False
        if label in {"Admitted", "Future Bookings"}:
            bg = COLORS['light_green']
        elif label.startswith("Conversion"):
            bg = COLORS['green']
            font_color = COLORS['white']
            bold = True
        elif label == "Closed":
            bg = COLORS['red']
            font_color = COLORS['white']
            bold = True
        elif label == "Pending":
            bg = 'E5EA7A'
        elif label == "Not Connected":
            bg = COLORS['peach']
        elif label in {"Follow up", "Insurance Loan Pending", "Cost Help", "Doctors / Reports Dependency", "Second Opinion"}:
            bg = COLORS['light_blue_2']

        apply_cell_style(ws.cell(row=row, column=1), bg_color=bg, font_color=font_color, bold=bold, align_h='center')
        apply_cell_style(ws.cell(row=row, column=2), bg_color=bg, font_color=font_color, bold=bold, align_h='center')
        apply_cell_style(ws.cell(row=row, column=3), bg_color=bg, font_color=font_color, bold=bold, align_h='center')
        apply_cell_style(ws.cell(row=row, column=4), bg_color=bg, font_color=font_color, bold=bold, align_h='left')
        row += 1

    ws.column_dimensions['A'].width = 44
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 38

    print("Sheet: Admission Impact P1 created")

def create_generic_distribution_sheet(wb, sheet_name, title, header1, rows, total,
                                       daywise_df=None, start_date=None, end_date=None):
    """Generic 3-column distribution table: label/count/distribution.

    If `daywise_df` (cols: upload_date, uploader, prescriptions_count) plus
    `start_date`/`end_date` are supplied, the uploader-wise day-wise table is
    appended below the summary, identical to the Manual Upload sheet."""
    ws = wb.create_sheet(sheet_name)
    ws.merge_cells('A1:C1')
    ws['A1'] = title
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    ws['A2'] = header1
    ws['B2'] = 'Count'
    ws['C2'] = 'Distribution'
    for col in ['A2', 'B2', 'C2']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    row = 3
    for label, count in rows:
        dist = int((count / total) * 100) if total else 0
        ws[f'A{row}'] = label
        ws[f'B{row}'] = int(count)
        ws[f'C{row}'] = f"{dist}%"
        apply_cell_style(ws[f'A{row}'], align_h='center')
        apply_cell_style(ws[f'B{row}'], align_h='center')
        apply_cell_style(ws[f'C{row}'], align_h='center')
        row += 1

    ws[f'A{row}'] = 'Grand Total'
    ws[f'B{row}'] = int(total)
    ws[f'C{row}'] = '100%'
    for col in ['A', 'B', 'C']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    row += 1

    ws.column_dimensions['A'].width = 32
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 16

    # ── Optional Section 2: day-wise uploader table ──────────────────────────
    if daywise_df is not None and start_date is not None and end_date is not None:
        row += 1  # blank spacer row
        render_uploader_daywise_table(ws, daywise_df, row, start_date, end_date)

def prepare_agent_summary(engagement_df):
    if engagement_df.empty:
        return pd.DataFrame(columns=['agent', 'outreach', 'connected', 'not_connected'])

    df = engagement_df.copy()
    df['agent'] = df['agent_first_name'].fillna('Unknown')
    df['call_status_norm'] = df['call_status'].apply(_normalize_call_status)
    latest = _build_latest_patient_scope(df, ['agent', 'patient_id'])
    connected_by_agent = (
        latest[latest['call_status_norm'] == 'connected']
          .groupby('agent')['patient_id'].nunique().reset_index(name='connected')
    )
    summary = latest.groupby('agent').agg(
        outreach=('patient_id', 'nunique')
    ).reset_index()
    summary = summary.merge(connected_by_agent, on='agent', how='left')
    summary['connected'] = summary['connected'].fillna(0).astype(int)
    summary['not_connected'] = summary['outreach'] - summary['connected']
    return summary.sort_values('outreach', ascending=False)

def _safe_pct(numerator, denominator):
    return int(((numerator / denominator) * 100) + 0.5) if denominator else 0

def _build_agent_wise_metrics(engagement_df):
    """Per-agent ARF metrics with patient attribution so the SUM across
    counsellors equals the ARF slide totals.

    Strategy:
      * Each patient is attributed to exactly ONE agent using the latest
        call (_build_latest_patient_scope). Outreach per agent is distinct
        patients attributed to that agent, so Σ outreach = ARF outreach.
      * Action-level outreach uses the same attribution but scoped to
        (patient, action_type) using the latest call for that action.
      * Connected / Completed / Bookings / Follow Up / Not Interested are
        defined globally (matching ARF's bucket logic on the full df),
        then assigned to the agent that owns that patient (or
        patient-action) via set intersection. This guarantees the sums
        match ARF exactly while preserving ARF's bucket definitions."""
    if engagement_df.empty:
        return {}

    action_key_to_name = {
        'ip_admission': 'Admission',
        'radiology_test': 'Radiology',
        'follow_up': 'Follow Up'
    }
    action_order = ['Admission', 'Radiology', 'Follow Up']

    df = engagement_df.copy()
    df['agent'] = df['agent_first_name'].fillna('Unknown')
    df['call_status_norm'] = df['call_status'].apply(_normalize_call_status)

    # --- Global ARF-matching sets (top-level, all action types) -------------
    global_outreach_patients = set(df['patient_id'].dropna().unique().tolist())
    global_connected_patients = set(
        df.loc[df['call_status_norm'] == 'connected', 'patient_id']
          .dropna().unique().tolist()
    )

    # --- Attribute each patient to ONE agent via latest call ----------------
    patient_owner = (
        _build_latest_patient_scope(df, ['patient_id'])[['patient_id', 'agent']]
        .drop_duplicates(subset=['patient_id'])
    )
    owner_by_patient = dict(zip(patient_owner['patient_id'], patient_owner['agent']))

    # --- Per-action global sets + per-action (patient -> agent) attribution --
    action_level_df = df[df['action_type'].isin(action_key_to_name.keys())].copy()
    action_level_df['action_name'] = action_level_df['action_type'].map(action_key_to_name)

    per_action = {}
    for action_name in action_order:
        a_df = action_level_df[action_level_df['action_name'] == action_name].copy()
        if a_df.empty:
            per_action[action_name] = {
                'outreach': set(), 'connected': set(),
                'visited': set(), 'booking': set(),
                'follow_up': set(), 'not_interested': set(),
                'owner_by_patient': {}
            }
            continue

        a_outreach = set(a_df['patient_id'].dropna().unique().tolist())
        connected_a_df = a_df[a_df['call_status_norm'] == 'connected'].copy()
        a_connected = set(connected_a_df['patient_id'].dropna().unique().tolist())

        connected_a_df['workflow_status_norm'] = connected_a_df['workflow_status'].apply(_normalize_call_reason)
        connected_a_df['workflow_secondary_status_norm'] = connected_a_df['workflow_secondary_status'].apply(_normalize_call_reason)

        visited_set = set(connected_a_df.loc[connected_a_df['workflow_status_norm'] == 'visited', 'patient_id'].dropna().unique().tolist())
        booking_set = set(connected_a_df.loc[connected_a_df['workflow_status_norm'] == 'booking', 'patient_id'].dropna().unique().tolist())
        not_interested_set = set(connected_a_df.loc[
            (connected_a_df['workflow_status_norm'] == 'not_interested') |
            (connected_a_df['workflow_secondary_status_norm'] == 'not_interested'),
            'patient_id'
        ].dropna().unique().tolist())
        # Follow Up = all connected minus visited, booking, not_interested
        follow_up_set = a_connected - visited_set - booking_set - not_interested_set

        latest_a = _build_latest_patient_scope(a_df, ['patient_id'])[['patient_id', 'agent']]\
            .drop_duplicates(subset=['patient_id'])
        a_owner = dict(zip(latest_a['patient_id'], latest_a['agent']))

        per_action[action_name] = {
            'outreach': a_outreach,
            'connected': a_connected,
            'visited': visited_set,
            'booking': booking_set,
            'follow_up': follow_up_set,
            'not_interested': not_interested_set,
            'owner_by_patient': a_owner
        }

    # --- Build per-agent metrics by slicing the global sets via attribution -
    agents = sorted({v for v in owner_by_patient.values() if v is not None})
    metrics_by_agent = {}
    for agent in agents:
        owned = {p for p, a in owner_by_patient.items() if a == agent}
        outreach = len(owned & global_outreach_patients)
        connected = len(owned & global_connected_patients)
        not_connected = max(0, outreach - connected)

        action_metrics = {}
        for action_name in action_order:
            pa = per_action[action_name]
            a_owned = {p for p, a in pa['owner_by_patient'].items() if a == agent}
            a_outreach = len(a_owned & pa['outreach'])
            a_connected = len(a_owned & pa['connected'])
            a_not_connected = max(0, a_outreach - a_connected)
            completed = len(a_owned & pa['visited'])
            bookings = len(a_owned & pa['booking'])
            follow_up = len(a_owned & pa['follow_up'])
            not_interested = len(a_owned & pa['not_interested'])
            care_impact_rate = _safe_pct(completed + bookings, a_connected)

            action_metrics[action_name] = {
                'outreach': a_outreach,
                'connected': a_connected,
                'not_connected': a_not_connected,
                'connected_pct': _safe_pct(a_connected, a_outreach),
                'not_connected_pct': _safe_pct(a_not_connected, a_outreach),
                'completed': completed,
                'bookings': bookings,
                'care_impact_rate': care_impact_rate,
                'follow_up': follow_up,
                'not_interested': not_interested
            }

        metrics_by_agent[agent] = {
            'outreach': outreach,
            'connected': connected,
            'not_connected': not_connected,
            'connected_pct': _safe_pct(connected, outreach),
            'not_connected_pct': _safe_pct(not_connected, outreach),
            'actions': action_metrics
        }

    # --- Global totals using COUNT(DISTINCT patient_id) across all counsellors -
    total_outreach = len(global_outreach_patients)
    total_connected = len(global_connected_patients)
    total_not_connected = max(0, total_outreach - total_connected)
    total_actions = {}
    for action_name in action_order:
        pa = per_action[action_name]
        a_out = len(pa['outreach'])
        a_conn = len(pa['connected'])
        a_not_conn = max(0, a_out - a_conn)
        a_completed = len(pa['visited'])
        a_bookings = len(pa['booking'])
        a_follow_up = len(pa['follow_up'])
        a_not_interested = len(pa['not_interested'])
        total_actions[action_name] = {
            'outreach': a_out,
            'connected': a_conn,
            'not_connected': a_not_conn,
            'connected_pct': _safe_pct(a_conn, a_out),
            'not_connected_pct': _safe_pct(a_not_conn, a_out),
            'completed': a_completed,
            'bookings': a_bookings,
            'care_impact_rate': _safe_pct(a_completed + a_bookings, a_conn),
            'follow_up': a_follow_up,
            'not_interested': a_not_interested
        }

    metrics_by_agent['__total__'] = {
        'outreach': total_outreach,
        'connected': total_connected,
        'not_connected': total_not_connected,
        'connected_pct': _safe_pct(total_connected, total_outreach),
        'not_connected_pct': _safe_pct(total_not_connected, total_outreach),
        'actions': total_actions
    }

    return metrics_by_agent

def create_agent_performance_sheet(wb, engagement_df, start_date, end_date):
    ws = wb.create_sheet("Agent Performance")
    agent_metrics = _build_agent_wise_metrics(engagement_df)

    # Separate the global total entry from per-agent entries
    total_metrics = agent_metrics.pop('__total__', None)
    agents = list(agent_metrics.keys())

    # Each counsellor occupies 3 cols; Total occupies 1 col at the end
    total_cols = 2 + (len(agents) * 3) + (1 if total_metrics else 0)

    if not agents:
        ws['A1'] = f"Patient Engagement Performance (counsellor-wise) ({start_date.strftime('%d %b')} - {end_date.strftime('%d %b')})"
        apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        ws['A3'] = 'No counsellor-wise engagement data found for selected date range.'
        apply_cell_style(ws['A3'], align_h='left')
        ws.column_dimensions['A'].width = 80
        return

    action_order = ['Admission', 'Radiology', 'Follow Up']
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws['A1'] = f"Patient Engagement Performance (counsellor-wise) ({start_date.strftime('%d %b')} - {end_date.strftime('%d %b')})"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    # Row 2: Counsellor header row
    row = 2
    ws['A2'] = 'Counsellor'
    apply_cell_style(ws['A2'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    col = 2
    for agent in agents:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 2)
        ws.cell(row=row, column=col).value = agent
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        apply_cell_style(ws.cell(row=row, column=col + 1), bg_color=COLORS['dark_blue'])
        apply_cell_style(ws.cell(row=row, column=col + 2), bg_color=COLORS['dark_blue'])
        col += 3
    if total_metrics:
        ws.cell(row=row, column=col).value = 'Total'
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    # Row 3: Unique Patients Outreached
    row = 3
    ws['A3'] = 'Unique Patients Outreached'
    apply_cell_style(ws['A3'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 2)
        m = agent_metrics[agent]
        ws.cell(row=row, column=col).value = m['outreach']
        apply_cell_style(ws.cell(row=row, column=col), align_h='center', bold=True)
        apply_cell_style(ws.cell(row=row, column=col + 1))
        apply_cell_style(ws.cell(row=row, column=col + 2))
        col += 3
    if total_metrics:
        ws.cell(row=row, column=col).value = total_metrics['outreach']
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['light_blue_2'], align_h='center', bold=True)

    # Row 4: Unique Patients Educated (Connected)
    row = 4
    ws['A4'] = 'Unique Patients Educated\n(Connected)'
    apply_cell_style(ws['A4'], bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 2)
        m = agent_metrics[agent]
        ws.cell(row=row, column=col).value = f"{m['connected']} ({m['connected_pct']}%)"
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
        apply_cell_style(ws.cell(row=row, column=col + 1), bg_color=COLORS['light_blue_2'])
        apply_cell_style(ws.cell(row=row, column=col + 2), bg_color=COLORS['light_blue_2'])
        col += 3
    if total_metrics:
        ws.cell(row=row, column=col).value = f"{total_metrics['connected']} ({total_metrics['connected_pct']}%)"
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['light_blue_2'], align_h='center', bold=True)

    # Row 5: Not Connected
    row = 5
    ws['A5'] = 'Not Connected'
    apply_cell_style(ws['A5'], bg_color=COLORS['peach'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 2)
        m = agent_metrics[agent]
        ws.cell(row=row, column=col).value = f"{m['not_connected']} ({m['not_connected_pct']}%)"
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['peach'], align_h='center', bold=True)
        apply_cell_style(ws.cell(row=row, column=col + 1), bg_color=COLORS['peach'])
        apply_cell_style(ws.cell(row=row, column=col + 2), bg_color=COLORS['peach'])
        col += 3
    if total_metrics:
        ws.cell(row=row, column=col).value = f"{total_metrics['not_connected']} ({total_metrics['not_connected_pct']}%)"
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['peach'], align_h='center', bold=True)

    # Row 6: Action Type header
    row = 6
    ws['A6'] = 'Action Type'
    apply_cell_style(ws['A6'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    col = 2
    for _ in agents:
        for action in action_order:
            ws.cell(row=row, column=col).value = action
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
            col += 1
    if total_metrics:
        for action in action_order:
            ws.cell(row=row, column=col).value = action
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
            col += 1

    # Row 7: Unique Patients Outreached by Actionable
    row = 7
    ws['A7'] = 'Unique Patients Outreached\nby Actionable'
    apply_cell_style(ws['A7'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        for action in action_order:
            ws.cell(row=row, column=col).value = agent_metrics[agent]['actions'][action]['outreach']
            apply_cell_style(ws.cell(row=row, column=col), align_h='center', bold=True)
            col += 1
    if total_metrics:
        for action in action_order:
            ws.cell(row=row, column=col).value = total_metrics['actions'][action]['outreach']
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
            col += 1

    # Row 8: Unique Patients Educated (Connected) by Actionable
    row = 8
    ws['A8'] = 'Unique Patients Educated\n(Connected)\nby Actionable'
    apply_cell_style(ws['A8'], bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        for action in action_order:
            am = agent_metrics[agent]['actions'][action]
            ws.cell(row=row, column=col).value = f"{am['connected']} ({am['connected_pct']}%)"
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
            col += 1
    if total_metrics:
        for action in action_order:
            am = total_metrics['actions'][action]
            ws.cell(row=row, column=col).value = f"{am['connected']} ({am['connected_pct']}%)"
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
            col += 1

    # Row 9: Not Connected by Actionable
    row = 9
    ws['A9'] = 'Not Connected'
    apply_cell_style(ws['A9'], bg_color=COLORS['peach'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        for action in action_order:
            am = agent_metrics[agent]['actions'][action]
            ws.cell(row=row, column=col).value = f"{am['not_connected']} ({am['not_connected_pct']}%)"
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['peach'], align_h='center', bold=True)
            col += 1
    if total_metrics:
        for action in action_order:
            am = total_metrics['actions'][action]
            ws.cell(row=row, column=col).value = f"{am['not_connected']} ({am['not_connected_pct']}%)"
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['peach'], align_h='center', bold=True)
            col += 1

    # Rows 10-14: Connected Opportunities breakdown
    ws['A10'] = 'Connected\nOpportunities'
    apply_cell_style(ws['A10'], align_h='center', align_v='center', bold=True)

    ws['B10'] = 'Completed'
    apply_cell_style(ws['B10'], bg_color=COLORS['light_green'], align_h='center', bold=True)
    ws['B11'] = 'Bookings'
    apply_cell_style(ws['B11'], bg_color=COLORS['light_green'], align_h='center', bold=True)
    ws['B12'] = 'Care Impact Rate'
    apply_cell_style(ws['B12'], bg_color=COLORS['green'], font_color=COLORS['white'], align_h='center', bold=True)
    ws['B13'] = 'Follow Up'
    apply_cell_style(ws['B13'], bg_color=COLORS['light_blue_2'], align_h='center', bold=True)
    ws['B14'] = 'Not Interested'
    apply_cell_style(ws['B14'], bg_color=COLORS['red'], font_color=COLORS['white'], align_h='center', bold=True)

    for r, key, color, is_pct, font_color in [
        (10, 'completed', COLORS['light_green'], False, COLORS['black']),
        (11, 'bookings', COLORS['light_green'], False, COLORS['black']),
        (12, 'care_impact_rate', COLORS['green'], True, COLORS['white']),
        (13, 'follow_up', COLORS['light_blue_2'], False, COLORS['black']),
        (14, 'not_interested', COLORS['red'], False, COLORS['white'])
    ]:
        col = 3
        for agent in agents:
            for action in action_order:
                value = agent_metrics[agent]['actions'][action][key]
                ws.cell(row=r, column=col).value = f"{value}%" if is_pct else value
                apply_cell_style(ws.cell(row=r, column=col), bg_color=color, font_color=font_color, align_h='center', bold=is_pct)
                col += 1
        if total_metrics:
            for action in action_order:
                value = total_metrics['actions'][action][key]
                ws.cell(row=r, column=col).value = f"{value}%" if is_pct else value
                apply_cell_style(ws.cell(row=r, column=col), bg_color=color, font_color=font_color, align_h='center', bold=is_pct)
                col += 1

    ws.merge_cells(start_row=10, start_column=1, end_row=14, end_column=1)
    apply_cell_style(ws['A10'], align_h='center', align_v='center', bold=True)

    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 18
    for c in range(2, total_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = 14

def create_avg_outreach_sheet(wb, engagement_df):
    ws = wb.create_sheet("Avg Outreach Daywise")
    ws.merge_cells('A1:D1')
    ws['A1'] = "Average Patient Outreached per Day per Counsellor"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    ws['A2'] = 'Date'
    ws['B2'] = 'Active Counsellors'
    ws['C2'] = 'Unique Patients Outreached'
    ws['D2'] = 'Average Outreached/Counsellor'
    for col in ['A2', 'B2', 'C2', 'D2']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    if engagement_df.empty:
        return

    # Dedup to one row per call first (remove action-level duplicates)
    day_df = engagement_df.drop_duplicates(subset=['call_history_id', 'patient_id']).copy()
    day_df['agent'] = day_df['agent_first_name'].fillna('Unknown')
    grouped = day_df.groupby('call_date').agg(
        active_counsellors=('agent', 'nunique'),
        outreach=('patient_id', 'nunique')
    ).reset_index().sort_values('call_date')
    grouped['avg'] = grouped.apply(lambda r: round(r['outreach'] / r['active_counsellors'], 2) if r['active_counsellors'] else 0, axis=1)

    row = 3
    for _, r in grouped.iterrows():
        ws[f'A{row}'] = pd.to_datetime(r['call_date']).strftime('%d-%b-%Y')
        ws[f'B{row}'] = int(r['active_counsellors'])
        ws[f'C{row}'] = int(r['outreach'])
        ws[f'D{row}'] = float(r['avg'])
        for col in ['A', 'B', 'C', 'D']:
            apply_cell_style(ws[f'{col}{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 26
    ws.column_dimensions['D'].width = 28

def create_ipd_advised_weekly_trend_sheet(wb, daily_df, start_date, end_date):
    """Create week-to-week IPD advised trend with avg % line."""
    ws = wb.create_sheet("IPD Weekly Trend")
    ws.merge_cells('A1:E1')

    if daily_df.empty:
        avg_pct = 0
    else:
        total_opd = int(daily_df['opd_count'].sum())
        total_ipd = int(daily_df['ipd_advised_count'].sum())
        avg_pct = int(round((total_ipd * 100 / total_opd), 0)) if total_opd else 0

    ws['A1'] = f"IPD advised week wise trend (avg {avg_pct}%)"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    headers = ['Week', 'OPD Count', 'IPD Advised Count', 'IPD Advised %']
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=i, value=h)
        apply_cell_style(c, bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    if daily_df.empty:
        ws['A4'] = 'No data available for selected date range'
        apply_cell_style(ws['A4'], align_h='left')
        ws.column_dimensions['A'].width = 40
        return

    tmp = daily_df.copy()
    tmp['visit_date_ist'] = pd.to_datetime(tmp['visit_date_ist']).dt.tz_localize(None)
    start_ts = pd.Timestamp(start_date)
    tmp['week_index'] = ((tmp['visit_date_ist'].dt.floor('D') - start_ts).dt.days // 7).clip(lower=0)
    tmp['week_start'] = start_ts + pd.to_timedelta(tmp['week_index'] * 7, unit='D')
    tmp['week_end'] = tmp['week_start'] + pd.to_timedelta(6, unit='D')

    weekly = tmp.groupby(['week_start', 'week_end'], as_index=False).agg(
        opd_count=('opd_count', 'sum'),
        ipd_advised_count=('ipd_advised_count', 'sum')
    ).sort_values('week_start')
    weekly['ipd_advised_pct'] = weekly.apply(
        lambda r: round((r['ipd_advised_count'] * 100.0 / r['opd_count']), 2) if r['opd_count'] else 0.0,
        axis=1
    )

    row = 4
    for _, r in weekly.iterrows():
        ws[f'A{row}'] = f"{r['week_start'].strftime('%b %d')} - {r['week_end'].strftime('%b %d')}"
        ws[f'B{row}'] = int(r['opd_count'])
        ws[f'C{row}'] = int(r['ipd_advised_count'])
        ws[f'D{row}'] = float(r['ipd_advised_pct'])
        ws[f'E{row}'] = f"{int(round(r['ipd_advised_pct'], 0))}%"
        for col in ['A', 'B', 'C', 'D', 'E']:
            apply_cell_style(ws[f'{col}{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 14

    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = None
    bar.y_axis.title = "Count"
    bar.height = 9
    bar.width = 20

    bar_data = Reference(ws, min_col=2, min_row=3, max_row=row - 1, max_col=3)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(cats)

    if len(bar.series) > 0:
        bar.series[0].graphicalProperties.solidFill = "5BC0DE"
    if len(bar.series) > 1:
        bar.series[1].graphicalProperties.solidFill = "ED7D31"

    line = LineChart()
    line.y_axis.title = "IPD Advised %"
    line.y_axis.axId = 200
    line.y_axis.crosses = "max"
    line_data = Reference(ws, min_col=4, min_row=3, max_row=row - 1, max_col=4)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(cats)
    if line.series:
        line.series[0].graphicalProperties.solidFill = "FFFFFF"
        line.series[0].graphicalProperties.line.solidFill = "FFFFFF"

    bar += line
    ws.add_chart(bar, "G3")

def create_department_ipd_advised_trend_sheet(wb, dept_df):
    """Create department-wise advised trend with count bars and advised % line."""
    ws = wb.create_sheet("Dept Advised Trend")
    ws.merge_cells('A1:E1')

    if dept_df.empty:
        avg_pct = 0
    else:
        total_opd = int(dept_df['opd_count'].sum())
        total_ipd = int(dept_df['ipd_advised_count'].sum())
        avg_pct = int(round((total_ipd * 100 / total_opd), 0)) if total_opd else 0

    ws['A1'] = f"Department wise advised trend (avg {avg_pct}%)"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    headers = ['Department', 'OPD Count', 'IPD Advised Count', 'IPD Advised %', 'IPD Advised % Label']
    for i, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=i, value=h)
        apply_cell_style(cell, bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    if dept_df.empty:
        ws['A4'] = 'No data available for selected date range'
        apply_cell_style(ws['A4'], align_h='left')
        ws.column_dimensions['A'].width = 40
        return

    ddf = dept_df.copy()
    ddf['department'] = ddf['department'].apply(_normalize_department_for_ipd_trend)
    ddf = ddf.groupby('department', as_index=False).agg(
        opd_count=('opd_count', 'sum'),
        ipd_advised_count=('ipd_advised_count', 'sum')
    )
    dept_order = [
        'Gastroenterology', 'Cardiology', 'Obstetrics & Gynaecology', 'Orthopaedics',
        'Endocrinology', 'General Surgery', 'Urology', 'ENT', 'Neurology',
        'Medicine', 'Ophthalmology', 'Dermatology', 'Neurosurgery', 'Dental',
        'CTVS', 'Nephrology', 'Oncology', 'Others'
    ]
    ddf['department'] = pd.Categorical(ddf['department'], categories=dept_order, ordered=True)
    ddf = ddf.sort_values(['department']).reset_index(drop=True)
    ddf['department'] = ddf['department'].astype(str)
    ddf['ipd_advised_pct'] = ddf.apply(
        lambda r: round((r['ipd_advised_count'] * 100.0 / r['opd_count']), 2) if r['opd_count'] else 0.0,
        axis=1
    )

    row = 4
    for _, r in ddf.iterrows():
        ws[f'A{row}'] = str(r['department'])
        ws[f'B{row}'] = int(r['opd_count'])
        ws[f'C{row}'] = int(r['ipd_advised_count'])
        ws[f'D{row}'] = float(r['ipd_advised_pct'])
        ws[f'E{row}'] = f"{int(round(r['ipd_advised_pct'], 0))}%"
        for col in ['A', 'B', 'C', 'D', 'E']:
            apply_cell_style(ws[f'{col}{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 16

    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = None
    bar.y_axis.title = "Count"
    bar.height = 9
    bar.width = 20
    bar_data = Reference(ws, min_col=2, min_row=3, max_row=row - 1, max_col=3)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(cats)
    if len(bar.series) > 0:
        bar.series[0].graphicalProperties.solidFill = "5BC0DE"
    if len(bar.series) > 1:
        bar.series[1].graphicalProperties.solidFill = "ED7D31"

    line = LineChart()
    line.y_axis.title = "IPD Advised %"
    line.y_axis.axId = 300
    line.y_axis.crosses = "max"
    line_data = Reference(ws, min_col=4, min_row=3, max_row=row - 1, max_col=4)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(cats)
    if line.series:
        line.series[0].graphicalProperties.solidFill = "FFFFFF"
        line.series[0].graphicalProperties.line.solidFill = "FFFFFF"

    bar += line
    ws.add_chart(bar, "G3")

def fetch_not_interested_patients(start_date, end_date, center_name=None):
    """Fetch unique patients marked not_interested in the date range.

    Source of truth is call_history (call_reason = 'not_interested').
    One row per unique patient — picks the latest NI call for that patient
    to determine agent name and remarks. Doctor / department come from the
    most recent patient_visit for that patient (center-filtered).
    """
    conn = None
    try:
        conn = get_db_connection()
        query = """
        WITH ni_calls AS (
            SELECT
                ch.id              AS call_history_id,
                ch.patient_id,
                ch.created_by_id,
                ch.remarks,
                ch.meta_data,
                ch.created_at,
                ROW_NUMBER() OVER (
                    PARTITION BY ch.patient_id
                    ORDER BY ch.created_at DESC
                ) AS rn
            FROM public.call_history ch
            WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
              AND ch.call_reason = 'not_interested'
        ),
        latest_ni AS (
            SELECT call_history_id, patient_id, created_by_id, remarks, meta_data
            FROM ni_calls
            WHERE rn = 1
        )
        SELECT
            p.client_uhid                                                AS uhid,
            p.name                                                       AS patient_name,
            COALESCE(NULLIF(TRIM(pv2.doctor_name), ''), '')              AS doctor,
            COALESCE(NULLIF(TRIM(pv2.department), ''), '')               AS department,
            COALESCE(NULLIF(TRIM(u.first_name), ''), u.email, 'Unknown') AS marked_by,
            COALESCE(ln.remarks, '')                                     AS remarks,
            COALESCE(act.task_type, '')                                  AS task_type,
            COALESCE(act.task_title, '')                                 AS task_title,
            COALESCE(act.task_description, '')                           AS task_description
        FROM latest_ni ln
        LEFT JOIN public.patients p
               ON p.id = ln.patient_id
        LEFT JOIN public.users u
               ON u.id = ln.created_by_id
        LEFT JOIN LATERAL (
            SELECT pv3.doctor_name, pv3.department
            FROM public.patient_visits pv3
            LEFT JOIN public.prescriptions pr3 ON pr3.id = pv3.prescription_id
            LEFT JOIN public.centers c3        ON c3.id  = pr3.center_id
            WHERE pv3.patient_id = ln.patient_id
              AND (%s IS NULL OR c3.name = %s)
            ORDER BY pv3.visit_date DESC
            LIMIT 1
        ) pv2 ON true
        LEFT JOIN LATERAL (
            -- Task(s) tied to the latest NI call, via meta_data->selected_actions.
            -- A single call can reference multiple actions; aggregate them so we
            -- keep one row per patient.
            SELECT
                string_agg(DISTINCT NULLIF(TRIM(va.action_type), ''), ', ')  AS task_type,
                string_agg(DISTINCT NULLIF(TRIM(va.title), ''), ' | ')       AS task_title,
                string_agg(DISTINCT NULLIF(TRIM(va.description), ''), ' | ') AS task_description
            FROM jsonb_array_elements_text(ln.meta_data->'selected_actions') AS sa(action_id)
            JOIN public.visits_actions va
              ON va.id::text = sa.action_id
            WHERE ln.meta_data ? 'selected_actions'
        ) act ON true
        ORDER BY p.name;
        """
        return pd.read_sql(
            query,
            conn,
            params=(start_date, end_date, center_name, center_name)
        )
    except Exception as e:
        print(f"Error fetching not-interested patients: {e}")
        return pd.DataFrame(columns=['uhid', 'patient_name', 'doctor', 'department',
                                     'marked_by', 'remarks',
                                     'task_type', 'task_title', 'task_description'])
    finally:
        if conn:
            conn.close()


def create_not_interested_sheet(wb, ni_df, start_date, end_date):
    """Create a sheet listing all not-interested patients for the date range."""
    ws = wb.create_sheet("Not Interested Patients")

    ws.merge_cells('A1:I1')
    ws['A1'] = f"Not Interested Patients ({start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')})"
    apply_cell_style(ws['A1'], bg_color=COLORS['red'], font_color=COLORS['white'], bold=True, align_h='center')
    ws.row_dimensions[1].height = 25

    headers = ['UHID', 'Patient Name', 'Doctor', 'Department', 'Marked By (Agent)', 'Remarks',
               'Task Type', 'Task Title', 'Task Description']
    col_widths = [18, 28, 28, 28, 22, 40, 22, 30, 45]
    for idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=2, column=idx, value=header)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        ws.column_dimensions[get_column_letter(idx)].width = width

    if ni_df.empty:
        ws.merge_cells('A3:I3')
        ws['A3'] = 'No not-interested patients found for selected date range.'
        apply_cell_style(ws['A3'], align_h='left')
        print("Sheet: Not Interested Patients created (no data)")
        return

    for row_idx, (_, r) in enumerate(ni_df.iterrows(), start=3):
        values = [
            str(r.get('uhid') or ''),
            str(r.get('patient_name') or ''),
            str(r.get('doctor') or ''),
            str(r.get('department') or ''),
            str(r.get('marked_by') or ''),
            str(r.get('remarks') or ''),
            ', '.join(
                t.strip().replace('_', ' ').title()
                for t in str(r.get('task_type') or '').split(',')
                if t.strip()
            ),
            str(r.get('task_title') or ''),
            str(r.get('task_description') or ''),
        ]
        bg = COLORS['light_blue'] if row_idx % 2 == 0 else None
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_cell_style(cell, bg_color=bg, align_h='left')

    ws.row_dimensions[2].height = 20
    print(f"Sheet: Not Interested Patients created ({len(ni_df)} rows)")


def create_weekly_attempts_trend_sheet(wb, engagement_df, start_date, end_date):
    """Create week-on-week average attempts/day trend from call history."""
    ws = wb.create_sheet("Weekly Attempts Trend")
    ws.merge_cells('A1:C1')

    if engagement_df.empty:
        avg_attempts = 0
    else:
        uniq_calls = engagement_df[['call_history_id', 'call_date']].dropna(subset=['call_history_id']).drop_duplicates()
        # Count actual days that had calls, not calendar days
        actual_days = uniq_calls['call_date'].nunique()
        avg_attempts = int(round(len(uniq_calls) / max(actual_days, 1), 0))

    ws['A1'] = f"Week-on-week average attempts / day trend (avg {avg_attempts} attempts/day)"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    ws['A3'] = 'Week'
    ws['B3'] = 'Avg Attempts/Day'
    ws['C3'] = 'Label'
    for col in ['A3', 'B3', 'C3']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    if engagement_df.empty:
        ws['A4'] = 'No attempts data available for selected date range'
        apply_cell_style(ws['A4'], align_h='left')
        ws.column_dimensions['A'].width = 45
        return

    calls = engagement_df[['call_history_id', 'call_date']].dropna(subset=['call_history_id']).drop_duplicates().copy()
    calls['call_date'] = pd.to_datetime(calls['call_date']).dt.tz_localize(None)
    daily = calls.groupby(calls['call_date'].dt.date)['call_history_id'].nunique().reset_index()
    daily.columns = ['call_date', 'attempts_count']
    daily['call_date'] = pd.to_datetime(daily['call_date'])

    start_ts = pd.Timestamp(start_date)
    end_ts = pd.Timestamp(end_date)
    daily['week_index'] = ((daily['call_date'].dt.floor('D') - start_ts).dt.days // 7).clip(lower=0)
    daily['week_start'] = start_ts + pd.to_timedelta(daily['week_index'] * 7, unit='D')
    daily['week_end'] = daily['week_start'] + pd.to_timedelta(6, unit='D')
    # Cap week_end to actual end_date
    daily['week_end'] = daily['week_end'].clip(upper=end_ts)

    weekly = daily.groupby(['week_start', 'week_end'], as_index=False).agg(
        total_attempts=('attempts_count', 'sum'),
        active_days=('call_date', 'nunique')
    ).sort_values('week_start')
    # Divide by actual days with data in that week, not always 7
    weekly['avg_attempts_per_day'] = (weekly['total_attempts'] / weekly['active_days']).round(0).astype(int)

    row = 4
    for _, r in weekly.iterrows():
        ws[f'A{row}'] = f"{r['week_start'].strftime('%b %d')} - {r['week_end'].strftime('%b %d')}"
        ws[f'B{row}'] = int(r['avg_attempts_per_day'])
        ws[f'C{row}'] = int(r['avg_attempts_per_day'])
        apply_cell_style(ws[f'A{row}'], align_h='center')
        apply_cell_style(ws[f'B{row}'], align_h='center')
        apply_cell_style(ws[f'C{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 12

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = None
    chart.y_axis.title = "Avg Attempts/Day"
    chart.height = 9
    chart.width = 20
    chart.legend = None

    data = Reference(ws, min_col=2, min_row=3, max_row=row - 1, max_col=2)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    if chart.series:
        chart.series[0].graphicalProperties.solidFill = COLORS['dark_blue']

    ws.add_chart(chart, "E3")

# ============================================================================
# MAIN FUNCTION
# ============================================================================

def main():
    """Main function to generate the MTD Analytics Report"""
    
    print("\n" + "="*80)
    print("MTD ANALYTICS REPORT GENERATOR")
    print("="*80 + "\n")
    
    # Get date range from user
    start_date, end_date, center_name = get_date_input()
    
    print("\nFetching data from database...\n")
    
    try:
        # 1. Fetch Daily Prescription Count (MTD: 1st of Month to End Date)
        print("1. Fetching prescription trend data (MTD)...")
        mtd_start_date = start_date.replace(day=1)
        prescription_df = fetch_daily_prescription_count(mtd_start_date, end_date, center_name)
        workflow_trend_df = fetch_daily_workflow_prescription_trend(start_date, end_date, center_name)
        manual_prescription_df = fetch_manual_prescription_count(mtd_start_date, end_date, center_name)
        manual_uploader_summary_df, manual_uploader_daywise_df = fetch_manual_uploader_wise(start_date, end_date, center_name)
        print(f"   Found {len(prescription_df)} days of prescription data (from {mtd_start_date.strftime('%d-%b')})")
        print(f"   Found {len(workflow_trend_df)} days of workflow trend data")
        print(f"   Found {len(manual_prescription_df)} days of manual prescription data (admin excluded)")
        print(f"   Found {len(manual_uploader_summary_df)} uploaders for manual uploader summary")
        
        # 2. Fetch Opportunities Count
        print("\n2. Fetching opportunities data...")
        opportunities_df = fetch_opportunities_count(start_date, end_date, center_name)
        opportunities_detail_df = fetch_opportunities_detail_rows(start_date, end_date, center_name)
        total_prescriptions = fetch_total_prescription_count(start_date, end_date, center_name)
        department_df = fetch_department_wise_uploads(start_date, end_date, center_name)
        uploader_df, uploader_daywise_df = fetch_agent_wise_uploads(start_date, end_date, center_name)
        print(f"   Found {len(opportunities_df)} opportunity types")
        print(f"   Total Prescriptions for Period: {total_prescriptions}")
        
        # 3. Fetch Patient Engagement Data
        print("\n3. Fetching patient engagement data...")
        engagement_df, pending_df = fetch_patient_engagement_data(start_date, end_date, center_name)
        engagement_topline_counts = fetch_patient_engagement_topline_counts(start_date, end_date, center_name)
        excl_admin_emails = ['admin@kalaam.com']
        excl_admin_engagement_df, excl_admin_pending_df = fetch_patient_engagement_data(
            start_date,
            end_date,
            center_name,
            exclude_emails=excl_admin_emails
        )
        excl_admin_topline_counts = fetch_patient_engagement_topline_counts(
            start_date,
            end_date,
            center_name,
            exclude_emails=excl_admin_emails
        )
        # Old-visit cohort: patients whose visit happened before June 2026,
        # engaged within the report range, admin excluded.
        OLD_VISIT_CUTOFF = '2026-06-01'
        old_visit_engagement_df, old_visit_pending_df = fetch_patient_engagement_data(
            start_date,
            end_date,
            center_name,
            exclude_emails=excl_admin_emails,
            visit_before=OLD_VISIT_CUTOFF
        )
        old_visit_topline_counts = fetch_patient_engagement_topline_counts(
            start_date,
            end_date,
            center_name,
            exclude_emails=excl_admin_emails,
            visit_before=OLD_VISIT_CUTOFF
        )
        print(f"   Found {len(engagement_df)} engagement records")
        print(f"   Found {len(excl_admin_engagement_df)} engagement records (admin excluded)")
        print(f"   Found {len(old_visit_engagement_df)} engagement records (visit < {OLD_VISIT_CUTOFF}, admin excluded)")
        print(
            f"   Topline (SQL distinct): outreach={engagement_topline_counts['patients_outreached']}, "
            f"connected={engagement_topline_counts['connected']}, "
            f"completed={engagement_topline_counts['completed']}, "
            f"bookings={engagement_topline_counts['bookings']}"
        )

        print("\n4. Fetching IPD advised daily counts...")
        ipd_daily_df = fetch_daily_ipd_advised_counts(start_date, end_date, center_name)
        print(f"   Found {len(ipd_daily_df)} days of IPD trend data")

        print("\n5. Fetching department-wise advised counts...")
        department_ipd_df = fetch_department_ipd_advised_counts(start_date, end_date, center_name)
        print(f"   Found {len(department_ipd_df)} departments for advised trend")

        print("\n6. Fetching not-interested patients...")
        not_interested_df = fetch_not_interested_patients(start_date, end_date, center_name)
        print(f"   Found {len(not_interested_df)} not-interested patients")
        
        # Calculate patient engagement metrics
        print("\nCalculating patient engagement metrics...")
        metrics, action_metrics, connected_pct, not_connected_pct, action_names = calculate_patient_engagement_metrics(
            engagement_df, pending_df, start_date, end_date, topline_counts=engagement_topline_counts
        )
        excl_admin_metrics, excl_admin_action_metrics, excl_admin_connected_pct, excl_admin_not_connected_pct, excl_admin_action_names = calculate_patient_engagement_metrics(
            excl_admin_engagement_df, excl_admin_pending_df, start_date, end_date, topline_counts=excl_admin_topline_counts
        )
        old_visit_metrics, old_visit_action_metrics, old_visit_connected_pct, old_visit_not_connected_pct, old_visit_action_names = calculate_patient_engagement_metrics(
            old_visit_engagement_df, old_visit_pending_df, start_date, end_date, topline_counts=old_visit_topline_counts
        )
        print("   Metrics calculated")
        
        # Create Excel Workbook
        print("\nCreating Excel report...\n")
        wb = Workbook()
        
        # Remove default sheet
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])
        
        # Create sheets
        create_prescription_trend_sheet(wb, prescription_df, mtd_start_date, end_date)
        create_workflow_prescription_trend_sheet(wb, workflow_trend_df)
        create_manual_prescription_trend_sheet(wb, manual_prescription_df, mtd_start_date, end_date)
        create_manual_uploader_sheet(wb, manual_uploader_summary_df, manual_uploader_daywise_df, start_date, end_date)
        dept_normalized = department_df.copy()
        dept_normalized['department'] = dept_normalized['department'].apply(
            lambda v: _normalize_department_for_ipd_trend(v) if pd.notna(v) else "(Blank)"
        )
        dept_normalized = (
            dept_normalized.groupby('department', as_index=False)['prescriptions_count']
            .sum()
            .sort_values('prescriptions_count', ascending=False)
        )
        create_generic_distribution_sheet(
            wb,
            "Department Trend",
            f"Prescription Upload Trend : {end_date.strftime('%d/%m/%Y')}    Total : {total_prescriptions}",
            "Department",
            [(str(r['department']), int(r['prescriptions_count'])) for _, r in dept_normalized.iterrows()],
            total_prescriptions
        )
        create_opportunities_sheet(wb, opportunities_df, end_date, total_prescriptions)
        create_opportunities_captured_detail_sheet(wb, opportunities_detail_df, end_date, total_prescriptions)
        create_patient_engagement_sheet(wb, metrics, action_metrics, connected_pct, not_connected_pct, end_date, action_names)
        create_patient_engagement_sheet(
            wb,
            excl_admin_metrics,
            excl_admin_action_metrics,
            excl_admin_connected_pct,
            excl_admin_not_connected_pct,
            end_date,
            excl_admin_action_names,
            sheet_name="Excl Admin Patient Engagement",
            title_prefix="Excluded Admin Patient Engagement Performance"
        )
        create_patient_engagement_sheet(
            wb,
            old_visit_metrics,
            old_visit_action_metrics,
            old_visit_connected_pct,
            old_visit_not_connected_pct,
            end_date,
            old_visit_action_names,
            sheet_name="Old Visit Patient Engagement",
            title_prefix="Patient Engagement Performance (Visit before June 2026, Excl Admin)"
        )
        create_patient_engagement_sheet(
            wb,
            metrics,
            action_metrics,
            connected_pct,
            not_connected_pct,
            end_date,
            ['Admission', 'Radiology', 'Follow Up'],
            sheet_name="Patient Engagement ARF",
            title_prefix="Patient Engagement Performance"
        )
        create_ipd_admission_impact_sheet(wb, opportunities_detail_df, start_date, end_date)
        create_agent_performance_sheet(wb, engagement_df, start_date, end_date)
        create_generic_distribution_sheet(
            wb,
            "Uploader Wise",
            "Uploader Performance",
            "Uploader",
            [(str(r['uploader']), int(r['prescriptions_count'])) for _, r in uploader_df.iterrows()],
            total_prescriptions,
            daywise_df=uploader_daywise_df,
            start_date=start_date,
            end_date=end_date
        )
        create_avg_outreach_sheet(wb, engagement_df)
        create_ipd_advised_weekly_trend_sheet(wb, ipd_daily_df, start_date, end_date)
        create_department_ipd_advised_trend_sheet(wb, department_ipd_df)
        create_weekly_attempts_trend_sheet(wb, engagement_df, start_date, end_date)
        create_not_interested_sheet(wb, not_interested_df, start_date, end_date)

        # Save workbook with retry logic
        filename = f"Daily_Analytics_Report_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx"
        filepath = os.path.join(os.getcwd(), filename)
        
        try:
            wb.save(filepath)
            print(f"\n{'='*80}")
            print("REPORT GENERATED SUCCESSFULLY!")
            print(f"{'='*80}")
            print(f"\nFile saved: {filepath}")
        except PermissionError:
            # If file is open, try adding a timestamp
            print(f"\nWarning: Could not save to {filename} because it is open.")
            print("   Trying to save with timestamp...")
            
            timestamp = datetime.now().strftime("%H%M%S")
            filename = f"Daily_Analytics_Report_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx"
            filepath = os.path.join(os.getcwd(), filename)
            
            wb.save(filepath)
            print(f"\n{'='*80}")
            print("REPORT GENERATED SUCCESSFULLY! (Saved as new copy)")
            print(f"{'='*80}")
            print(f"\nFile saved: {filepath}")
        
        print(f"Date Range: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
        print(f"\n{'='*80}\n")
        
    except Exception as e:
        print(f"\nAn error occurred: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    import warnings
    # Suppress pandas/SQLAlchemy warnings
    warnings.filterwarnings('ignore', category=UserWarning, module='pandas')
    main()
