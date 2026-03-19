r"""
Daily Analytics Report Generator
Generates an Excel report with:
1. Daily Prescription Upload Trend (MTD)
2. Opportunities Captured
3. Patient Engagement Performance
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

ACTION_NAME_MAPPING = {
    'ip_admission': 'Admission',
    'vaccination': 'Vaccination',
    'radiology_test': 'Radiology',
    'lab_test': 'Lab Test',
    'follow_up': 'Follow Up',
    'obstetrics': 'Obstetrics'
}

def get_db_connection(db_name_override=None):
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
            'database': db_name_override or os.getenv('DB_NAME'),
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
                
            center_name = None
            print(f"\nFetching data from: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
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

def fetch_daily_prescription_count(start_date, end_date, center_name=None, db_name=None):
    """Fetch daily prescription counts for the date range"""
    conn = None
    try:
        conn = get_db_connection(db_name)
        
        query = """
            SELECT 
                DATE(p.created_at) as prescription_date,
                COUNT(DISTINCT p.id) as unique_count
            FROM public.prescriptions p
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE 
                DATE(p.created_at) >= %s
                AND DATE(p.created_at) <= %s
                AND (%s IS NULL OR c.name = %s)
            GROUP BY DATE(p.created_at)
            ORDER BY DATE(p.created_at) ASC;
        """
        
        df = pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
        return df
        
    except Exception as e:
        print(f"Error fetching prescription data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def fetch_daily_workflow_prescription_trend(start_date, end_date, center_name=None):
    """Fetch day-wise workflow prescription buckets for selected IST date range."""
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
        query = """
            WITH base AS (
                SELECT
                    (p.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date AS created_date_ist,
                    LOWER(COALESCE(NULLIF(TRIM(p.form_data->>'workflow_code'), ''), 'unknown')) AS workflow_code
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
                COUNT(CASE WHEN workflow_code = 'upload_gynae_obs_workflow' THEN 1 END) AS obs_prescriptions,
                COUNT(CASE WHEN workflow_code = 'gynae_workflow' THEN 1 END) AS gynaec_prescriptions,
                COUNT(CASE WHEN workflow_code = 'upload_prescription_workflow' THEN 1 END) AS paediatric_prescriptions,
                COUNT(CASE WHEN workflow_code IN ('ipd', 'opd', 'ipd_workflow', 'opd_workflow') THEN 1 END) AS other_opd_prescriptions
            FROM base
            GROUP BY created_date_ist
            ORDER BY created_date_ist ASC;
        """
        return pd.read_sql(query, conn, params=(start_datetime, end_datetime, center_name, center_name))
    finally:
        if conn:
            conn.close()

def fetch_total_prescription_count(start_date, end_date, center_name=None, db_name=None):
    """Fetch total prescription count for the date range (Inclusive)"""
    conn = None
    try:
        conn = get_db_connection(db_name)
        query = """
            SELECT COUNT(p.id)
            FROM public.prescriptions p
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE 
                DATE(p.created_at) >= %s
                AND DATE(p.created_at) <= %s
                AND (%s IS NULL OR c.name = %s);
        """
        # Note: Using <= end_date to be inclusive, matching the opportunities logic
        cur = conn.cursor()
        cur.execute(query, (start_date, end_date, center_name, center_name))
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
    """Fetch uploader-wise prescription count sorted descending"""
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
        return pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
    finally:
        if conn:
            conn.close()

def fetch_opportunities_count(start_date, end_date, center_name=None, db_name=None):
    """Fetch opportunities breakdown by action type"""
    conn = None
    try:
        conn = get_db_connection(db_name)
        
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
                'medication'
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
                'medication'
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
                'medication'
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
                'medication'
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
    if "uro" in norm:
        return "Urology"
    if "ent" in norm or "oto rhino" in norm or "laryngo" in norm:
        return "ENT"
    if "neuro surgery" in norm or "neurosurgery" in norm:
        return "Neurosurgery"
    if "neuro" in norm:
        return "Neurology"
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

def fetch_patient_engagement_data(start_date, end_date, center_name=None, user_emails=None, db_name=None):
    """Fetch patient engagement metrics"""
    conn = None
    try:
        conn = get_db_connection(db_name)
        normalized_user_emails = [str(email).strip().lower() for email in (user_emails or []) if str(email).strip()]
        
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
            va.visit_id,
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
        
        ORDER BY
            ch.patient_id,
            ch.id,
            sa.action_id
        """
        
        df = pd.read_sql(
            query,
            conn,
            params=(start_date, end_date, center_name, center_name, normalized_user_emails, normalized_user_emails)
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
        WHERE (%s IS NULL OR c.name = %s)
          AND (
                COALESCE(array_length(%s::text[], 1), 0) = 0
                OR LOWER(COALESCE(u.email, '')) = ANY(%s::text[])
          )
        """
        
        pending_df = pd.read_sql(
            pending_query,
            conn,
            params=(center_name, center_name, normalized_user_emails, normalized_user_emails)
        )
        
        return df, pending_df
        
    except Exception as e:
        print(f"Error fetching patient engagement data: {e}")
        raise
    finally:
        if conn:
            conn.close()

def calculate_patient_engagement_metrics(df, pending_df, start_date, end_date):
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
    preferred_order = ['ip_admission', 'vaccination', 'radiology_test', 'lab_test', 'follow_up', 'obstetrics']
    present_actions = [a for a in df['action_type'].dropna().unique().tolist() if a]
    remaining_actions = sorted([a for a in present_actions if a not in preferred_order])
    action_keys = [a for a in preferred_order if a in present_actions] + remaining_actions

    action_name_mapping = {
        'ip_admission': 'Admission',
        'vaccination': 'Vaccination',
        'radiology_test': 'Radiology',
        'lab_test': 'Lab Test',
        'follow_up': 'Follow Up',
        'obstetrics': 'Obstetrics'
    }

    def format_action_name(action_key):
        if action_key in action_name_mapping:
            return action_name_mapping[action_key]
        return action_key.replace('_', ' ').title()
    
    metrics = {}
    
    patient_latest_df = _build_latest_patient_scope(df, ['patient_id'])
    action_level_df = df[df['action_type'].notna()].copy()
    action_latest_df = _build_latest_patient_scope(action_level_df, ['patient_id', 'action_type'])

    # 1. Total Opportunities
    metrics['Total Opportunities'] = int(action_latest_df['patient_id'].nunique())
    
    # 2. Unique Patient Outreach
    # SQL-equivalent logic:
    # COUNT(DISTINCT patient_id) FROM call_history
    # WHERE created_at in selected range
    metrics['Unique Patient Outreach'] = int(df['patient_id'].nunique())
    
    # 3. Total Patient Educated (Connected)
    # SQL-equivalent logic:
    # COUNT(DISTINCT patient_id) FROM call_history
    # WHERE created_at in selected range AND call_status = 'connected'
    total_connected = int(
        df[df['call_status_norm'] == 'connected']['patient_id'].nunique()
    )
    metrics['Total Patient Educated (Connected)'] = total_connected
    
    # 4. Not Connected
    total_outreach = metrics['Unique Patient Outreach']
    metrics['Not Connected'] = total_outreach - total_connected
    
    # Calculate percentage
    connected_pct = (total_connected / total_outreach * 100) if total_outreach > 0 else 0
    not_connected_pct = 100 - connected_pct
    
    # Action type wise metrics
    action_metrics = {}

    action_names = []

    # Build actionable final status for CONNECTED calls only, using selected_actions -> visits_actions mapping.
    # Reference logic mirrors:
    # 1) map workflow status to business status
    # 2) apply priority
    # 3) pick best per (visit_id, action_type)
    # 4) collapse some statuses to final follow_up bucket
    connected_actions_df = action_level_df[
        (action_level_df['call_status_norm'] == 'connected') &
        (action_level_df['visit_id'].notna())
    ].copy()

    def _status_priority(workflow_status, workflow_secondary_status):
        ws = str(workflow_status or '').strip().lower()
        wss = str(workflow_secondary_status or '').strip().lower()
        if ws == 'visited':
            return 'visited', 1
        if ws == 'booking':
            return 'booking', 2
        if ws == 'cost_help':
            return 'cost_help', 3
        if ws == 'insurance_loan_pending':
            return 'insurance_loan_pending', 4
        if ws == 'waiting_for_doctor_reports':
            return 'waiting_for_doctor_reports', 5
        if ws == 'fitness_awaited':
            return 'fitness_awaited', 6
        if ws == 'on_medications':
            return 'on_medications', 7
        if ws == 'second_opinion':
            return 'second_opinion', 8
        if ws == 'follow_up':
            return 'follow_up', 9
        if ws == 'not_interested':
            return 'not_interested', 10
        if ws == 'new' and wss == 'couldnt_reach':
            return 'not_connected', 11
        return 'pending', 12

    if not connected_actions_df.empty:
        connected_actions_df['action_created_at_ts'] = pd.to_datetime(
            connected_actions_df['action_created_at'],
            utc=True,
            errors='coerce'
        )
        connected_actions_df['visit_id'] = connected_actions_df['visit_id'].astype(str)
        status_priority_pairs = connected_actions_df.apply(
            lambda r: _status_priority(r.get('workflow_status'), r.get('workflow_secondary_status')),
            axis=1
        )
        connected_actions_df['status_mapped'] = [x[0] for x in status_priority_pairs]
        connected_actions_df['priority'] = [x[1] for x in status_priority_pairs]
        connected_actions_df = connected_actions_df.sort_values(
            ['visit_id', 'action_type', 'priority', 'action_created_at_ts'],
            ascending=[True, True, True, False]
        )
        connected_actions_df = connected_actions_df.drop_duplicates(
            subset=['visit_id', 'action_type'],
            keep='first'
        )
        connected_actions_df['final_status'] = connected_actions_df['status_mapped'].apply(
            lambda s: 'follow_up' if s in {
                'cost_help',
                'insurance_loan_pending',
                'waiting_for_doctor_reports',
                'fitness_awaited',
                'on_medications',
                'second_opinion'
            } else s
        )

    for action_key in action_keys:
        action_name = format_action_name(action_key)
        action_names.append(action_name)
        action_df = action_level_df[action_level_df['action_type'] == action_key].copy()
        
        # Unique patients outreached from call_history-selected actions in date range.
        unique_outreach = int(action_df['patient_id'].nunique())
        
        action_connected_df = connected_actions_df[connected_actions_df['action_type'] == action_key].copy() \
            if not connected_actions_df.empty else pd.DataFrame()
        unique_connected = int(action_connected_df['patient_id'].nunique()) if not action_connected_df.empty else 0
        
        # Not connected
        unique_not_connected = max(0, unique_outreach - unique_connected)
        
        completed = int(action_connected_df[action_connected_df['final_status'] == 'visited']['patient_id'].nunique()) if not action_connected_df.empty else 0
        bookings = int(action_connected_df[action_connected_df['final_status'] == 'booking']['patient_id'].nunique()) if not action_connected_df.empty else 0
        follow_up = int(action_connected_df[action_connected_df['final_status'] == 'follow_up']['patient_id'].nunique()) if not action_connected_df.empty else 0
        not_interested = int(action_connected_df[action_connected_df['final_status'] == 'not_interested']['patient_id'].nunique()) if not action_connected_df.empty else 0
        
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

def get_ordinal_date_str(date_val):
    """Helper to format dates like '2nd Mar' to match requested graphs"""
    n = date_val.day
    if 11 <= (n % 100) <= 13:
        ordinal = f"{n}th"
    else:
        ordinal = f"{n}" + {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')
    return f"{ordinal} {date_val.strftime('%b')}"

def create_prescription_trend_sheet(wb, df, start_date, end_date):
    """Create Sheet 1: Daily Prescription Upload Trend (Clean Bar Chart with Trendline)"""
    
    ws = wb.create_sheet("Prescription Trend", 0)
    
    # Title - Bold and Larger Font (Cell)
    ws.merge_cells('A1:B1')
    title_cell = ws['A1']
    title_cell.value = "Daily Prescription Upload Trend"
    title_cell.font = Font(name='Calibri', size=16, bold=True, color='000000')
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    # Add empty row for spacing
    ws.row_dimensions[2].height = 10
    
    # Headers
    ws['A3'] = 'Date'
    ws['B3'] = 'Prescriptions'
    
    for col in ['A3', 'B3']:
        apply_cell_style(ws[col], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    
    # Data
    row = 4
    if df.empty:
        ws[f'A{row}'] = "No Data"
        ws[f'B{row}'] = 0
        apply_cell_style(ws[f'A{row}'])
        apply_cell_style(ws[f'B{row}'])
        row += 1
    else:
        for _, data_row in df.iterrows():
            date_val = pd.to_datetime(data_row['prescription_date'])
            ws[f'A{row}'] = date_val.strftime('%d-%b')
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
    from openpyxl.chart.title import Title
    from openpyxl.chart.text import RichText, Text
    from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, RegularTextRun
    
    chart = BarChart()
    chart.type = "col"
    chart.style = 10  # Use default robust style to prevent axis bugs
    
    # Large, Bold Chart Title Top
    cp = CharacterProperties(sz=1800, b=True, solidFill="000000") # 18pt bold font
    rt = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(t="Daily Prescription Upload Trend")])])
    chart.title = Title(tx=Text(rich=rt))
    
    # Remove standard axis titles
    chart.y_axis.title = None
    chart.x_axis.title = None
    chart.x_axis.tickLblPos = "nextTo"
    chart.x_axis.majorTickMark = "out"
    chart.x_axis.minorTickMark = "none"
    chart.x_axis.crosses = "min"
    chart.y_axis.crosses = "autoZero"
    chart.x_axis.delete = False
    
    # Force visible category labels on X-axis.
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1

    # Adjust chart dimensions
    chart.height = 12
    chart.width = 28
    
    # Remove legend as it's just one series
    chart.legend = None 
    
    # Data
    data = Reference(ws, min_col=2, min_row=3, max_row=row-1, max_col=2)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row-1)
    
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    
    # Gap width to make bars appropriately thick
    chart.gapWidth = 100
    chart.overlap = 0
    
    # 1. Custom Bar Color (Dark Blue) with Black Outline
    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = "0B5394" # Distinctive blue color
        s.graphicalProperties.line.solidFill = "000000" # Black outline for the bars
        s.graphicalProperties.line.w = 12700
        
        # 2. Data Labels (Value Only - positioned above bars)
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True          # Show value
        s.dLbls.showCatName = False     # Hide category name (date)
        s.dLbls.showSerName = False     # Hide series name
        s.dLbls.showPercent = False     # Hide percent
        s.dLbls.showLegendKey = False   # Hide legend key
        s.dLbls.position = 'outEnd'     # Position above bars
        
        # 3. Add Linear Trendline (Light Blue, No Equation)
        tline = Trendline(trendlineType='linear')
        tline.spPr = GraphicalProperties(ln=LineProperties(solidFill="B4C7E7", w=25400)) # Light blue trending line
        tline.dispRSqr = False  # Hide R² value
        tline.dispEq = False    # Hide equation
        s.trendline = tline
    
    ws.add_chart(chart, "D2")
    
    print("Sheet 1: Prescription Trend created")

def create_workflow_prescription_trend_sheet(wb, df):
    """Create day-wise workflow bucket trend sheet with graph."""
    ws = wb.create_sheet("Workflow Rx Trend", 1)
    ws.merge_cells('A1:G1')
    ws['A1'] = "Daily Workflow Prescription Trend"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    headers = [
        'Date',
        'Obs Prescriptions',
        'Gynaec Prescriptions',
        'Paediatric Prescriptions',
        'Other OPD Prescriptions',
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
    for col in ['obs_prescriptions', 'gynaec_prescriptions', 'paediatric_prescriptions', 'other_opd_prescriptions']:
        tdf[col] = pd.to_numeric(tdf[col], errors='coerce').fillna(0).astype(int)
    tdf['total_prescriptions'] = (
        tdf['obs_prescriptions']
        + tdf['gynaec_prescriptions']
        + tdf['paediatric_prescriptions']
        + tdf['other_opd_prescriptions']
    )

    row = 4
    for _, r in tdf.iterrows():
        ws[f'A{row}'] = r['created_date_ist'].strftime('%d-%b')
        ws[f'B{row}'] = int(r['obs_prescriptions'])
        ws[f'C{row}'] = int(r['gynaec_prescriptions'])
        ws[f'D{row}'] = int(r['paediatric_prescriptions'])
        ws[f'E{row}'] = int(r['other_opd_prescriptions'])
        ws[f'F{row}'] = int(r['total_prescriptions'])
        ws[f'G{row}'] = f"{int(r['total_prescriptions'])}"
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
            apply_cell_style(ws[f'{col}{row}'], align_h='center')
        row += 1

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 12

    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = None
    bar.y_axis.title = "Prescriptions"
    bar.height = 9
    bar.width = 22

    data = Reference(ws, min_col=2, min_row=3, max_col=5, max_row=row - 1)
    cats = Reference(ws, min_col=1, min_row=4, max_row=row - 1)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)

    if len(bar.series) > 0:
        bar.series[0].graphicalProperties.solidFill = "4F81BD"
    if len(bar.series) > 1:
        bar.series[1].graphicalProperties.solidFill = "C0504D"
    if len(bar.series) > 2:
        bar.series[2].graphicalProperties.solidFill = "9BBB59"
    if len(bar.series) > 3:
        bar.series[3].graphicalProperties.solidFill = "8064A2"

    line = LineChart()
    line.y_axis.title = "Total"
    line.y_axis.axId = 200
    line.y_axis.crosses = "max"
    line_data = Reference(ws, min_col=6, min_row=3, max_col=6, max_row=row - 1)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(cats)
    if line.series:
        line.series[0].graphicalProperties.solidFill = "ED7D31"
        line.series[0].graphicalProperties.line.solidFill = "ED7D31"

    bar += line
    ws.add_chart(bar, "I3")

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
        'medication': 'Medication'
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
        apply_cell_style(ws[f'A{row}'], align_h='center')
        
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

    row = 2

    # Top summary rows
    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = 'Unique Patient Outreach'
    ws[f'C{row}'] = metrics['Unique Patient Outreach']
    apply_cell_style(ws[f'A{row}'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], align_h='center', bold=True)

    apply_cell_style(ws[f'B{row}'])
    for col_idx in range(4, total_columns + 1):
        apply_cell_style(ws[f'{get_column_letter(col_idx)}{row}'])
    row += 1
    
    # Total Patient Educated (Connected) - Light Blue
    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = 'Total Patient Educated (Connected)'
    ws[f'C{row}'] = f"{metrics['Total Patient Educated (Connected)']} ({connected_pct}%)"
    
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['light_blue'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], bg_color=COLORS['light_blue'], align_h='center', bold=True)
    
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_blue'])
    for col_idx in range(4, total_columns + 1):
        apply_cell_style(ws[f'{get_column_letter(col_idx)}{row}'], bg_color=COLORS['light_blue'])
    row += 1
    
    # Not Connected - Peach
    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = 'Not Connected'
    ws[f'C{row}'] = f"{metrics['Not Connected']} ({not_connected_pct}%)"
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['peach'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], bg_color=COLORS['peach'], align_h='center', bold=True)
    
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['peach'])
    for col_idx in range(4, total_columns + 1):
        apply_cell_style(ws[f'{get_column_letter(col_idx)}{row}'], bg_color=COLORS['peach'])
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

    # Add a clear outer border around the full rendered table.
    thick_side = Side(style='medium', color='000000')
    for r in range(1, row):
        for c in range(1, total_columns + 1):
            cell = ws.cell(row=r, column=c)
            border = cell.border
            cell.border = Border(
                left=thick_side if c == 1 else border.left,
                right=thick_side if c == total_columns else border.right,
                top=thick_side if r == 1 else border.top,
                bottom=thick_side if r == row - 1 else border.bottom
            )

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

def create_generic_distribution_sheet(wb, sheet_name, title, header1, rows, total):
    """Generic 3-column distribution table: label/count/distribution"""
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

    ws.column_dimensions['A'].width = 32
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 16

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
    if engagement_df.empty:
        return {}

    action_key_to_name = {
        'ip_admission': 'Admissions',
        'radiology_test': 'Radiology',
        'follow_up': 'Follow Up'
    }
    action_order = ['Admissions', 'Radiology', 'Follow Up']

    df = engagement_df.copy()
    df['agent'] = df['agent_first_name'].fillna('Unknown')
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
    df = df[df['action_type'].isin(action_key_to_name.keys())].copy()
    df['action_name'] = df['action_type'].map(action_key_to_name)
    metrics_by_agent = {}
    for agent in sorted(df['agent'].dropna().unique().tolist()):
        agent_df = df[df['agent'] == agent].copy()
        if agent_df.empty:
            continue

        latest_agent = _build_latest_patient_scope(agent_df, ['patient_id'])
        outreach = int(latest_agent['patient_id'].nunique())
        connected = int(latest_agent[latest_agent['call_status_norm'] == 'connected']['patient_id'].nunique())
        not_connected = max(0, outreach - connected)
        connected_pct = _safe_pct(connected, outreach)
        not_connected_pct = _safe_pct(not_connected, outreach)

        action_metrics = {}
        for action_name in action_order:
            action_df = agent_df[agent_df['action_name'] == action_name].copy()
            if action_df.empty:
                action_metrics[action_name] = {
                    'outreach': 0, 'connected': 0, 'not_connected': 0,
                    'connected_pct': 0, 'not_connected_pct': 0,
                    'completed': 0, 'bookings': 0, 'care_impact_rate': 0,
                    'follow_up': 0, 'not_interested': 0
                }
                continue

            latest_action_df = _build_latest_patient_scope(action_df, ['patient_id'])

            a_outreach = int(latest_action_df['patient_id'].nunique())
            connected_action_df = latest_action_df[latest_action_df['call_status_norm'] == 'connected']
            a_connected = int(connected_action_df['patient_id'].nunique())
            a_not_connected = max(0, a_outreach - a_connected)
            completed = int(connected_action_df[connected_action_df['resolved_bucket'] == 'visited']['patient_id'].nunique())
            bookings = int(connected_action_df[connected_action_df['resolved_bucket'] == 'booking']['patient_id'].nunique())
            follow_up = int(connected_action_df[connected_action_df['resolved_bucket'] == 'follow_up']['patient_id'].nunique())
            not_interested = int(connected_action_df[connected_action_df['resolved_bucket'] == 'not_interested']['patient_id'].nunique())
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
            'connected_pct': connected_pct,
            'not_connected_pct': not_connected_pct,
            'actions': action_metrics
        }

    return metrics_by_agent

def create_agent_performance_sheet(wb, engagement_df, start_date, end_date):
    ws = wb.create_sheet("Agent Performance")
    agent_metrics = _build_agent_wise_metrics(engagement_df)
    agents = list(agent_metrics.keys())
    total_cols = 2 + (len(agents) * 3)

    if not agents:
        ws['A1'] = f"Patient Engagement Performance (counsellor-wise) ({start_date.strftime('%d %b')} - {end_date.strftime('%d %b')})"
        apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
        ws['A3'] = 'No counsellor-wise engagement data found for selected date range.'
        apply_cell_style(ws['A3'], align_h='left')
        ws.column_dimensions['A'].width = 80
        return

    action_order = ['Admissions', 'Radiology', 'Follow Up']
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws['A1'] = f"Patient Engagement Performance (counsellor-wise) ({start_date.strftime('%d %b')} - {end_date.strftime('%d %b')})"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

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

    row = 6
    ws['A6'] = 'Action Type'
    apply_cell_style(ws['A6'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    col = 2
    for _ in agents:
        for action in action_order:
            ws.cell(row=row, column=col).value = action
            apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
            col += 1

    row = 7
    ws['A7'] = 'Unique Patients Outreached\nby Actionable'
    apply_cell_style(ws['A7'], align_h='center', bold=True)
    col = 2
    for agent in agents:
        for action in action_order:
            ws.cell(row=row, column=col).value = agent_metrics[agent]['actions'][action]['outreach']
            apply_cell_style(ws.cell(row=row, column=col), align_h='center', bold=True)
            col += 1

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

    start_row = 10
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

    day_df = engagement_df.copy()
    day_df['agent'] = day_df['agent_first_name'].fillna('Unknown')
    latest = (
        day_df.sort_values(['patient_id', 'call_date', 'call_history_id'], ascending=[True, True, False])
              .drop_duplicates(subset=['patient_id', 'call_date'], keep='first')
    )
    grouped = latest.groupby('call_date').agg(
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

def create_weekly_attempts_trend_sheet(wb, engagement_df, start_date, end_date):
    """Create week-on-week average attempts/day trend from call history."""
    ws = wb.create_sheet("Weekly Attempts Trend")
    ws.merge_cells('A1:C1')

    if engagement_df.empty:
        avg_attempts = 0
    else:
        uniq_calls = engagement_df[['call_history_id', 'call_date']].dropna(subset=['call_history_id']).drop_duplicates()
        total_days = max((end_date - start_date).days + 1, 1)
        avg_attempts = int(round(len(uniq_calls) / total_days, 0))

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
    daily['week_index'] = ((daily['call_date'].dt.floor('D') - start_ts).dt.days // 7).clip(lower=0)
    daily['week_start'] = start_ts + pd.to_timedelta(daily['week_index'] * 7, unit='D')
    daily['week_end'] = daily['week_start'] + pd.to_timedelta(6, unit='D')

    weekly = daily.groupby(['week_start', 'week_end'], as_index=False).agg(
        total_attempts=('attempts_count', 'sum')
    ).sort_values('week_start')
    weekly['avg_attempts_per_day'] = (weekly['total_attempts'] / 7.0).round(0).astype(int)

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

def create_parmanand_sheet(
    wb,
    sheet_name,
    prescription_df,
    opportunities_df,
    metrics,
    action_metrics,
    connected_pct,
    not_connected_pct,
    end_date,
    action_names,
    total_prescriptions
):
    """Create a single consolidated sheet with graph + opportunities + engagement."""
    ws = wb.create_sheet(sheet_name)

    # ------------------------------------------------------------------
    # Section 1: Prescription Upload Trend (graph only)
    # ------------------------------------------------------------------
    ws.merge_cells('A1:H1')
    ws['A1'] = "Daily Prescription Upload Trend"
    apply_cell_style(ws['A1'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')

    # Keep source data in nearby helper columns (visible) beside chart.
    helper_date_col = 10  # J
    helper_value_col = 11 # K
    ws.cell(row=2, column=helper_date_col, value='Date')
    ws.cell(row=2, column=helper_value_col, value='Prescriptions')
    apply_cell_style(ws.cell(row=2, column=helper_date_col), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    apply_cell_style(ws.cell(row=2, column=helper_value_col), bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    hidden_row = 3
    # Add a spacer category to create visual breathing room from Y-axis/title.
    ws.cell(row=hidden_row, column=helper_date_col, value='')
    ws.cell(row=hidden_row, column=helper_value_col, value=0)
    apply_cell_style(ws.cell(row=hidden_row, column=helper_date_col), align_h='center')
    apply_cell_style(ws.cell(row=hidden_row, column=helper_value_col), align_h='center')
    hidden_row += 1
    if prescription_df.empty:
        ws.cell(row=hidden_row, column=helper_date_col, value='No Data')
        ws.cell(row=hidden_row, column=helper_value_col, value=0)
        hidden_row += 1
    else:
        plot_df = prescription_df.copy()
        plot_df['prescription_date'] = pd.to_datetime(plot_df['prescription_date'])
        plot_df = plot_df.sort_values('prescription_date')
        for _, r in plot_df.iterrows():
            ws.cell(row=hidden_row, column=helper_date_col, value=r['prescription_date'].strftime('%d-%b'))
            ws.cell(row=hidden_row, column=helper_value_col, value=int(r['unique_count']))
            apply_cell_style(ws.cell(row=hidden_row, column=helper_date_col), align_h='center')
            apply_cell_style(ws.cell(row=hidden_row, column=helper_value_col), align_h='center')
            hidden_row += 1

    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.trendline import Trendline
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Prescription Upload Trend"
    chart.y_axis.title = " Prescriptions "
    chart.x_axis.title = None
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.majorTickMark = "out"
    chart.x_axis.minorTickMark = "none"
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.x_axis.crosses = "min"
    chart.x_axis.delete = False
    chart.y_axis.crosses = "autoZero"
    chart.height = 10
    chart.width = 20
    chart.legend = None
    chart.plot_visible_only = True
    chart.gapWidth = 220
    chart.overlap = 0
    chart.y_axis.majorGridlines = None

    data = Reference(ws, min_col=helper_value_col, min_row=2, max_row=hidden_row - 1, max_col=helper_value_col)
    cats = Reference(ws, min_col=helper_date_col, min_row=3, max_row=hidden_row - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = "0B5394"
        s.graphicalProperties.line.solidFill = "000000"
        s.graphicalProperties.line.w = 12700
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.showCatName = False
        s.dLbls.showSerName = False
        s.dLbls.showPercent = False
        s.dLbls.showLegendKey = False
        s.dLbls.position = 'outEnd'
    ws.add_chart(chart, "A2")
    ws.column_dimensions[get_column_letter(helper_date_col)].width = 12
    ws.column_dimensions[get_column_letter(helper_value_col)].width = 14

    # ------------------------------------------------------------------
    # Section 2: Opportunities Captured
    # ------------------------------------------------------------------
    row = 22
    opportunities_start_row = row
    ws.merge_cells(f'B{row}:D{row}')
    ws[f'B{row}'] = f"Opportunities Captured - {end_date.strftime('%dth %b')}"
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1

    ws[f'B{row}'] = 'Actionables'
    ws[f'C{row}'] = 'Count'
    ws[f'D{row}'] = 'Distribution'
    for col in ['B', 'C', 'D']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    row += 1

    task_type_mapping = {
        'ip_admission': 'IP Admission',
        'obstetrics': 'Obstetrics',
        'radiology_test': 'Radiology',
        'lab_test': 'Lab tests',
        'follow_up': 'OPD Follow up',
        'referral': 'Referral',
        'medication': 'Medication'
    }
    for _, data_row in opportunities_df.iterrows():
        task_type = data_row['task_type']
        count = int(data_row['count'])
        distribution = (count / total_prescriptions * 100) if total_prescriptions > 0 else 0
        ws[f'B{row}'] = task_type_mapping.get(task_type, task_type)
        ws[f'C{row}'] = count
        ws[f'D{row}'] = f"{int(distribution + 0.5)}%"
        for col in ['B', 'C', 'D']:
            apply_cell_style(ws[f'{col}{row}'], align_h='center')
        row += 1

    ws[f'B{row}'] = 'Total Patients'
    ws[f'C{row}'] = int(total_prescriptions)
    ws[f'D{row}'] = '100%'
    for col in ['B', 'C', 'D']:
        apply_cell_style(ws[f'{col}{row}'], bg_color=COLORS['light_blue_2'], bold=True, align_h='center')
    opportunities_end_row = row
    row += 2

    # Outer black border for Opportunities table
    thick_side = Side(style='medium', color='000000')
    for r in range(opportunities_start_row, opportunities_end_row + 1):
        for c in range(2, 5):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                left=thick_side if c == 2 else b.left,
                right=thick_side if c == 4 else b.right,
                top=thick_side if r == opportunities_start_row else b.top,
                bottom=thick_side if r == opportunities_end_row else b.bottom
            )

    # ------------------------------------------------------------------
    # Section 3: Patient Engagement Performance
    # ------------------------------------------------------------------
    total_columns = 2 + max(len(action_names), 1)
    last_col_letter = get_column_letter(total_columns)

    patient_start_row = row
    ws.merge_cells(f'A{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = f"Patient Engagement Performance - {end_date.strftime('%dth %b')}"
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1

    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = 'Unique Patient Outreach'
    ws[f'C{row}'] = metrics['Unique Patient Outreach']
    apply_cell_style(ws[f'A{row}'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], align_h='center', bold=True)
    apply_cell_style(ws[f'B{row}'])
    for col_idx in range(4, total_columns + 1):
        apply_cell_style(ws[f'{get_column_letter(col_idx)}{row}'])
    row += 1

    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = 'Total Patient Educated (Connected)'
    ws[f'C{row}'] = f"{metrics['Total Patient Educated (Connected)']} ({connected_pct}%)"
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['light_blue'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], bg_color=COLORS['light_blue'], align_h='center', bold=True)
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_blue'])
    for col_idx in range(4, total_columns + 1):
        apply_cell_style(ws[f'{get_column_letter(col_idx)}{row}'], bg_color=COLORS['light_blue'])
    row += 1

    ws.merge_cells(f'A{row}:B{row}')
    ws.merge_cells(f'C{row}:{last_col_letter}{row}')
    ws[f'A{row}'] = 'Not Connected'
    ws[f'C{row}'] = f"{metrics['Not Connected']} ({not_connected_pct}%)"
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['peach'], align_h='center', bold=True)
    apply_cell_style(ws[f'C{row}'], bg_color=COLORS['peach'], align_h='center', bold=True)
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['peach'])
    for col_idx in range(4, total_columns + 1):
        apply_cell_style(ws[f'{get_column_letter(col_idx)}{row}'], bg_color=COLORS['peach'])
    row += 1

    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Action Type'
    apply_cell_style(ws[f'A{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['dark_blue'])
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_name
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1

    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = 'Unique Patients Outreached\nby Actionable'
    apply_cell_style(ws[f'A{row}'], align_h='center')
    apply_cell_style(ws[f'B{row}'], align_h='center')
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Unique Patients Outreached', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], align_h='center')
    row += 1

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

    start_row = row
    ws[f'B{row}'] = 'Completed'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_green'], align_h='center', bold=True)
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Completed', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_green'], align_h='center')
    row += 1

    ws[f'B{row}'] = 'Bookings'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_green'], align_h='center', bold=True)
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Bookings', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_green'], align_h='center')
    row += 1

    ws[f'B{row}'] = 'Care Impact\nRate'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['green'], font_color=COLORS['white'], bold=True, align_h='center')
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = f"{action_metrics.get(action_name, {}).get('Care Impact Rate', 0)}%"
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['green'], font_color=COLORS['white'], bold=True, align_h='center')
    row += 1

    ws[f'B{row}'] = 'Follow Up'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['light_blue'], align_h='center')
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Follow Up', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['light_blue'], align_h='center')
    row += 1

    ws[f'B{row}'] = 'Not Interested'
    apply_cell_style(ws[f'B{row}'], bg_color=COLORS['red'], font_color=COLORS['white'], align_h='center', bold=True)
    for idx, action_name in enumerate(action_names):
        col_letter = get_column_letter(3 + idx)
        ws[f'{col_letter}{row}'] = action_metrics.get(action_name, {}).get('Not Interested', 0)
        apply_cell_style(ws[f'{col_letter}{row}'], bg_color=COLORS['red'], font_color=COLORS['white'], align_h='center')

    ws.merge_cells(f'A{start_row}:A{row}')
    ws[f'A{start_row}'] = 'Connected\nOpportunities'
    apply_cell_style(ws[f'A{start_row}'], align_h='center', align_v='center', bold=True)
    patient_end_row = row

    # Outer black border for Patient Engagement table
    last_col_idx = total_columns
    for r in range(patient_start_row, patient_end_row + 1):
        for c in range(1, last_col_idx + 1):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                left=thick_side if c == 1 else b.left,
                right=thick_side if c == last_col_idx else b.right,
                top=thick_side if r == patient_start_row else b.top,
                bottom=thick_side if r == patient_end_row else b.bottom
            )

    # Standard widths for the consolidated layout.
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 25
    for idx in range(3, 9):
        ws.column_dimensions[get_column_letter(idx)].width = 16

    # Enforce center alignment across all visible report cells.
    final_row = row
    visible_last_col = max(8, total_columns)
    for r in range(1, final_row + 1):
        for c in range(1, visible_last_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

# ============================================================================
# MAIN FUNCTION
# ============================================================================

def main():
    """Main function to generate the reduced analytics report"""
    
    print("\n" + "="*80)
    print("MTD ANALYTICS REPORT GENERATOR")
    print("="*80 + "\n")
    
    # Get date range from user
    start_date, end_date, center_name = get_date_input()
    
    print("\nFetching data from database...\n")
    
    try:
        # Create Excel Workbook
        print("\nCreating Excel report...\n")
        wb = Workbook()
        
        # Remove default sheet
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])
        
        # Create 3 consolidated sheets with hardcoded DB_NAME values.
        db_sheets = ["parmanand", "batra-pilot", "kalinga-pilot"]
        mtd_start_date = start_date.replace(day=1)

        for db_name in db_sheets:
            print(f"\nProcessing DB: {db_name}")
            print("  1. Fetching prescription trend data (MTD)...")
            prescription_df = fetch_daily_prescription_count(mtd_start_date, end_date, center_name, db_name=db_name)
            print(f"     Found {len(prescription_df)} days of prescription data")

            print("  2. Fetching opportunities data...")
            opportunities_df = fetch_opportunities_count(start_date, end_date, center_name, db_name=db_name)
            total_prescriptions = fetch_total_prescription_count(start_date, end_date, center_name, db_name=db_name)
            print(f"     Found {len(opportunities_df)} opportunity types")
            print(f"     Total Prescriptions: {total_prescriptions}")

            print("  3. Fetching patient engagement data...")
            engagement_df, pending_df = fetch_patient_engagement_data(start_date, end_date, center_name, db_name=db_name)
            print(f"     Found {len(engagement_df)} engagement records")

            metrics, action_metrics, connected_pct, not_connected_pct, action_names = calculate_patient_engagement_metrics(
                engagement_df, pending_df, start_date, end_date
            )

            create_parmanand_sheet(
                wb,
                db_name,
                prescription_df,
                opportunities_df,
                metrics,
                action_metrics,
                connected_pct,
                not_connected_pct,
                end_date,
                action_names,
                total_prescriptions
            )
        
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
