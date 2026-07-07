"""
Maps UserList (2).csv users to their assigned doctors and departments.

Doctor(s)    — from doctor_coordinator_mappings table (db join on email via users)
Department(s)— from EMAIL_DEPT_MAP (authoritative per-user dept mapping used across
               all analytics scripts); falls back to floor_counsellor_mappings for
               any user not in the static map.

Output: UserList_with_mappings.xlsx — original columns + Doctor(s) + Department(s)
"""

import os
import socket
import psycopg2
import psycopg2.extras
import pandas as pd
from dotenv import load_dotenv

load_dotenv()

# Authoritative email → department mapping (mirrors NI_continental.py / generate_analytics.py)
EMAIL_DEPT_MAP = {
    'anila@kalaam.com':         'Medical Gastroenterology',
    'anjali@kalaam.com':        'Obstetrics & Gynaecology',
    'aruna@kalaam.com':         'Obstetrics & Gynaecology',
    'bhagya@kalaam.com':        'Medical Gastroenterology',
    'bhavitha@kalaam.com':      'Surgical Oncology',
    'chinna@kalaam.com':        'Orthopaedics',
    'deepika@kalaam.com':       'Cardiology',
    'devika@kalaam.com':        'Neurology',
    'durgeshwari@kalaam.com':   'Neuro Surgery',
    'grace@kalaam.com':         'Orthopaedics',
    'harshini@kalaam.com':      'Neuro Surgery',
    'hasini@kalaam.com':        'Surgical Gastroenterology',
    'irfan@kalaam.com':         'ENT',
    'jani@kalaam.com':          'Neurology',
    'kunta@kalaam.com':         'Medical Gastroenterology',
    'manasa@kalaam.com':        'Neurology',
    'mary@kalaam.com':          'Surgical Oncology',
    'prabhu@kalaam.com':        'Cardiology',
    'pragnya@kalaam.com':       'Neuro Surgery',
    'remidala@kalaam.com':      'Orthopaedics',
    'sabavath@kalaam.com':      'Nephrology',
    'sahruja@kalaam.com':       'Obstetrics & Gynaecology',
    'santhosh@kalaam.com':      'Surgical Gastroenterology',
    'soumitra@kalaam.com':      'Urology',
    'soumya@kalaam.com':        'Neurology',
    'srilekha@kalaam.com':      'Orthopaedics',
    'sumanth@kalaam.com':       'Neuro Surgery',
    'surendra@kalaam.com':      'Cardiology',
    'swetha@kalaam.com':        'Surgical Oncology',
    'syeda@kalaam.com':         'Nephrology',
    'tabassum@kalaam.com':      'ENT',
    'thara@kalaam.com':         'Medical Gastroenterology',
    'vishal@kalaam.com':        'Oncology',
    'yatham@kalaam.com':        'Urology',
    'yerolla@kalaam.com':       'Cardiology',
    'shaik.s@kalaam.com':       'Neurology',
    'kamal.sai@kalaam.com':     'Cardiology',
    'sai.suma@kalaam.com':      'Obstetrics & Gynaecology',
}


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


def fetch_doctor_mappings(conn):
    """Returns dict: lowercase_email -> comma-separated doctor names."""
    sql = """
        SELECT
            LOWER(TRIM(u.email))                                                  AS email,
            STRING_AGG(
                TRIM(REGEXP_REPLACE(dcm.doctor_name, '^(Dr[.]?|DR[.]?)\s+', '', 'i')),
                ', '
                ORDER BY TRIM(dcm.doctor_name)
            )                                                                     AS doctors
        FROM public.doctor_coordinator_mappings dcm
        JOIN public.users u ON u.id = dcm.coordinator_user_id
        WHERE dcm.is_active = TRUE
          AND u.email IS NOT NULL
          AND TRIM(u.email) <> ''
        GROUP BY LOWER(TRIM(u.email))
    """
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(sql)
        return {row['email']: row['doctors'] for row in cur.fetchall()}


def fetch_floor_department_mappings(conn):
    """Returns dict: lowercase_email -> comma-separated department names (floor counsellor accounts).
    Used only as fallback for users not in EMAIL_DEPT_MAP."""
    sql = """
        SELECT
            LOWER(TRIM(u.email))                                          AS email,
            STRING_AGG(fcm.department, ', ' ORDER BY fcm.department)      AS departments
        FROM public.floor_counsellor_mappings fcm
        JOIN public.users u ON u.id = fcm.counsellor_user_id
        WHERE fcm.is_active = TRUE
          AND u.email IS NOT NULL
          AND TRIM(u.email) <> ''
        GROUP BY LOWER(TRIM(u.email))
    """
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(sql)
        return {row['email']: row['departments'] for row in cur.fetchall()}


def main():
    input_file = "UserList (2).csv"
    output_file = "UserList_with_mappings.xlsx"

    df = pd.read_csv(input_file)
    print(f"Loaded {len(df)} users from {input_file}")

    # Normalise email column for joining
    df['_email_key'] = df['Email'].str.strip().str.lower()

    conn = get_db_connection()
    try:
        doctor_map      = fetch_doctor_mappings(conn)
        floor_dept_map  = fetch_floor_department_mappings(conn)
    finally:
        conn.close()

    # Build final dept map: EMAIL_DEPT_MAP takes priority; floor accounts as fallback
    dept_map = {**floor_dept_map, **EMAIL_DEPT_MAP}

    print(f"  Doctor mappings found : {len(doctor_map)} unique emails")
    print(f"  Dept   mappings found : {len(dept_map)} unique emails")

    df['Doctor(s)']     = df['_email_key'].map(doctor_map)
    df['Department(s)'] = df['_email_key'].map(dept_map)
    df.drop(columns=['_email_key'], inplace=True)

    matched_doctors = df['Doctor(s)'].notna().sum()
    matched_depts   = df['Department(s)'].notna().sum()
    print(f"  Users matched to doctor(s)     : {matched_doctors}/{len(df)}")
    print(f"  Users matched to department(s) : {matched_depts}/{len(df)}")

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='User Mappings')

        ws = writer.sheets['User Mappings']

        # Header formatting
        from openpyxl.styles import Font, PatternFill, Alignment
        header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
        header_font = Font(color='FFFFFF', bold=True)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        # Auto-width columns
        for col in ws.columns:
            max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

        ws.freeze_panes = 'A2'

    print(f"\nSaved: {output_file}")


if __name__ == '__main__':
    main()
