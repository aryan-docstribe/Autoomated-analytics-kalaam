"""
Extract all patients under Neurology / Neuro Surgery departments who have been
advised surgery (ip_admission task, workflow_status <> 'not_advised') from the
continental-pilot database.
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()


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


BASE_SELECT = """
SELECT
    p.id                                                AS patient_id,
    p.client_uhid                                       AS client_uhid,
    p.name                                              AS name,
    p.phone                                             AS phone,
    p.age                                               AS age,
    COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown') AS department,
    va.action_type                                      AS task_type,
    pv.doctor_name                                      AS doctor_name,
    va.title                                            AS task_title,
    va.workflow_status                                  AS workflow_status,
    (va.created_at     AT TIME ZONE 'Asia/Kolkata')     AS task_created_at,
    (pv.visit_date     AT TIME ZONE 'Asia/Kolkata')::date AS patient_visit_date,
    va.follow_up_date                                   AS follow_up_date
FROM public.visits_actions va
INNER JOIN public.patient_visits pv ON pv.id = va.visit_id
INNER JOIN public.patients       p  ON p.id  = va.patient_id
WHERE pv.department ILIKE '%neuro%'
  AND va.workflow_status <> 'not_advised'
"""

def _build_query(action_type):
    return f"""{BASE_SELECT}
  AND va.action_type = '{action_type}'
ORDER BY pv.visit_date DESC NULLS LAST, va.created_at DESC;"""

ADMISSION_QUERY = _build_query('ip_admission')
PROCEDURE_QUERY = _build_query('procedure')


def main():
    conn = get_db_connection()
    try:
        df_adm = pd.read_sql(ADMISSION_QUERY, conn)
        df_proc = pd.read_sql(PROCEDURE_QUERY, conn)
    finally:
        conn.close()

    df_all = pd.concat([df_adm, df_proc], ignore_index=True)

    # No dedup — every ip_admission / procedure task row per patient is preserved.
    # If a patient has both an ip_admission task AND a procedure task, both rows appear.
    df_all = df_all.sort_values(
        by=['patient_id', 'task_type', 'task_created_at'],
        ascending=[True, True, False],
    )

    OUT_COLUMNS = [
        'client_uhid', 'name', 'phone', 'age',
        'department', 'task_type', 'doctor_name',
        'task_title', 'workflow_status',
        'patient_visit_date', 'follow_up_date',
    ]
    df_out = df_all[OUT_COLUMNS]

    print(f"ip_admission rows   : {len(df_adm)}")
    print(f"procedure rows      : {len(df_proc)}")
    print(f"combined rows       : {len(df_out)}")
    print(f"unique patients     : {df_all['patient_id'].nunique()}")
    print(f"dept breakdown (rows):")
    print(df_out['department'].value_counts().to_string())
    print(f"task_type breakdown (rows):")
    print(df_out['task_type'].value_counts().to_string())

    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = f"neuro_ipd_procedure_all_{ts}.xlsx"
    df_out.to_excel(out, sheet_name='Neuro IPD+Procedure', index=False)
    print(f"Written: {out}")


if __name__ == "__main__":
    main()
