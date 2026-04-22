"""
Use the user's DISTINCT ON query to get unique patient_ids with a NEUROLOGY visit,
then map to visits_actions. Output each task row with visit_date + follow_up_date.
"""
import os, psycopg2, pandas as pd
from datetime import datetime


def env(k, d=None):
    if os.getenv(k):
        return os.getenv(k)
    try:
        with open('.env') as f:
            for line in f:
                line = line.strip()
                if line.startswith('#') or '=' not in line:
                    continue
                key, val = line.split('=', 1)
                if key.strip() == k:
                    return val.strip()
    except FileNotFoundError:
        pass
    return d


def get_conn():
    return psycopg2.connect(
        host=env('DB_HOST'), port=env('DB_PORT', '5432'),
        database=env('DB_NAME'), user=env('DB_USER'),
        password=env('DB_PASSWORD'), connect_timeout=15,
    )


QUERY = """
WITH neuro_patients AS (
    SELECT DISTINCT ON (pv.patient_id) pv.patient_id
    FROM public.patient_visits pv
    WHERE pv.department ILIKE '%neurology%'
    ORDER BY pv.patient_id, pv.id ASC
),
task_rows AS (
    SELECT
        p.client_uhid                                        AS client_uhid,
        p.name                                               AS name,
        p.phone                                              AS phone,
        p.age                                                AS age,
        COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown') AS department,
        pv.doctor_name                                       AS doctor_name,
        va.action_type                                       AS task_type,
        va.title                                             AS task_title,
        va.workflow_status                                   AS workflow_status,
        (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date    AS visit_date,
        va.follow_up_date                                    AS follow_up_date,
        p.id                                                 AS patient_id,
        va.created_at                                        AS created_at
    FROM neuro_patients np
    INNER JOIN public.visits_actions va ON va.patient_id = np.patient_id
    INNER JOIN public.patient_visits pv ON pv.id = va.visit_id
    INNER JOIN public.patients       p  ON p.id = np.patient_id
    WHERE pv.department ILIKE '%neurology%'
      AND va.action_type IN ('ip_admission', 'procedure')
)
SELECT client_uhid, name, phone, age, department, doctor_name,
       task_type, task_title, workflow_status, visit_date, follow_up_date
FROM (
    SELECT 0 AS sort_key, client_uhid, name, phone, age, department, doctor_name,
           task_type, task_title, workflow_status, visit_date, follow_up_date,
           client_uhid AS order_uhid, created_at
    FROM task_rows
    UNION ALL
    SELECT 1                                    AS sort_key,
           'TOTAL UNIQUE PATIENTS'::varchar     AS client_uhid,
           COUNT(DISTINCT patient_id)::varchar  AS name,
           NULL::varchar                        AS phone,
           NULL::varchar                        AS age,
           NULL::varchar                        AS department,
           NULL::varchar                        AS doctor_name,
           NULL::varchar                        AS task_type,
           ('total task rows = ' || COUNT(*))::varchar AS task_title,
           NULL::varchar                        AS workflow_status,
           NULL::date                           AS visit_date,
           NULL::date                           AS follow_up_date,
           NULL::varchar                        AS order_uhid,
           NULL::timestamptz                    AS created_at
    FROM task_rows
) combined
ORDER BY sort_key, order_uhid, created_at DESC;
"""


def main():
    conn = get_conn()
    try:
        df = pd.read_sql(QUERY, conn)
    finally:
        conn.close()

    total_rows = len(df)
    unique_patients = df['client_uhid'].nunique()

    print(f"Total task rows                 : {total_rows}")
    print(f"Unique patients (client_uhid)   : {unique_patients}")
    print()
    print("--- task_type breakdown (rows) ---")
    print(df['task_type'].value_counts().to_string())
    print()
    print("--- department breakdown of the task rows (via visits_actions.visit_id) ---")
    print(df['department'].value_counts(dropna=False).to_string())

    # SQL already appends the TOTAL UNIQUE PATIENTS row as the last row.
    print(f"\n(last row of SQL output is the summary: TOTAL UNIQUE PATIENTS = {unique_patients - 1 if df.iloc[-1]['client_uhid']=='TOTAL UNIQUE PATIENTS' else unique_patients})")

    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = f"neurology_patient_tasks_{ts}.xlsx"
    df.to_excel(out, sheet_name='Neurology Patient Tasks', index=False)
    print(f"Written: {out}")


if __name__ == "__main__":
    main()
