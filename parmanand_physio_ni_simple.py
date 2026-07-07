import os, socket, psycopg2, pandas as pd
from datetime import date
from dotenv import load_dotenv

load_dotenv(override=True)

def get_conn():
    host, port = os.getenv('DB_HOST'), os.getenv('DB_PORT', '5432')
    with socket.create_connection((host, int(port)), timeout=10): pass
    return psycopg2.connect(host=host, database=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'), port=port)

# Same dedup logic as daily_analytics: visit_level DISTINCT ON (visit_id, task_type)
# priority order so best status wins, then filter NI
Q = """
WITH base AS (
    SELECT
        va.id           AS action_id,
        va.visit_id,
        va.patient_id,
        va.agent_id,
        va.action_type  AS task_type,
        va.workflow_status,
        va.workflow_secondary_status,
        va.workflow_sub_status,
        va.workflow_secondary_sub_status,
        va.description  AS remarks,
        va.created_at,
        CASE
            WHEN va.workflow_status = 'visited'                                          THEN 1
            WHEN va.workflow_status = 'booking'                                          THEN 2
            WHEN va.workflow_status = 'cost_help'                                        THEN 3
            WHEN va.workflow_status = 'insurance_loan_pending'                           THEN 4
            WHEN va.workflow_status = 'waiting_for_doctor_reports'                       THEN 5
            WHEN va.workflow_status = 'fitness_awaited'                                  THEN 6
            WHEN va.workflow_status = 'on_medications'                                   THEN 7
            WHEN va.workflow_status = 'second_opinion'                                   THEN 8
            WHEN va.workflow_status = 'follow_up'                                        THEN 9
            WHEN va.workflow_status = 'not_interested'                                   THEN 10
            WHEN va.workflow_status = 'new'
                 AND va.workflow_secondary_status = 'couldnt_reach'                      THEN 11
            ELSE 12
        END AS priority
    FROM public.visits_actions va
    INNER JOIN public.patient_visits pv ON va.visit_id = pv.id
    WHERE va.action_type IN ('physiotherapy','physiotherpy')
      AND va.workflow_status <> 'not_advised'
      AND (va.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date >= %s
      AND (va.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date <= %s
),
deduped AS (
    SELECT DISTINCT ON (b.visit_id, b.task_type)
        b.action_id, b.visit_id, b.patient_id, b.agent_id,
        b.workflow_status, b.workflow_secondary_status,
        b.workflow_sub_status, b.workflow_secondary_sub_status,
        b.remarks, b.created_at
    FROM base b
    ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
),
ni_patients AS (
    SELECT DISTINCT ON (d.patient_id)
        d.visit_id, d.patient_id, d.agent_id,
        d.workflow_status, d.workflow_secondary_status,
        d.workflow_sub_status, d.workflow_secondary_sub_status,
        d.remarks, d.created_at
    FROM deduped d
    WHERE d.workflow_status = 'not_interested'
    ORDER BY d.patient_id, d.created_at DESC
)
SELECT
    pat.name                                                                AS patient_name,
    pat.client_uhid,
    pat.uhid,
    pat.phone                                                               AS mobile,
    pv.department,
    pv.doctor_name,
    n.workflow_status,
    n.workflow_secondary_status,
    n.workflow_sub_status,
    n.workflow_secondary_sub_status,
    n.remarks,
    (pv.visit_date  AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date  AS visit_date,
    (n.created_at   AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date  AS action_date,
    TRIM(COALESCE(u.first_name,'') || ' ' || COALESCE(u.last_name,''))     AS agent_name
FROM ni_patients n
LEFT JOIN public.patient_visits pv  ON n.visit_id  = pv.id
LEFT JOIN public.patients       pat ON n.patient_id = pat.id
LEFT JOIN public.users            u ON n.agent_id   = u.id
ORDER BY pv.visit_date DESC
"""

START = date(2026, 5, 1)
END   = date(2026, 5, 30)
conn = get_conn()
df = pd.read_sql(Q, conn, params=(START, END))
conn.close()

print(f"Rows: {len(df)}, Unique patients: {df['patient_name'].nunique()}")

out = 'Parmanand_Physio_NI_May2026.xlsx'
df.to_excel(out, index=False)
print(f"Saved: {out}")
