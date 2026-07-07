import psycopg2

conn = psycopg2.connect(
    host='34.93.65.151', port=5432,
    database='continental-pilot',
    user='postgres', password=')IKS]x2fkTk7Uj6i'
)
cur = conn.cursor()

sql = """
WITH ni_via_call AS (
    SELECT DISTINCT ch.patient_id
    FROM public.call_history ch
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date = '2026-06-05'
      AND ch.call_reason IN ('not_interested', 'notinterested')
      AND ch.call_status = 'connected'
),
ni_via_task AS (
    SELECT DISTINCT ch.patient_id
    FROM public.call_history ch
    JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    JOIN public.visits_actions va ON va.id::text = sa.action_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date = '2026-06-05'
      AND ch.call_reason IN ('not_interested', 'notinterested')
      AND va.action_type IN ('ip_admission', 'procedure')
)
SELECT DISTINCT
    p.uhid,
    p.name,
    ch.call_reason,
    ch.meta_data,
    TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
    pv.department,
    pv.doctor_name
FROM ni_via_call c
LEFT JOIN ni_via_task t ON c.patient_id = t.patient_id
JOIN public.patients p ON p.id = c.patient_id
JOIN public.call_history ch ON ch.patient_id = c.patient_id
    AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date = '2026-06-05'
    AND ch.call_reason IN ('not_interested', 'notinterested')
LEFT JOIN public.users u ON u.id = ch.created_by_id
LEFT JOIN LATERAL (
    SELECT department, doctor_name
    FROM public.patient_visits
    WHERE patient_id = c.patient_id
    ORDER BY visit_date DESC NULLS LAST, created_at DESC
    LIMIT 1
) pv ON TRUE
WHERE t.patient_id IS NULL
"""

cur.execute(sql)
rows = cur.fetchall()
print(f"Total ghost NI patients (in engagement but not in NI list): {len(rows)}")
print("="*60)
for r in rows:
    print(f"UHID       : {r[0]}")
    print(f"Name       : {r[1]}")
    print(f"Call Reason: {r[2]}")
    print(f"Agent      : {r[4]}")
    print(f"Department : {r[5]}")
    print(f"Doctor     : {r[6]}")
    print(f"Meta Data  : {r[3]}")
    print("-"*60)

conn.close()
