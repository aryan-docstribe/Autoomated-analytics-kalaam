import psycopg2

DB = dict(host='34.93.65.151', port=5432, database='parmanand', user='postgres', password=')IKS]x2fkTk7Uj6i')
EXCL = ['msyX8YtBvBeHsXqRWxGwOBx2rQU2','SYSTEM_TRANSFERS_AGENT_001','CdJs2fBjXkYaX1dE1yA4tDKypgN2']

conn = psycopg2.connect(**DB)
cur = conn.cursor()

cur.execute("""
    SELECT
        va.action_type,
        COUNT(DISTINCT ch.patient_id) AS outreached,
        COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' THEN ch.patient_id END) AS connected,
        COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' AND va.workflow_status = 'visited' THEN ch.patient_id END) AS completed,
        COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' AND va.workflow_status = 'booking' THEN ch.patient_id END) AS bookings,
        COUNT(DISTINCT CASE WHEN ch.call_reason IN ('not_interested','notinterested') THEN ch.patient_id END) AS ni
    FROM call_history ch
    JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    JOIN visits_actions va ON va.id::text = sa.action_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN '2026-06-01' AND '2026-06-30'
      AND ch.created_by_id != ALL(%s::text[])
      AND va.action_type IS NOT NULL
    GROUP BY va.action_type
    ORDER BY outreached DESC
""", (EXCL,))

rows = cur.fetchall()
print(f"{'Action':<22} {'Outreach':>9} {'Connected':>10} {'Completed':>10} {'Bookings':>9} {'NI':>6}")
print("-" * 70)
for r in rows:
    print(f"{str(r[0]):<22} {r[1]:>9} {r[2]:>10} {r[3]:>10} {r[4]:>9} {r[5]:>6}")

conn.close()
