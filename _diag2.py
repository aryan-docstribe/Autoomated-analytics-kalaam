import os, psycopg2
from dotenv import load_dotenv
load_dotenv()

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'), database='continental-pilot',
    user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
    port=os.getenv('DB_PORT')
)
cur = conn.cursor()

EMAILS = ['sri.hari@kalaam.com', 'shiva.n@kalaam.com']

# All priority_status values for connected patients (full priority chain)
cur.execute("""
    WITH calls AS (
        SELECT ch.patient_id, ch.call_status, ch.meta_data
        FROM public.call_history ch
        JOIN public.users u ON u.id = ch.created_by_id
        WHERE LOWER(TRIM(u.email)) = ANY(%s)
          AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date <= '2026-06-25'
    ),
    scope AS (SELECT DISTINCT patient_id FROM calls),
    p1 AS (
        SELECT c.patient_id, va.workflow_status, 1 AS pri
        FROM calls c
        JOIN LATERAL (SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS aid) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE va.action_type='ip_admission' AND va.workflow_type='ipd'
    ),
    p2 AS (
        SELECT c.patient_id, va.workflow_status, 2 AS pri
        FROM calls c
        JOIN LATERAL (SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS aid) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.aid
        WHERE va.action_type='procedure' AND va.workflow_type='ipd'
    ),
    p3 AS (
        SELECT p.id AS patient_id, p.workflow_status, 3 AS pri
        FROM public.patients p WHERE p.id IN (SELECT patient_id FROM scope)
    ),
    all_pri AS (SELECT * FROM p1 UNION ALL SELECT * FROM p2 UNION ALL SELECT * FROM p3),
    best AS (
        SELECT DISTINCT ON (patient_id) patient_id, workflow_status
        FROM all_pri WHERE workflow_status IS NOT NULL AND TRIM(workflow_status)<>''
        ORDER BY patient_id, pri
    )
    SELECT COALESCE(b.workflow_status, '(null/empty)') AS ps, COUNT(DISTINCT scope.patient_id) AS cnt
    FROM scope
    LEFT JOIN best b ON b.patient_id = scope.patient_id
    LEFT JOIN calls c ON c.patient_id = scope.patient_id AND LOWER(TRIM(c.call_status))='connected'
    WHERE c.patient_id IS NOT NULL
    GROUP BY ps ORDER BY cnt DESC
""", (EMAILS,))
print("=== All priority_status for connected patients ===")
for r in cur.fetchall(): print(r)

# Also check patients table workflow_status distinct values
cur.execute("""
    SELECT DISTINCT p.workflow_status, COUNT(*)
    FROM public.patients p
    WHERE p.id IN (
        SELECT DISTINCT ch.patient_id FROM public.call_history ch
        JOIN public.users u ON u.id = ch.created_by_id
        WHERE LOWER(TRIM(u.email)) = ANY(%s)
    )
    GROUP BY p.workflow_status ORDER BY 2 DESC
""", (EMAILS,))
print("\n=== patients.workflow_status (all) ===")
for r in cur.fetchall(): print(r)

conn.close()
