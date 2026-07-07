"""
Exploration: patients engaged (called) in the report range whose VISIT DATE is
before May 2026 ( < 2026-05-01 ), admin excluded.

Mirrors fetch_patient_engagement_data join chain:
  call_history -> selected_actions -> visits_actions -> patient_visits (visit_date)

We add the filter pv.visit_date < '2026-05-01'.
"""
import sys
from datetime import datetime
from daily_analytics import get_db_connection

# Default report date = today (matches daily run); allow override via argv.
if len(sys.argv) >= 3:
    start_date = sys.argv[1]
    end_date = sys.argv[2]
else:
    today = datetime.now().strftime('%Y-%m-%d')
    start_date = end_date = today

CUTOFF = '2026-06-01'
EXCLUDE_EMAILS = ['admin@kalaam.com']

conn = get_db_connection()
cur = conn.cursor()

# How many DISTINCT patients are engaged today whose visit was before May 2026
count_q = """
SELECT
    COUNT(DISTINCT ch.patient_id)                                           AS patients_outreached,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' THEN ch.patient_id END) AS connected,
    COUNT(DISTINCT CASE WHEN ch.call_reason = 'visited'   THEN ch.patient_id END) AS completed,
    COUNT(DISTINCT CASE WHEN ch.call_reason = 'booking'   THEN ch.patient_id END) AS bookings
FROM public.call_history ch
LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'
LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
LEFT JOIN public.users u ON u.id = ch.created_by_id
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
  AND pv.visit_date < %s
  AND LOWER(COALESCE(u.email, '')) != ALL(%s::text[])
"""
cur.execute(count_q, (start_date, end_date, CUTOFF, [e.lower() for e in EXCLUDE_EMAILS]))
row = cur.fetchone()

print(f"Report range : {start_date} to {end_date}")
print(f"Visit cutoff : visit_date < {CUTOFF}")
print(f"Admin excluded: {EXCLUDE_EMAILS}")
print("-" * 50)
print(f"Patients Outreached : {row[0]}")
print(f"Connected           : {row[1]}")
print(f"Completed (visited) : {row[2]}")
print(f"Bookings            : {row[3]}")

# Breakup of connected calls by engagement bucket (what was discussed)
breakup_q = """
SELECT ch.call_reason, COUNT(DISTINCT ch.patient_id)
FROM public.call_history ch
LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'
LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
LEFT JOIN public.users u ON u.id = ch.created_by_id
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
  AND pv.visit_date < %s
  AND ch.call_status = 'connected'
  AND LOWER(COALESCE(u.email, '')) != ALL(%s::text[])
GROUP BY ch.call_reason
ORDER BY 2 DESC
"""
cur.execute(breakup_q, (start_date, end_date, CUTOFF, [e.lower() for e in EXCLUDE_EMAILS]))
print("-" * 50)
print("Connected breakup (call_reason -> distinct patients):")
for r in cur.fetchall():
    print(f"  {r[0] or '(none)':20s} : {r[1]}")

cur.close()
conn.close()
