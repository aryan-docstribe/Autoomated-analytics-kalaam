import os, psycopg2
from dotenv import load_dotenv
load_dotenv()

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'),
    database=os.getenv('DB_NAME'),
    user=os.getenv('DB_USER'),
    password=os.getenv('DB_PASSWORD'),
    port=os.getenv('DB_PORT')
)
cur = conn.cursor()

# Check users
cur.execute("""
    SELECT id, first_name, email
    FROM public.users
    WHERE LOWER(email) IN ('sri.hari@kalaam.com', 'shiva.n@kalaam.com')
""")
print('=== Users found ===')
for r in cur.fetchall():
    print(r)
print()

# Day-wise outreach per counsellor
cur.execute("""
    SELECT
        LOWER(TRIM(u.email)) as email,
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date as call_date,
        COUNT(DISTINCT ch.patient_id) as patients_outreached,
        COUNT(DISTINCT CASE WHEN LOWER(TRIM(ch.call_status)) = 'connected' THEN ch.patient_id END) as connected,
        COUNT(*) as total_call_rows
    FROM public.call_history ch
    JOIN public.users u ON u.id = ch.created_by_id
    WHERE LOWER(TRIM(u.email)) IN ('sri.hari@kalaam.com', 'shiva.n@kalaam.com')
      AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date <= '2026-06-25'
    GROUP BY LOWER(TRIM(u.email)), (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
    ORDER BY email, call_date
""")
rows = cur.fetchall()
print('=== Day-wise outreach (email, date, outreached, connected, total_rows) ===')
sri_total = 0
shiva_total = 0
for r in rows:
    print(r)
    if 'sri' in r[0]:
        sri_total += r[2]
    else:
        shiva_total += r[2]

print(f'\nSri Hari total outreached (sum of daily): {sri_total}')
print(f'Shiva N total outreached (sum of daily): {shiva_total}')

# Overall distinct patient count (not sum of daily - avoids double counting)
cur.execute("""
    SELECT
        LOWER(TRIM(u.email)) as email,
        COUNT(DISTINCT ch.patient_id) as unique_patients_ever
    FROM public.call_history ch
    JOIN public.users u ON u.id = ch.created_by_id
    WHERE LOWER(TRIM(u.email)) IN ('sri.hari@kalaam.com', 'shiva.n@kalaam.com')
      AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date <= '2026-06-25'
    GROUP BY LOWER(TRIM(u.email))
""")
print('\n=== Total UNIQUE patients ever reached (deduped across all days) ===')
for r in cur.fetchall():
    print(r)

# Check distinct call statuses used
cur.execute("""
    SELECT DISTINCT LOWER(TRIM(ch.call_status)) as call_status, COUNT(*)
    FROM public.call_history ch
    JOIN public.users u ON u.id = ch.created_by_id
    WHERE LOWER(TRIM(u.email)) IN ('sri.hari@kalaam.com', 'shiva.n@kalaam.com')
    GROUP BY LOWER(TRIM(ch.call_status))
    ORDER BY 2 DESC
""")
print('\n=== call_status values used ===')
for r in cur.fetchall():
    print(r)

conn.close()
