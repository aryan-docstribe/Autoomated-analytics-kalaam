import os
import psycopg2
from dotenv import load_dotenv

load_dotenv()

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'),
    port=os.getenv('DB_PORT'),
    database=os.getenv('DB_NAME'),
    user=os.getenv('DB_USER'),
    password=os.getenv('DB_PASSWORD')
)
cur = conn.cursor()

# Check distinct workflow_status values in visits_actions
cur.execute("SELECT DISTINCT workflow_status FROM public.visits_actions")
print("Distinct workflow_status in visits_actions:")
print(cur.fetchall())

# Check distinct workflow_secondary_status values in visits_actions
cur.execute("SELECT DISTINCT workflow_secondary_status FROM public.visits_actions")
print("\nDistinct workflow_secondary_status in visits_actions:")
print(cur.fetchall())

# Check visits_actions where transferred_at or transferred_by_id is not null
cur.execute("SELECT COUNT(*) FROM public.visits_actions WHERE transferred_at IS NOT NULL")
print(f"\nVisits actions with transferred_at IS NOT NULL: {cur.fetchone()[0]}")

cur.execute("SELECT COUNT(*) FROM public.visits_actions WHERE workflow_status ILIKE '%transfer%' OR workflow_secondary_status ILIKE '%transfer%'")
print(f"Visits actions with status having 'transfer': {cur.fetchone()[0]}")

cur.execute("SELECT COUNT(*) FROM public.task_transfer_logs")
print(f"Total rows in task_transfer_logs: {cur.fetchone()[0]}")

# Let's inspect some samples from task_transfer_logs
cur.execute("SELECT * FROM public.task_transfer_logs LIMIT 5")
print("\nSamples from task_transfer_logs:")
for row in cur.fetchall():
    print(row)

cur.close()
conn.close()
