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

cur.execute("""
    SELECT count(*), count(transferred_at) 
    FROM public.visits_actions 
    WHERE workflow_type = 'ipd' AND action_type = 'ip_admission'
""")
print("visits_actions (IPD workflow, IP Admission action):")
print(cur.fetchone())

# Check if there is any custom column or flag in patient_visits or calls that means transfer
# Let's search all columns of public.visits_actions
cur.execute("SELECT column_name, data_type FROM information_schema.columns WHERE table_name = 'visits_actions'")
for col in cur.fetchall():
    print(col)

cur.close()
conn.close()
