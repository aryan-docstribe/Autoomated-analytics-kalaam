"""
Noora DB — follow-up action lookup for a list of patient IDs.

Usage:
  1. Put the patient UUIDs in patient_ids.txt (one per line, or comma/space separated).
     OR paste them into RAW_IDS below.
  2. Run:  python noora_followups.py
  3. Output: Noora_FollowUps.xlsx

Validation: every input UUID is checked against the patients table. Any UUID that
does not exist is listed in a "Not Found in DB" sheet so misreads are visible.
"""
import re, os, sys, psycopg2, psycopg2.extras
import pandas as pd
from dotenv import load_dotenv

load_dotenv(".env")

# Paste IDs here, or leave blank and use patient_ids.txt
RAW_IDS = """
"""

OUTPUT_FILE = "Noora_FollowUps.xlsx"
UUID_RE = re.compile(r'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}', re.I)

# Gather IDs from RAW_IDS and/or patient_ids.txt
text = RAW_IDS
if os.path.exists("patient_ids.txt"):
    with open("patient_ids.txt", encoding="utf-8") as f:
        text += "\n" + f.read()

ids = list(dict.fromkeys(m.lower() for m in UUID_RE.findall(text)))  # dedupe, preserve order
if not ids:
    sys.exit("No UUIDs found. Put them in patient_ids.txt or RAW_IDS.")

print(f"Parsed {len(ids)} unique patient IDs.")

conn = psycopg2.connect(
    host=os.getenv("DB_HOST"), port=os.getenv("DB_PORT"),
    dbname=os.getenv("DB_NAME"), user=os.getenv("DB_USER"),
    password=os.getenv("DB_PASSWORD"),
)

# 1) Which input IDs actually exist as patients?
exist_sql = "SELECT id::text FROM patients WHERE id = ANY(%s::uuid[])"
existing = set(r[0] for r in
               pd.read_sql(exist_sql, conn, params=(ids,)).itertuples(index=False, name=None))
not_found = [i for i in ids if i not in existing]

# 2) Follow-up actions for the valid IDs
followup_sql = """
SELECT
    va.patient_id::text                AS patient_id,
    p.client_uhid                      AS client_uhid,
    p.name                             AS patient_name,
    va.action_type                     AS action_type,
    va.title                           AS title,
    va.status                          AS status,
    va.workflow_type                   AS workflow_type,
    va.workflow_status                 AS workflow_status,
    va.follow_up_date                  AS follow_up_date,
    TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
    TO_CHAR(va.created_at AT TIME ZONE 'Asia/Kolkata','DD-MM-YYYY HH24:MI') AS created_at_ist
FROM visits_actions va
JOIN patients p   ON p.id = va.patient_id
LEFT JOIN users u ON u.id = va.agent_id
WHERE va.patient_id = ANY(%s::uuid[])
  AND va.action_type = 'follow_up'
ORDER BY p.name, va.follow_up_date;
"""
df = pd.read_sql(followup_sql, conn, params=(ids,))
conn.close()

with_fu = df['patient_id'].nunique()
print(f"Valid patients in DB: {len(existing)} / {len(ids)}")
print(f"Patients with a follow_up action: {with_fu}")
print(f"Follow-up action rows: {len(df)}")
if not_found:
    print(f"⚠ {len(not_found)} input IDs NOT found in DB (possible misreads) — see sheet 'Not Found in DB'.")

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xl:
    df.to_excel(xl, sheet_name="Follow Up Actions", index=False)
    pd.DataFrame({"input_id_not_found": not_found}).to_excel(
        xl, sheet_name="Not Found in DB", index=False)

print(f"Saved → {OUTPUT_FILE}")
