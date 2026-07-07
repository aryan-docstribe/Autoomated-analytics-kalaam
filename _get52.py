import os, psycopg2, pandas as pd
from datetime import date
from dotenv import load_dotenv
load_dotenv(override=True)

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'), database=os.getenv('DB_NAME'),
    user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
    port=os.getenv('DB_PORT')
)

# Replicate exactly what the big script did:
# fetch_patient_engagement_data -> filter action_type='physiotherapy'
# -> connected rows -> NI by workflow_status or workflow_secondary_status
# Date: call_history.created_at IST between May 1-30 2026

Q = """
SELECT
    ch.patient_id,
    ch.call_status,
    va.action_type,
    va.workflow_status,
    va.workflow_secondary_status
FROM public.call_history ch
LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'
LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
  AND va.action_type IS NOT NULL
"""

df = pd.read_sql(Q, conn, params=(date(2026,5,1), date(2026,5,30)))
conn.close()

print(f"Total rows from call_history: {len(df)}")
print(f"action_type unique: {df['action_type'].unique()}")

# same normalization as daily_analytics
df['call_status_norm'] = df['call_status'].fillna('').str.strip().str.lower().replace({'connect':'connected','connectec':'connected'})
df['ws_norm'] = df['workflow_status'].fillna('').str.strip().str.lower().str.replace('-','_').str.replace(' ','_')
df['wss_norm'] = df['workflow_secondary_status'].fillna('').str.strip().str.lower().str.replace('-','_').str.replace(' ','_')

physio = df[df['action_type'] == 'physiotherapy']
print(f"\nPhysio rows: {len(physio)}, unique patients: {physio['patient_id'].nunique()}")

connected_physio = physio[physio['call_status_norm'] == 'connected']
ni = connected_physio[(connected_physio['ws_norm'] == 'not_interested') | (connected_physio['wss_norm'] == 'not_interested')]

patient_ids = ni['patient_id'].unique()
print(f"\nNI physio unique patients: {len(patient_ids)}")
print("\nPatient IDs:")
for pid in sorted(patient_ids):
    print(pid)

# save to excel
out_df = pd.DataFrame({'patient_id': sorted(patient_ids)})
out_df.to_excel('Parmanand_Physio_NI_PatientIDs.xlsx', index=False)
print("\nSaved: Parmanand_Physio_NI_PatientIDs.xlsx")
