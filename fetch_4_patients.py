import os, json, psycopg2, psycopg2.extras
from dotenv import load_dotenv

load_dotenv(dotenv_path=".env")

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'),
    database=os.getenv('DB_NAME'),
    user=os.getenv('DB_USER'),
    password=os.getenv('DB_PASSWORD'),
    port=os.getenv('DB_PORT', '5432')
)

patient_ids = [
    'f09e6da0-b8d6-4734-981d-64883d913bb5',
    '762102f8-782e-4c3e-8c86-e231949d1a90',
    '4fa47226-6152-4fa2-96ff-4c0268c48e89',
    'd399d1ae-9508-4ac5-9d55-2c35c9bfced1'
]

sql = """
WITH ip_prescriptions AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id::text AS patient_id,
        p.client_uhid,
        p.name AS patient_name,
        pv.doctor_name,
        pv.department,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.extraction_method,
        'ip_admission_task' AS source
    FROM visits_actions va
    JOIN patient_visits pv ON pv.id = va.visit_id
    JOIN prescriptions pr ON pr.id = pv.prescription_id
    JOIN patients p ON p.id = va.patient_id
    WHERE va.patient_id = ANY(%s::uuid[])
      AND va.action_type = 'ip_admission'
      AND va.workflow_type = 'ipd'
      AND pr.extracted_data IS NOT NULL
    ORDER BY va.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
),
fallback_prescriptions AS (
    SELECT DISTINCT ON (pv.patient_id)
        pv.patient_id::text AS patient_id,
        p.client_uhid,
        p.name AS patient_name,
        pv.doctor_name,
        pv.department,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.extraction_method,
        'fallback_latest_prescription' AS source
    FROM patient_visits pv
    JOIN prescriptions pr ON pr.id = pv.prescription_id
    JOIN patients p ON p.id = pv.patient_id
    WHERE pv.patient_id = ANY(%s::uuid[])
      AND pr.extracted_data IS NOT NULL
    ORDER BY pv.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
)
SELECT
    COALESCE(ip.patient_id, fb.patient_id) AS patient_id,
    COALESCE(ip.client_uhid, fb.client_uhid) AS client_uhid,
    COALESCE(ip.patient_name, fb.patient_name) AS patient_name,
    COALESCE(ip.doctor_name, fb.doctor_name) AS doctor_name,
    COALESCE(ip.department, fb.department) AS department,
    COALESCE(ip.extracted_data, fb.extracted_data) AS extracted_data,
    COALESCE(ip.ip_admission_advised, fb.ip_admission_advised) AS ip_admission_advised,
    COALESCE(ip.extraction_method, fb.extraction_method) AS extraction_method,
    COALESCE(ip.source, fb.source) AS source
FROM fallback_prescriptions fb
LEFT JOIN ip_prescriptions ip USING (patient_id)
ORDER BY patient_id;
"""

with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
    cur.execute(sql, (patient_ids, patient_ids))
    rows = cur.fetchall()

print(f'Found {len(rows)} rows\n')
for row in rows:
    print('=' * 80)
    print(f'patient_id         : {row["patient_id"]}')
    print(f'client_uhid        : {row["client_uhid"]}')
    print(f'patient_name       : {row["patient_name"]}')
    print(f'doctor_name        : {row["doctor_name"]}')
    print(f'department         : {row["department"]}')
    print(f'ip_admission_advised: {row["ip_admission_advised"]}')
    print(f'extraction_method  : {row["extraction_method"]}')
    print(f'source             : {row["source"]}')
    ed = row['extracted_data']
    if ed:
        print(f'extracted_data:\n{json.dumps(ed, ensure_ascii=False, indent=2)}')
    else:
        print('extracted_data: NULL')

conn.close()
print('\nDone.')
