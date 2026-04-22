"""
For a given UHID list, pull ALL their tasks (any action_type) and classify each
task title for:
  - SURGICAL intent (discectomy, laminectomy, craniotomy, fusion, fixation, etc.)
  - NEUROSURGERY REFERRAL intent (referral to neuro surgery, advised neurosurgery,
    neurosurgery consult / opinion, etc.)
Then output unique patients who meet either criterion.
"""
import os, psycopg2, pandas as pd
from datetime import datetime


def env(k, d=None):
    if os.getenv(k): return os.getenv(k)
    try:
        with open('.env') as f:
            for line in f:
                line = line.strip()
                if line.startswith('#') or '=' not in line: continue
                key, val = line.split('=', 1)
                if key.strip() == k: return val.strip()
    except FileNotFoundError: pass
    return d

UHIDS = [
    'CH26004883','CH26004719','CH24029001','CH26014812','CH26014822','CH26014709',
    'CH26007602','CH26009052','CH25019924','CH25011887','CH26008841','CH23023833',
    'CH26013760','CH24038953','CH25043875','CH26013400','CH17016072','CH25031221',
    'CH26010414','CH21055948','CH25054642','CH24041029','CH26012787','CH25041201',
    'CH25009551','CH23052535','CH26005592','CH26001646','CH19016488','CH26012650',
    'CH24055660','CH26012351','CH26010940','CH25002851','CH16032533','CH25016635',
    'CH23014149','CH25034154','CH14004012','CH22045619','CH23043991','CH25020620',
    'CH23046175','CH17013418','CH26009475','CH25032758','CH25044603','CH16009934',
    'CH26008624','CH24036426','CH25033987','CH25029909','CH26007520','CH26006903',
    'CH23019175','CH24004077','CH26006052',
]
print(f"Input UHIDs: {len(UHIDS)}")

QUERY = """
SELECT
    p.client_uhid,
    p.name,
    p.phone,
    p.age,
    COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown') AS department,
    pv.doctor_name,
    va.action_type   AS task_type,
    va.title         AS task_title,
    va.workflow_status,
    (pv.visit_date AT TIME ZONE 'Asia/Kolkata')::date AS visit_date,
    va.follow_up_date,
    va.created_at
FROM public.visits_actions va
INNER JOIN public.patients       p  ON p.id  = va.patient_id
LEFT  JOIN public.patient_visits pv ON pv.id = va.visit_id
WHERE p.client_uhid = ANY(%s)
ORDER BY p.client_uhid, va.created_at DESC;
"""

conn = psycopg2.connect(
    host=env('DB_HOST'), port=env('DB_PORT', '5432'),
    database=env('DB_NAME'), user=env('DB_USER'),
    password=env('DB_PASSWORD'), connect_timeout=15,
)
df = pd.read_sql(QUERY, conn, params=(UHIDS,))
conn.close()
print(f"Fetched {len(df)} task rows for {df['client_uhid'].nunique()} patients")

# ----- Classification -----
SURGICAL_KEYWORDS = [
    'surgery', 'surgical', 'resection', 'excision',
    'microdiscectomy', 'discectomy', 'laminectomy',
    'craniotomy', 'craniectomy', 'cranioplasty',
    'fusion', 'fixation', 'pedicle screw',
    'pallidotomy', 'acdf', 'burr hole', 'clipping',
    'shunt', 'stenting', 'embolisation', 'embolization',
    'thrombectomy', 'angioplasty', 'evacuation',
    'decompression', 'vertebroplasty', 'kyphoplasty',
    'deep brain stimulation', 'dbs therapy', 'dbs (', ' dbs',
    'nerve release', 'cts surgery', 'cavernoma',
    'tumor excision', 'tumour excision', 'tumor removal',
    'detethering', 'neuromodulation', 'orif', 'plating',
    'carotid stenting', 'peg placement', 'tracheostomy',
    'endoscopic discectomy', 'endoscopic decompression',
    'lipoma excision', 'mass fixation',
]
# referral-intent keywords (combined with neuro-surgery cue)
REFERRAL_CUES = [' refer', 'referr', 'consult', 'opinion', 'review by', 'reviewed by', 'under care of']
NEUROSURG_CUES = ['neuro surgery', 'neurosurgery', 'neuro-surgery', 'neurosurgeon', 'neuro surgeon']

def classify(title: str):
    if not isinstance(title, str): return 'OTHER'
    t = title.lower()
    is_surg = any(k in t for k in SURGICAL_KEYWORDS)
    is_ref_ns = (any(c in t for c in REFERRAL_CUES) and any(n in t for n in NEUROSURG_CUES)) \
                or any(n in t for n in NEUROSURG_CUES)
    if is_surg and is_ref_ns: return 'SURGICAL+NEUROSURG_REF'
    if is_surg: return 'SURGICAL'
    if is_ref_ns: return 'NEUROSURG_REF'
    return 'OTHER'

df['category'] = df['task_title'].map(classify)

# ----- Per-patient verdict -----
def patient_verdict(cats):
    s = set(cats)
    if 'SURGICAL+NEUROSURG_REF' in s: return 'SURGICAL & NEUROSURG_REF'
    if 'SURGICAL' in s and 'NEUROSURG_REF' in s: return 'SURGICAL & NEUROSURG_REF'
    if 'SURGICAL' in s: return 'SURGICAL'
    if 'NEUROSURG_REF' in s: return 'NEUROSURG_REF'
    return 'OTHER'

verdict = (
    df.groupby('client_uhid')['category']
      .apply(patient_verdict).reset_index(name='verdict')
)

print("\n--- Patient-level verdict ---")
print(verdict['verdict'].value_counts().to_string())

qualifying = verdict[verdict['verdict'] != 'OTHER']['client_uhid'].tolist()
not_qualifying = verdict[verdict['verdict'] == 'OTHER']['client_uhid'].tolist()

print(f"\nQualifying (surgical OR neurosurg-referral): {len(qualifying)}")
print(f"Not qualifying (other)                      : {len(not_qualifying)}")

# ----- Build output sheets -----
# Sheet 1: Unique qualifying patients — one row per patient with verdict + best evidence title
df_qual = df[df['client_uhid'].isin(qualifying)].copy()
# pick best evidence row per patient: SURGICAL+REF > SURGICAL > NEUROSURG_REF, then most recent
cat_rank = {'SURGICAL+NEUROSURG_REF': 3, 'SURGICAL': 2, 'NEUROSURG_REF': 1, 'OTHER': 0}
df_qual['_rank'] = df_qual['category'].map(cat_rank)
df_qual = df_qual.sort_values(['client_uhid', '_rank', 'created_at'], ascending=[True, False, False])
best = df_qual.drop_duplicates(subset=['client_uhid'], keep='first').drop(columns=['_rank'])
best = best.merge(verdict, on='client_uhid')

OUT_COLUMNS = [
    'client_uhid', 'name', 'phone', 'age',
    'department', 'doctor_name', 'task_type',
    'task_title', 'category', 'verdict',
    'workflow_status', 'visit_date', 'follow_up_date',
]
best_out = best[OUT_COLUMNS].reset_index(drop=True)

# Sheet 2: all qualifying task rows (evidence)
evidence = df_qual[df_qual['category'] != 'OTHER'][
    ['client_uhid','name','department','doctor_name','task_type','task_title',
     'category','workflow_status','visit_date','follow_up_date']
].reset_index(drop=True)

# Sheet 3: not-qualifying patients (for audit)
not_qual_df = df[df['client_uhid'].isin(not_qualifying)].copy()
not_qual_summary = (
    not_qual_df.groupby(['client_uhid','name'])
      .agg(task_count=('task_title','size'),
           task_types=('task_type', lambda s: ', '.join(sorted(set(s.dropna())))),
           sample_titles=('task_title', lambda s: ' | '.join(list(s.dropna().unique())[:3])))
      .reset_index()
)

ts = datetime.now().strftime('%Y%m%d_%H%M%S')
out = f"surgical_neurosurg_referral_{ts}.xlsx"
with pd.ExcelWriter(out, engine='openpyxl') as w:
    best_out.to_excel(w, sheet_name='Qualifying Patients', index=False)
    evidence.to_excel(w, sheet_name='Evidence Rows', index=False)
    not_qual_summary.to_excel(w, sheet_name='Not Qualifying', index=False)

print(f"\nWritten: {out}")
print(f"  Sheet 'Qualifying Patients': {len(best_out)}")
print(f"  Sheet 'Evidence Rows'      : {len(evidence)}")
print(f"  Sheet 'Not Qualifying'     : {len(not_qual_summary)}")

print("\n--- Qualifying patients (verdict + evidence title) ---")
print(best_out[['client_uhid','name','verdict','task_type','task_title']].to_string())
