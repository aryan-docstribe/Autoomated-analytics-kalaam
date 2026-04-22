"""
Deeply analyze neuro_ipd_procedure_all_*.xlsx:
- Classify each task row as SURGICAL / NON_SURGICAL / GENERIC (ambiguous admission title).
- Filter for NEURO SURGERY department.
- Report unique-patient counts for surgical cases.
"""
import glob, os, re
import pandas as pd
from datetime import datetime

SRC = sorted(glob.glob('neuro_ipd_procedure_all_*.xlsx'))[-1]
print(f"Reading: {SRC}")
df = pd.read_excel(SRC)
print(f"Rows: {len(df)}  Unique patients: {df['client_uhid'].nunique()}")
print()

# ---------- Classification keywords ----------
SURGICAL_KEYWORDS = [
    # clear surgical procedures
    'surgery', 'surgical', 'resection', 'excision',
    'microdiscectomy', 'discectomy', 'laminectomy',
    'craniotomy', 'craniectomy', 'cranioplasty',
    'fusion', 'fixation', 'pedicle screw',
    'pallidotomy', 'acdf', 'burr hole', 'clipping',
    'shunt', 'stenting', 'embolisation', 'embolization',
    'thrombectomy', 'angioplasty', 'evacuation',
    'decompression', 'vertebroplasty', 'kyphoplasty',
    'deep brain stimulation', 'dbs therapy', 'dbs (',
    'nerve release', 'cts surgery', 'cavernoma',
    'tumor excision', 'tumour excision', 'tumor removal',
    'detethering', 'neuromodulation', 'orif', 'plating',
    'carotid stenting', 'root block', 'peg placement',
    'tracheostomy', 'biopsy', 'endoscopic discectomy',
    'endoscopic decompression', 'lipoma excision',
    'reconstruction', 'mass fixation',
]
NON_SURGICAL_KEYWORDS = [
    'botox', 'exercise', 'physio', 'ift', 'tens',
    'cold pack', 'hot pack', 'hot fomentation',
    'wax therapy', 'traction', 'stretching', 'strengthen',
    'rehabilitation', 'pap smear', 'uroflowmetry',
    '2d echo', 'holter', 'ecg', 'eeg',
    'ncs', 'ncv', 'emg ', ' emg', 'genetic testing',
    'foley', 'catheter', 'phlebotomy', 'lumbar puncture',
    'stellate ganglion block', 'nerve block',
    'steroid shot', 'viscosupplementation',
    'iv steroid', 'ivig', 'hemodialysis', 'gon block',
    'splint', 'ls belt', 'rt tube', 'dressing',
    'high frequency ultrasound', 'u/s stimulation',
    'trapezius', 'spasm release', 'vestibular',
    'alcohol rehabilitation', 'suture removal',
    'pac', 'steroid pulse', 'immunotherapy',
    'ferinject', 'suviray', 'epidural', 'epleys',
    'nerve conduction', 'facial nerve stimulation',
    'decannulation',
]
GENERIC_TITLES = {
    'admission advised', 'ip admission advised', 'advised admission',
    'admission', 'admit under my care', 'admit under my care in ward',
    'admit to ward', 'admit in ward.', 'admit to ward for further evaluation',
    'adv admission', 'advised admision', 'admission in ward',
    'admission in ipd', 'admission to ward', 'admission in ent',
    'admit under neurology', 'admit under neurology.',
    'with results', 'apply for clearance', 'procedure: pac',
    'major surgical profile', 'procedure: major surgical profile',
    'send pt to er',
}


def classify(title: str) -> str:
    if not isinstance(title, str):
        return 'GENERIC'
    t = title.strip().lower()
    if t in GENERIC_TITLES:
        return 'GENERIC'
    for k in SURGICAL_KEYWORDS:
        if k in t:
            # surgery + any non-surg keyword → still surgical (surgery keyword wins)
            return 'SURGICAL'
    for k in NON_SURGICAL_KEYWORDS:
        if k in t:
            return 'NON_SURGICAL'
    return 'GENERIC'


df['category'] = df['task_title'].map(classify)

print("=" * 80)
print("ROW-LEVEL classification (all 495 rows, both depts)")
print("=" * 80)
print(df.groupby(['department', 'task_type', 'category']).size().to_string())
print()

# ---------- Patient-level aggregation ----------
# A patient is "surgical" if ANY of their task rows is SURGICAL.
patient_cat = (
    df.groupby(['client_uhid', 'department'])['category']
    .apply(lambda s: 'SURGICAL' if (s == 'SURGICAL').any()
           else ('NON_SURGICAL' if (s == 'NON_SURGICAL').any() else 'GENERIC'))
    .reset_index(name='patient_category')
)
print("=" * 80)
print("PATIENT-LEVEL classification (unique patients)")
print("=" * 80)
print(patient_cat.groupby(['department', 'patient_category']).size().to_string())
print()

# ---------- Filter: surgical + NEURO SURGERY dept ----------
neurosurg_surgical = patient_cat[
    (patient_cat['department'] == 'NEURO SURGERY')
    & (patient_cat['patient_category'] == 'SURGICAL')
]
print("=" * 80)
print(f">>> UNIQUE PATIENTS — NEURO SURGERY dept AND surgical task = {len(neurosurg_surgical)}")
print("=" * 80)

# Pull their full task rows from the main df
surgical_uhids = neurosurg_surgical['client_uhid'].tolist()
out_rows = df[
    (df['department'] == 'NEURO SURGERY')
    & (df['client_uhid'].isin(surgical_uhids))
    & (df['category'] == 'SURGICAL')
].copy()

OUT_COLUMNS = [
    'client_uhid', 'name', 'phone', 'age',
    'department', 'task_type', 'doctor_name',
    'task_title', 'workflow_status',
    'patient_visit_date', 'follow_up_date',
]
out_rows = out_rows[OUT_COLUMNS].sort_values(['client_uhid', 'task_type'])

# Also the unique-patient flat roster (one row per patient, best surgical title chosen).
best = (
    df[(df['department'] == 'NEURO SURGERY') & (df['category'] == 'SURGICAL')]
    .sort_values(['client_uhid', 'task_created_at'] if 'task_created_at' in df.columns else ['client_uhid'])
    .drop_duplicates(subset=['client_uhid'], keep='first')[OUT_COLUMNS]
    .reset_index(drop=True)
)

ts = datetime.now().strftime('%Y%m%d_%H%M%S')
out_file = f"neurosurgery_surgical_classified_{ts}.xlsx"
with pd.ExcelWriter(out_file, engine='openpyxl') as w:
    best.to_excel(w, sheet_name='Unique Patients', index=False)
    out_rows.to_excel(w, sheet_name='All Surgical Rows', index=False)
    patient_cat.to_excel(w, sheet_name='Patient Category Index', index=False)

print(f"\nWritten: {out_file}")
print(f"  - Sheet 'Unique Patients'       : {len(best)} rows")
print(f"  - Sheet 'All Surgical Rows'     : {len(out_rows)} rows")
print(f"  - Sheet 'Patient Category Index': {len(patient_cat)} rows")

print()
print("Sample of unique NEURO SURGERY surgical patients:")
print(best[['client_uhid', 'name', 'task_type', 'task_title', 'workflow_status']].head(15).to_string())
