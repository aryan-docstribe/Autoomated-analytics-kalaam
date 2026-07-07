import re, os, json, psycopg2, psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv(dotenv_path=".env")

RAW_IDS = """
4f138e46-1f4e-47a2-b77b-189eb517044b

"""
# ─────────────────────────────────────────────────────────────────────────────

OUTPUT_FILE = "patient_query_output.xlsx"

UUID_RE = re.compile(r'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}', re.I)
PATIENT_IDS = UUID_RE.findall(RAW_IDS)
if not PATIENT_IDS:
    raise SystemExit("No valid UUIDs found in RAW_IDS.")

SQL = """
WITH ip_prescriptions AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id::text AS patient_id,
        p.client_uhid, p.name AS patient_name,
        pv.doctor_name, pv.department,
        pr.extracted_data
    FROM visits_actions va
    JOIN patient_visits pv ON pv.id  = va.visit_id
    JOIN prescriptions  pr ON pr.id  = pv.prescription_id
    JOIN patients        p ON  p.id  = va.patient_id
    WHERE va.patient_id  = ANY(%s::uuid[])
      AND va.action_type   = 'ip_admission'
      AND va.workflow_type = 'ipd'
      AND pr.extracted_data IS NOT NULL
    ORDER BY va.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
),
fallback AS (
    SELECT DISTINCT ON (pv.patient_id)
        pv.patient_id::text AS patient_id,
        p.client_uhid, p.name AS patient_name,
        pv.doctor_name, pv.department,
        pr.extracted_data
    FROM patient_visits pv
    JOIN prescriptions pr ON pr.id = pv.prescription_id
    JOIN patients       p ON  p.id = pv.patient_id
    WHERE pv.patient_id = ANY(%s::uuid[])
      AND pr.extracted_data IS NOT NULL
    ORDER BY pv.patient_id, pv.visit_date DESC NULLS LAST, pr.created_at DESC
)
SELECT
    COALESCE(ip.patient_id,           fb.patient_id)           AS patient_id,
    COALESCE(ip.client_uhid,          fb.client_uhid)          AS client_uhid,
    COALESCE(ip.patient_name,         fb.patient_name)         AS patient_name,
    COALESCE(ip.doctor_name,          fb.doctor_name)          AS doctor_name,
    COALESCE(ip.department,           fb.department)           AS department,
    COALESCE(ip.extracted_data,       fb.extracted_data)       AS extracted_data
FROM fallback fb
LEFT JOIN ip_prescriptions ip USING (patient_id)
ORDER BY department, doctor_name, patient_name;
"""

conn = psycopg2.connect(
    host='34.93.65.151', database='ramaiah-pilot',
    user='postgres', password=')IKS]x2fkTk7Uj6i',
    port='5432',
)
with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
    cur.execute(SQL, (PATIENT_IDS, PATIENT_IDS))
    rows = cur.fetchall()
conn.close()


# ── helpers ───────────────────────────────────────────────────────────────────

def flat(val):
    if val is None:
        return ''
    if isinstance(val, list):
        parts = []
        for item in val:
            if isinstance(item, dict):
                name = item.get('name') or item.get('value') or ''
                cat  = item.get('category') or ''
                parts.append(f'{name} [{cat}]' if cat else name)
            else:
                parts.append(str(item))
        return '\n'.join(p for p in parts if p)
    if isinstance(val, dict):
        return json.dumps(val, ensure_ascii=False)
    return str(val)

def med_str(meds):
    if not meds:
        return ''
    lines = []
    for m in meds:
        p = [m.get('name', '')]
        if m.get('dosage'):       p.append(m['dosage'])
        if m.get('frequency'):    p.append(m['frequency'])
        if m.get('duration'):     p.append('x ' + m['duration'])
        if m.get('instructions'): p.append('(' + m['instructions'] + ')')
        lines.append(' | '.join(x for x in p if x))
    return '\n'.join(lines)

def exam_str(findings):
    if not findings:
        return ''
    return '\n'.join(f"{x.get('name', '')}: {x.get('value', '')}" for x in findings)

def vitals_str(v):
    if not v:
        return ''
    keys = ['blood_pressure', 'pulse', 'spo2', 'weight', 'height',
            'bmi', 'temperature', 'respiratory_rate', 'random_blood_sugar']
    return '\n'.join(k.replace('_', ' ').title() + ': ' + str(v[k]) for k in keys if v.get(k))

def g(ed, key, default=''):
    return (ed or {}).get(key, default)

def demo(ed, k):
    return g(g(ed, 'patient_demographics', {}), k, '')


# ── column definitions ────────────────────────────────────────────────────────

COLS = [
    ('Patient ID',                36, lambda r, e: r['patient_id']),
    ('Client UHID',               14, lambda r, e: r['client_uhid'] or ''),
    ('Patient Name',              24, lambda r, e: r['patient_name'] or ''),
    ('Doctor',                    30, lambda r, e: r['doctor_name'] or ''),
    ('Department',                22, lambda r, e: r['department'] or ''),
    ('extracted_data (JSON)',     120, lambda r, e: json.dumps(e, ensure_ascii=False, indent=2) if e else 'NOT FOUND'),
]


# ── style helper ──────────────────────────────────────────────────────────────

CLR = {
    'dark': '1F4E78', 'hdr': '2E75B6', 'wht': 'FFFFFF',
    'even': 'EBF3FB', 'odd':  'FFFFFF', 'miss': 'FCE4D6',
}

def st(cell, bg=None, fc='000000', bold=False, ah='left', sz=10):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=sz, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='top', wrap_text=True)
    s = Side(style='thin')
    cell.border = Border(left=s, right=s, top=s, bottom=s)


# ── build workbook ────────────────────────────────────────────────────────────

wb = Workbook()
ws = wb.active
ws.title = 'Patient Data'
lc = get_column_letter(len(COLS))

ws.merge_cells(f'A1:{lc}1')
ws['A1'] = f'Continental Pilot — Patient Extracted Data  ({len(PATIENT_IDS)} IDs queried | {len(rows)} found)'
st(ws['A1'], bg=CLR['dark'], fc=CLR['wht'], bold=True, ah='center', sz=13)
ws.row_dimensions[1].height = 28

for ci, (hdr, w, _) in enumerate(COLS, 1):
    st(ws.cell(row=2, column=ci, value=hdr),
       bg=CLR['hdr'], fc=CLR['wht'], bold=True, ah='center', sz=10)
    ws.column_dimensions[get_column_letter(ci)].width = w
ws.row_dimensions[2].height = 30

for ri, row in enumerate(rows, start=3):
    ed  = row['extracted_data']
    has = ed is not None
    bg  = (CLR['even'] if ri % 2 == 0 else CLR['odd']) if has else CLR['miss']
    for ci, (_, __, fn) in enumerate(COLS, 1):
        try:
            val = fn(row, ed) if has else ('NOT FOUND' if ci == 1 else '')
        except Exception:
            val = ''
        st(ws.cell(row=ri, column=ci, value=val), bg=bg)
    ws.row_dimensions[ri].height = 15

ws.freeze_panes = 'A3'
wb.save(OUTPUT_FILE)
print(f"Saved: {OUTPUT_FILE}  ({len(rows)} patients)")
