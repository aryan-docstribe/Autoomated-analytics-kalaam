import os
import psycopg2
import pandas as pd
from datetime import date
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

conn = psycopg2.connect(
    host=os.getenv('DB_HOST'), database='sushruta-pilot',
    user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
    port=os.getenv('DB_PORT'), connect_timeout=10
)

print('Fetching SPH raw data from 1 May 2026...')

df = pd.read_sql("""
SELECT
    -- Visit info
    ov.id                                                               AS visit_id,
    ov.visit_date,
    (ov.visit_time AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')     AS visit_time_ist,
    (ov.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')     AS advised_date_created_at,
    ov.visit_type,
    ov.status                                                           AS visit_status,

    -- Patient info
    p.uhid,
    TRIM(CONCAT(p.first_name, ' ', COALESCE(p.middle_name, ''), ' ', COALESCE(p.last_name, ''))) AS patient_name,
    p.mobile,
    p.alternate_mobile,
    p.gender,
    p.date_of_birth,
    p.estimated_age,
    p.blood_group,
    p.address,
    p.city,
    p.state,
    p.pincode,
    p.email,
    p.occupation,
    p.registration_source,
    (p.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')      AS patient_registered_at,

    -- Doctor / Department info
    c.full_name                                                         AS doctor_name,
    c.speciality                                                        AS department,
    c.designation,
    c.qualification,
    c.center_code,

    -- Clinical notes
    ocn.chief_complaint,
    ocn.history_of_present_illness,
    ocn.past_medical_history,
    ocn.examination_findings,
    ocn.assessment,
    ocn.plan,

    -- Diagnosis
    od.icd_code,
    od.diagnosis_text,
    od.diagnosis_type,

    -- Prescription
    op.id                                                               AS prescription_id,
    (op.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')     AS prescription_created_at

FROM public.opd_visits ov
JOIN  public.consultants c        ON c.id = ov.consultant_id AND c.center_code = 'SPH'
JOIN  public.patients p           ON p.id = ov.patient_id
LEFT JOIN public.opd_clinical_notes ocn ON ocn.visit_id = ov.id
LEFT JOIN public.opd_diagnoses od       ON od.visit_id  = ov.id AND od.is_active = true
LEFT JOIN public.opd_prescriptions op   ON op.visit_id  = ov.id AND op.is_deleted = false

WHERE ov.visit_date >= '2026-05-01'
AND   ov.is_deleted  = false
AND   p.is_deleted   = false

ORDER BY ov.visit_date DESC, ov.visit_time DESC, p.uhid
""", conn)

# Prescription items (separate — one row per drug)
rx_df = pd.read_sql("""
SELECT
    ov.id           AS visit_id,
    ov.visit_date,
    p.uhid,
    TRIM(CONCAT(p.first_name, ' ', COALESCE(p.middle_name, ''), ' ', COALESCE(p.last_name, ''))) AS patient_name,
    c.full_name     AS doctor_name,
    c.speciality    AS department,
    pi.drug_name,
    pi.dose,
    pi.frequency,
    pi.duration,
    pi.route,
    pi.instructions,
    (pi.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS prescribed_at
FROM public.opd_prescription_items pi
JOIN public.opd_prescriptions op ON op.id = pi.prescription_id AND op.is_deleted = false
JOIN public.opd_visits ov        ON ov.id = op.visit_id AND ov.is_deleted = false
JOIN public.consultants c        ON c.id  = ov.consultant_id AND c.center_code = 'SPH'
JOIN public.patients p           ON p.id  = ov.patient_id
WHERE ov.visit_date >= '2026-05-01'
AND   p.is_deleted = false
ORDER BY ov.visit_date DESC, p.uhid, pi.drug_name
""", conn)

conn.close()
print(f'  Main visits rows : {len(df):,}')
print(f'  Prescription items: {len(rx_df):,}')

# ── Excel ────────────────────────────────────────────────────────────────────
def thin_border():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def hdr(cell, text, bg='1F4E78', fc='FFFFFF'):
    cell.value = text
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=True, color=fc)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = thin_border()

def dat(cell, value, bg=None, left=False):
    cell.value = value
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=10)
    cell.alignment = Alignment(horizontal='left' if left else 'center',
                                vertical='center', wrap_text=False)
    cell.border = thin_border()

def fmt(v):
    if v is None or (isinstance(v, float) and str(v) == 'nan'):
        return ''
    if hasattr(v, 'strftime'):
        try:
            return v.strftime('%d-%m-%Y %H:%M')
        except Exception:
            return str(v)
    return v

def write_raw_sheet(wb, sheet_name, data_df, title):
    ws = wb.create_sheet(sheet_name)
    cols = list(data_df.columns)
    nc   = len(cols)

    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
    ws['A1'] = f'{title}  |  SPH Center  |  01 May 2026 - {date.today().strftime("%d %b %Y")}  |  {len(data_df):,} rows'
    ws['A1'].fill      = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    ws['A1'].font      = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws['A1'].border    = thin_border()
    ws.row_dimensions[1].height = 24

    # Header row
    for ci, col in enumerate(cols, 1):
        hdr(ws.cell(2, ci), col.replace('_', ' ').upper(), bg='B4C7E7', fc='000000')
    ws.row_dimensions[2].height = 32

    # Data rows
    for ri, (_, row) in enumerate(data_df.iterrows()):
        r   = ri + 3
        bg  = 'F2F2F2' if ri % 2 == 0 else None
        for ci, col in enumerate(cols, 1):
            v = row[col]
            if pd.isna(v):
                v = ''
            else:
                v = fmt(v)
            left = col in ('patient_name','doctor_name','department','address','city',
                           'chief_complaint','history_of_present_illness','past_medical_history',
                           'examination_findings','assessment','plan','diagnosis_text',
                           'drug_name','instructions','qualification','designation','occupation',
                           'email','registration_source','visit_id','prescription_id','uhid')
            dat(ws.cell(r, ci), v, bg=bg, left=left)

    ws.row_dimensions[2].height = 30
    ws.freeze_panes = 'A3'
    return ws

wb = Workbook()

# ── Sheet 1: Full visits raw data ────────────────────────────────────────────
ws1 = write_raw_sheet(wb, 'OPD Visits Raw', df, 'OPD Visits — Raw Data')

# Set column widths for sheet 1
widths = {
    'visit_id': 36, 'visit_date': 13, 'visit_time_ist': 18,
    'advised_date_created_at': 20, 'visit_type': 12, 'visit_status': 12,
    'uhid': 14, 'patient_name': 26, 'mobile': 14, 'alternate_mobile': 16,
    'gender': 9, 'date_of_birth': 13, 'estimated_age': 12, 'blood_group': 11,
    'address': 30, 'city': 14, 'state': 14, 'pincode': 10, 'email': 24,
    'occupation': 16, 'registration_source': 18, 'patient_registered_at': 20,
    'doctor_name': 26, 'department': 22, 'designation': 18, 'qualification': 20,
    'center_code': 12,
    'chief_complaint': 36, 'history_of_present_illness': 36,
    'past_medical_history': 36, 'examination_findings': 36,
    'assessment': 36, 'plan': 36,
    'icd_code': 12, 'diagnosis_text': 30, 'diagnosis_type': 14,
    'prescription_id': 36, 'prescription_created_at': 20,
}
for ci, col in enumerate(df.columns, 1):
    ws1.column_dimensions[get_column_letter(ci)].width = widths.get(col, 16)

# ── Sheet 2: Prescription items raw data ────────────────────────────────────
ws2 = write_raw_sheet(wb, 'Prescriptions Raw', rx_df, 'Prescription Items — Raw Data')
rx_widths = {
    'visit_id': 36, 'visit_date': 13, 'uhid': 14, 'patient_name': 26,
    'doctor_name': 26, 'department': 22, 'drug_name': 28, 'dose': 12,
    'frequency': 14, 'duration': 12, 'route': 12, 'instructions': 34,
    'prescribed_at': 20,
}
for ci, col in enumerate(rx_df.columns, 1):
    ws2.column_dimensions[get_column_letter(ci)].width = rx_widths.get(col, 16)

if 'Sheet' in wb.sheetnames:
    del wb['Sheet']

fname = f'SPH_Raw_Data_01May2026_to_{date.today().strftime("%d%b%Y")}.xlsx'
wb.save(fname)
print(f'Saved: {fname}')
