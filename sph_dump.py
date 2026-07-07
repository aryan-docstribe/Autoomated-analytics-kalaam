import os
import psycopg2
import pandas as pd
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

print('Fetching OPD Visits...')
opd_df = pd.read_sql("""
SELECT
    ov.id                                                            AS visit_id,
    ov.visit_date,
    (ov.visit_time AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')  AS visit_time_ist,
    ov.visit_type,
    ov.status                                                        AS visit_status,
    p.uhid,
    p.first_name || ' ' || COALESCE(p.last_name, '')                AS patient_name,
    p.mobile,
    p.gender,
    p.date_of_birth,
    c.full_name                                                      AS consultant_name,
    c.speciality,
    c.center_code,
    op.id                                                            AS prescription_id,
    (op.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')  AS prescription_created_at,
    (ov.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')  AS visit_created_at
FROM public.opd_visits ov
JOIN public.consultants c     ON c.id = ov.consultant_id AND c.center_code = 'SPH'
JOIN public.patients p        ON p.id = ov.patient_id
LEFT JOIN public.opd_prescriptions op ON op.visit_id = ov.id AND op.is_deleted = false
WHERE ov.visit_date >= '2026-05-01'
AND ov.is_deleted = false
AND p.is_deleted = false
ORDER BY ov.visit_date DESC, ov.visit_time DESC
""", conn)
print(f'  OPD Visits: {len(opd_df)}')

print('Fetching New Patients...')
pat_df = pd.read_sql("""
SELECT
    p.uhid,
    p.first_name || ' ' || COALESCE(p.last_name, '') AS patient_name,
    p.mobile,
    p.gender,
    p.date_of_birth,
    p.city,
    p.registration_source,
    p.registration_status,
    (p.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS registered_at_ist,
    p.created_by
FROM public.patients p
WHERE p.created_at >= '2026-05-01 00:00:00+00'
AND p.is_deleted = false
ORDER BY p.created_at DESC
""", conn)
print(f'  New Patients: {len(pat_df)}')

print('Fetching Appointments...')
appt_df = pd.read_sql("""
SELECT
    a.id                                                            AS appointment_id,
    a.appointment_date,
    a.appointment_type,
    a.status,
    a.visit_type,
    a.token_number,
    p.uhid,
    p.first_name || ' ' || COALESCE(p.last_name, '')               AS patient_name,
    p.mobile,
    c.full_name                                                     AS consultant_name,
    c.speciality,
    (a.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')  AS booked_at_ist
FROM public.appointments a
JOIN public.consultants c ON c.id = a.consultant_id AND c.center_code = 'SPH'
JOIN public.patients p    ON p.id = a.patient_id
WHERE a.appointment_date >= '2026-05-01'
AND p.is_deleted = false
ORDER BY a.appointment_date DESC
""", conn)
print(f'  Appointments: {len(appt_df)}')

print('Fetching Clinical Notes...')
notes_df = pd.read_sql("""
SELECT
    ov.visit_date,
    p.uhid,
    p.first_name || ' ' || COALESCE(p.last_name, '') AS patient_name,
    c.full_name                                       AS consultant_name,
    c.speciality,
    ocn.chief_complaint,
    ocn.history_of_present_illness,
    ocn.examination_findings,
    ocn.assessment,
    ocn.plan,
    (ocn.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS created_at_ist
FROM public.opd_clinical_notes ocn
JOIN public.opd_visits ov  ON ov.id = ocn.visit_id AND ov.is_deleted = false
JOIN public.consultants c  ON c.id = ov.consultant_id AND c.center_code = 'SPH'
JOIN public.patients p     ON p.id = ov.patient_id
WHERE ov.visit_date >= '2026-05-01'
AND p.is_deleted = false
ORDER BY ov.visit_date DESC
""", conn)
print(f'  Clinical Notes: {len(notes_df)}')

print('Fetching Vitals...')
vitals_df = pd.read_sql("""
SELECT
    ov.visit_date,
    p.uhid,
    p.first_name || ' ' || COALESCE(p.last_name, '') AS patient_name,
    c.full_name   AS consultant_name,
    v.temperature, v.pulse_rate, v.respiratory_rate,
    v.systolic_bp, v.diastolic_bp, v.spo2,
    v.weight_kg, v.height_cm,
    (v.recorded_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS recorded_at_ist
FROM public.opd_vitals v
JOIN public.opd_visits ov  ON ov.id = v.visit_id AND ov.is_deleted = false
JOIN public.consultants c  ON c.id = ov.consultant_id AND c.center_code = 'SPH'
JOIN public.patients p     ON p.id = ov.patient_id
WHERE ov.visit_date >= '2026-05-01'
AND p.is_deleted = false
ORDER BY ov.visit_date DESC
""", conn)
print(f'  Vitals: {len(vitals_df)}')

print('Fetching Prescription Items...')
rx_df = pd.read_sql("""
SELECT
    ov.visit_date,
    p.uhid,
    p.first_name || ' ' || COALESCE(p.last_name, '') AS patient_name,
    c.full_name   AS consultant_name,
    c.speciality,
    pi.drug_name,
    pi.dose,
    pi.frequency,
    pi.duration,
    pi.route,
    pi.instructions
FROM public.opd_prescription_items pi
JOIN public.opd_prescriptions op ON op.id = pi.prescription_id AND op.is_deleted = false
JOIN public.opd_visits ov        ON ov.id = op.visit_id AND ov.is_deleted = false
JOIN public.consultants c        ON c.id = ov.consultant_id AND c.center_code = 'SPH'
JOIN public.patients p           ON p.id = ov.patient_id
WHERE ov.visit_date >= '2026-05-01'
AND p.is_deleted = false
ORDER BY ov.visit_date DESC
""", conn)
print(f'  Prescription Items: {len(rx_df)}')

conn.close()
print()
print('Building Excel...')

COLORS = {
    'dark_blue': '1F4E78', 'light_blue_2': 'B4C7E7',
    'light_blue': 'D6E4F5', 'white': 'FFFFFF',
    'black': '000000', 'gray': 'F2F2F2',
}

def thin():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def sc(cell, bg=None, fc='000000', bold=False, h='center', wrap=True):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=h, vertical='center', wrap_text=wrap)
    cell.border = thin()

def write_sheet(wb, sheet_name, df, title, col_widths=None, left_cols=None):
    ws = wb.create_sheet(sheet_name)
    cols = list(df.columns)
    nc = len(cols)
    left_cols = left_cols or []

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
    ws['A1'] = f'{title}  ({len(df):,} records)  |  SPH Center  |  01 May 2026 onwards'
    sc(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws.row_dimensions[1].height = 22

    for ci, col in enumerate(cols, 1):
        sc(ws.cell(2, ci, value=col.replace('_', ' ').title()),
           bg=COLORS['light_blue_2'], bold=True)

    for ri, (_, row) in enumerate(df.iterrows()):
        r = ri + 3
        bg = COLORS['gray'] if ri % 2 == 0 else None
        for ci, col in enumerate(cols, 1):
            v = row[col]
            if pd.isna(v):
                v = ''
            elif hasattr(v, 'strftime'):
                try:
                    v = v.strftime('%d-%m-%Y %H:%M')
                except Exception:
                    v = str(v)
            ws.cell(r, ci, value=str(v) if not isinstance(v, (int, float)) else v)
            sc(ws.cell(r, ci), bg=bg,
               h='left' if col in left_cols else 'center', wrap=False)

    tr = len(df) + 3
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=nc)
    ws.cell(tr, 1).value = f'Total Records: {len(df):,}'
    sc(ws.cell(tr, 1), bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)

    if col_widths:
        for ci, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
    else:
        for ci in range(1, nc + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 18

wb = Workbook()

# Summary sheet
ws_sum = wb.create_sheet('Summary', 0)
ws_sum.merge_cells('A1:C1')
ws_sum['A1'] = 'SPH Center Data Dump  |  01 May 2026 to Today  |  sushruta-pilot DB'
sc(ws_sum['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
ws_sum.row_dimensions[1].height = 24

ws_sum.cell(2, 1).value = 'Dataset'
ws_sum.cell(2, 2).value = 'Record Count'
sc(ws_sum.cell(2, 1), bg=COLORS['light_blue_2'], bold=True)
sc(ws_sum.cell(2, 2), bg=COLORS['light_blue_2'], bold=True)
sc(ws_sum.cell(2, 3), bg=COLORS['light_blue_2'])

rows = [
    ('OPD Visits', len(opd_df)),
    ('New Patients Registered', len(pat_df)),
    ('Appointments', len(appt_df)),
    ('Clinical Notes', len(notes_df)),
    ('Vitals Recorded', len(vitals_df)),
    ('Prescription Items', len(rx_df)),
]
for i, (label, cnt) in enumerate(rows, start=3):
    bg = COLORS['light_blue'] if i % 2 == 0 else None
    sc(ws_sum.cell(i, 1, value=label), bg=bg, h='left', bold=True)
    sc(ws_sum.cell(i, 2, value=cnt),   bg=bg, bold=True)
    sc(ws_sum.cell(i, 3), bg=bg)

ws_sum.column_dimensions['A'].width = 32
ws_sum.column_dimensions['B'].width = 20
ws_sum.column_dimensions['C'].width = 10

write_sheet(wb, 'OPD Visits', opd_df, 'OPD Visits',
    col_widths=[38,14,22,14,16,14,26,14,10,14,28,20,10,38,22,22],
    left_cols=['patient_name','consultant_name','visit_id','prescription_id'])

write_sheet(wb, 'New Patients', pat_df, 'New Patient Registrations',
    col_widths=[14,26,14,10,14,16,18,18,22,20],
    left_cols=['patient_name','created_by'])

write_sheet(wb, 'Appointments', appt_df, 'Appointments',
    col_widths=[38,14,12,14,14,10,14,26,14,28,20,22],
    left_cols=['patient_name','consultant_name','appointment_id'])

write_sheet(wb, 'Clinical Notes', notes_df, 'Clinical Notes',
    col_widths=[14,14,26,28,20,40,40,40,40,40,22],
    left_cols=['patient_name','consultant_name','chief_complaint',
               'history_of_present_illness','examination_findings','assessment','plan'])

write_sheet(wb, 'Vitals', vitals_df, 'Vitals',
    col_widths=[14,14,26,26,12,12,14,12,14,10,12,12,10,22],
    left_cols=['patient_name','consultant_name'])

write_sheet(wb, 'Prescription Items', rx_df, 'Prescription Items',
    col_widths=[14,14,26,28,20,26,16,18,14,30,10],
    left_cols=['patient_name','consultant_name','drug_name','instructions'])

if 'Sheet' in wb.sheetnames:
    del wb['Sheet']

fname = 'SPH_DataDump_01May2026_to_Today.xlsx'
wb.save(fname)
print(f'Saved: {fname}')
