"""
Parmanand DB — Follow-up new bucket dump
  - action_type = 'follow_up'
  - All 4 status columns = 'new'
  - last_visit_date between 2026-06-15 and 2026-06-20 (inclusive)

Columns: name, phone, client_uhid, patient_id, doctor, department,
         last_visit_date, task_type, follow_up_remark
"""

import psycopg2
import psycopg2.extras
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DB = dict(
    host='34.93.65.151',
    port=5432,
    database='parmanand',
    user='postgres',
    password=')IKS]x2fkTk7Uj6i',
)

SQL = """
SELECT DISTINCT ON (p.id)
    p.id                                                      AS patient_id,
    COALESCE(p.client_uhid, p.uhid)                           AS client_uhid,
    p.name                                                    AS name,
    p.phone                                                   AS phone,
    COALESCE(NULLIF(TRIM(pv.doctor_name), ''),
             NULLIF(p.last_visit ->> 'doctor_name', ''))      AS doctor,
    COALESCE(NULLIF(TRIM(pv.department), ''),
             NULLIF(p.last_visit ->> 'department', ''))       AS department,
    p.last_visit_date                                         AS last_visit_date,
    va.action_type                                            AS task_type,
    ch.remarks                                                AS follow_up_remark
FROM visits_actions va
JOIN patients p              ON p.id = va.patient_id
LEFT JOIN patient_visits pv  ON pv.id = va.visit_id
LEFT JOIN LATERAL (
    SELECT ch2.remarks
    FROM call_history ch2
    WHERE ch2.patient_id = va.patient_id
      AND EXISTS (
          SELECT 1
          FROM jsonb_array_elements_text(ch2.meta_data->'selected_actions') sa
          WHERE sa = va.id::text
      )
      AND NULLIF(TRIM(ch2.remarks), '') IS NOT NULL
    ORDER BY ch2.created_at DESC
    LIMIT 1
) ch ON true
WHERE va.action_type                   = 'follow_up'
  AND va.workflow_status               = 'new'
  AND va.workflow_sub_status           = 'new'
  AND va.workflow_secondary_status     = 'new'
  AND va.workflow_secondary_sub_status = 'new'
  AND p.is_active = TRUE
  AND p.last_visit_date >= '2026-06-15'
  AND p.last_visit_date <= '2026-06-20'
ORDER BY p.id, va.created_at DESC NULLS LAST
LIMIT 200;
"""

conn = psycopg2.connect(**DB)
with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
    cur.execute(SQL)
    rows = cur.fetchall()
conn.close()

print(f"Rows fetched: {len(rows)}")

df = pd.DataFrame(rows)
if df.empty:
    print("No rows returned. Trying without workflow_sub_status filter...")
    # Fallback: Parmanand may not have workflow_sub_status column — try without it
    SQL_FALLBACK = """
SELECT DISTINCT ON (p.id)
    p.id                                                      AS patient_id,
    COALESCE(p.client_uhid, p.uhid)                           AS client_uhid,
    p.name                                                    AS name,
    p.phone                                                   AS phone,
    COALESCE(NULLIF(TRIM(pv.doctor_name), ''),
             NULLIF(p.last_visit ->> 'doctor_name', ''))      AS doctor,
    COALESCE(NULLIF(TRIM(pv.department), ''),
             NULLIF(p.last_visit ->> 'department', ''))       AS department,
    p.last_visit_date                                         AS last_visit_date,
    va.action_type                                            AS task_type,
    ch.remarks                                                AS follow_up_remark
FROM visits_actions va
JOIN patients p              ON p.id = va.patient_id
LEFT JOIN patient_visits pv  ON pv.id = va.visit_id
LEFT JOIN LATERAL (
    SELECT ch2.remarks
    FROM call_history ch2
    WHERE ch2.patient_id = va.patient_id
      AND EXISTS (
          SELECT 1
          FROM jsonb_array_elements_text(ch2.meta_data->'selected_actions') sa
          WHERE sa = va.id::text
      )
      AND NULLIF(TRIM(ch2.remarks), '') IS NOT NULL
    ORDER BY ch2.created_at DESC
    LIMIT 1
) ch ON true
WHERE va.action_type               = 'follow_up'
  AND va.workflow_status           = 'new'
  AND va.workflow_secondary_status = 'new'
  AND p.is_active = TRUE
  AND p.last_visit_date >= '2026-06-15'
  AND p.last_visit_date <= '2026-06-20'
ORDER BY p.id, va.created_at DESC NULLS LAST
LIMIT 200;
"""
    conn2 = psycopg2.connect(**DB)
    with conn2.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(SQL_FALLBACK)
        rows = cur.fetchall()
    conn2.close()
    print(f"Fallback rows fetched: {len(rows)}")
    df = pd.DataFrame(rows)

if df.empty:
    print("Still no rows. Exiting.")
    exit()

# Reorder columns
df = df[['name', 'phone', 'client_uhid', 'patient_id',
         'doctor', 'department', 'last_visit_date', 'task_type', 'follow_up_remark']]

# ── Excel export ──────────────────────────────────────────────────────────────
OUT = "Parmanand_Followup_New_Bucket_15Jun_20Jun_2026.xlsx"

wb = Workbook()
ws = wb.active
ws.title = "Follow-up New Bucket"

hdr_font   = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
hdr_fill   = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
data_font  = Font(name="Calibri", size=10)
align_c    = Alignment(horizontal="center", vertical="top", wrap_text=True)
align_l    = Alignment(horizontal="left",   vertical="top", wrap_text=True)
thin       = Side(style="thin", color="D9D9D9")
border     = Border(left=thin, right=thin, top=thin, bottom=thin)
alt_fill   = PatternFill(start_color="EBF3FB", end_color="EBF3FB", fill_type="solid")

HEADERS = ["Name", "Phone", "Client UHID", "Patient ID",
           "Doctor", "Department", "Last Visit Date", "Task Type", "Follow-up Remark"]

ws.append(HEADERS)
for ci in range(1, len(HEADERS) + 1):
    cell = ws.cell(row=1, column=ci)
    cell.font   = hdr_font
    cell.fill   = hdr_fill
    cell.alignment = align_c
    cell.border = border

for ri, row_data in enumerate(df.itertuples(index=False), start=2):
    bg = alt_fill if ri % 2 == 0 else None
    values = list(row_data)
    for ci, val in enumerate(values, start=1):
        cell = ws.cell(row=ri, column=ci, value=val)
        cell.font   = data_font
        cell.border = border
        if bg:
            cell.fill = bg
        cell.alignment = align_l if ci in (1, 5, 6, 9) else align_c

col_widths = [28, 14, 16, 38, 30, 26, 16, 14, 50]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.freeze_panes = "A2"
wb.save(OUT)
print(f"Saved -> {OUT}")
print(df.to_string(index=False, max_rows=20))
