"""
Patient dump — fully NEW OPD patients, last visit 1-10 June 2026
----------------------------------------------------------------
One row per patient where ALL of:
  - workflow_type = 'opd'
  - workflow_status = 'new'
  - workflow_sub_status = 'new'
  - workflow_secondary_status = 'new'
  - workflow_secondary_sub_status = 'new'
  - last visit date BETWEEN 2026-06-01 and 2026-06-10 (inclusive)

Columns: Patient ID, Name, Department, Doctor Name, Phone, Age, Gender,
         Last Visit Date, Follow-Up Date.

Usage:
    python new_patients_dump.py
"""

import os
from datetime import datetime, date

import psycopg2
import psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()


def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


# Last visit per patient = MAX(visit_date). We compute the latest visit, then
# keep the patient only if that latest visit falls in the 1-10 June window.
# Department/doctor/follow-up are taken from that latest visit's row.
SQL = """
WITH last_visit AS (
    SELECT DISTINCT ON (pv.patient_id)
        pv.patient_id,
        pv.visit_date,
        pv.department,
        pv.doctor_name,
        pv.id AS visit_id
    FROM patient_visits pv
    ORDER BY pv.patient_id, pv.visit_date DESC NULLS LAST, pv.id DESC
)
SELECT
    COALESCE(p.client_uhid, p.uhid)   AS uhid,
    p.name                            AS patient_name,
    lv.department                     AS department,
    lv.doctor_name                    AS doctor_name,
    p.phone                           AS phone,
    p.age                             AS age,
    p.gender                          AS gender,
    lv.visit_date                     AS last_visit_date,
    tk.follow_up_date                 AS follow_up_date,
    COALESCE(tt.task_type_name, tk.action_type) AS task_type,
    tk.title                          AS task_title,
    tk.description                    AS task_description
FROM patients p
JOIN last_visit lv ON lv.patient_id = p.id
JOIN LATERAL (
    SELECT va.action_type, va.task_type_id, va.title, va.description, va.follow_up_date
    FROM visits_actions va
    WHERE va.patient_id = p.id
      AND va.action_type = 'follow_up'
    ORDER BY va.follow_up_date DESC NULLS LAST, va.created_at DESC
    LIMIT 1
) tk ON TRUE
LEFT JOIN task_types tt ON tt.id = tk.task_type_id
WHERE p.workflow_type = 'opd'
  AND p.workflow_status = 'new'
  AND p.workflow_secondary_status = 'new'
  AND COALESCE(p.workflow_sub_status, '') = ''
  AND COALESCE(p.workflow_secondary_sub_status, '') = ''
  AND lv.visit_date >= DATE '2026-06-01'
  AND lv.visit_date <  DATE '2026-06-11'
ORDER BY lv.visit_date ASC, p.name ASC
"""

H_DARK = "1F4E79"
ALT_A = "EAF2FB"
ALT_B = "FFFFFF"
thin_s = Side(style="thin", color="BFBFBF")
B_THIN = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)


def sc(cell, value=None, bg=None, bold=False, size=10, color="000000",
       halign="center", wrap=False, fmt=None):
    if value is not None:
        cell.value = value
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", bold=bold, size=size, color=color)
    cell.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=wrap)
    if fmt:
        cell.number_format = fmt
    cell.border = B_THIN


COLUMNS = [
    ("Patient ID (UHID)", 18, "center"),
    ("Name", 26, "left"),
    ("Department", 24, "left"),
    ("Doctor Name", 28, "left"),
    ("Phone", 16, "center"),
    ("Age", 7, "center"),
    ("Gender", 9, "center"),
    ("Last Visit Date", 16, "center"),
    ("Follow-Up Date", 16, "center"),
    ("Task Type", 18, "center"),
    ("Task Title", 34, "left"),
    ("Task Description", 48, "left"),
]


def strip_tz(val):
    if isinstance(val, datetime) and val.tzinfo is not None:
        return val.replace(tzinfo=None)
    return val


def build_excel(rows, filepath):
    wb = Workbook()
    ws = wb.active
    ws.title = "NEW OPD Patients"
    ncols = len(COLUMNS)

    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    sc(ws["A1"], "OPD Patients — All Statuses NEW, Last Visit 01–10 June 2026",
       bg=H_DARK, bold=True, size=13, color="FFFFFF")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{get_column_letter(ncols)}2")
    sc(ws["A2"], f"Generated: {datetime.now().strftime('%d %B %Y %H:%M')}   |   Total Patients: {len(rows)}",
       bg="F2F7FC", size=9, color="595959")
    ws.row_dimensions[2].height = 16

    for ci, (label, _, _) in enumerate(COLUMNS, 1):
        c = ws.cell(row=3, column=ci)
        sc(c, label, bg=H_DARK, bold=True, size=9, color="FFFFFF", wrap=True)
    ws.row_dimensions[3].height = 30

    for ri, row in enumerate(rows, 4):
        bg = ALT_A if ri % 2 == 0 else ALT_B
        for ci, (val, (_, _, ha)) in enumerate(zip(row, COLUMNS), 1):
            c = ws.cell(row=ri, column=ci)
            if isinstance(val, (datetime, date)) and not isinstance(val, bool):
                sc(c, val, bg=bg, size=9, halign="center", fmt="DD-MMM-YYYY")
            else:
                sc(c, "" if val is None else str(val), bg=bg, size=9, halign=ha,
                   wrap=ci in (11, 12))
        ws.row_dimensions[ri].height = 16

    for ci, (_, width, _) in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = width

    ws.freeze_panes = "A4"
    wb.save(filepath)
    print(f"Saved: {filepath}  ({len(rows)} rows)")


def main():
    print(f"Connecting to DB '{os.getenv('DB_NAME')}'...")
    conn = get_conn()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(SQL)
            raw = cur.fetchall()
    finally:
        conn.close()

    print(f"Eligible patients fetched: {len(raw)}")
    if not raw:
        print("No data found for the given filters.")
        return

    rows = []
    for r in raw:
        rows.append((
            r["uhid"] or "",
            r["patient_name"] or "",
            r["department"] or "",
            r["doctor_name"] or "",
            r["phone"] or "",
            r["age"] or "",
            r["gender"] or "",
            strip_tz(r["last_visit_date"]),
            strip_tz(r["follow_up_date"]),
            r["task_type"] or "",
            r["task_title"] or "",
            r["task_description"] or "",
        ))

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            f"NEW_OPD_Patients_01-10Jun2026_{ts}.xlsx")
    build_excel(rows, out_path)
    print(f"\nDone. {len(rows)} patients.")


if __name__ == "__main__":
    main()
