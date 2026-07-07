"""
Batra Pilot — OPD Workflow: Follow-Up Patients due THIS WEEK (18-Jun-2026 to 26-Jun-2026)
------------------------------------------------------------------------------------------
Picks 150 OPD-workflow patients who have a follow-up (action_type = 'follow_up') task
whose follow_up_date falls within 18/06/2026 - 26/06/2026 (inclusive).

Columns (one row per follow-up task):
  Patient ID (UHID) | Patient UUID | Name | Age | Doctor Name | Department | Visit Date |
  Action Type | Task Type | Task Title | Task Description | Follow-Up Date

Sorted by Follow-Up Date (ascending).

Usage:
    python opd_followup_this_week.py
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

WINDOW_START = date(2026, 6, 18)
WINDOW_END   = date(2026, 6, 26)
LIMIT        = 150


def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


SQL = """
SELECT
    COALESCE(p.client_uhid, p.uhid)   AS uhid,
    p.id                              AS patient_uuid,
    p.name                            AS patient_name,
    p.age                             AS age,
    pv.doctor_name                    AS doctor_name,
    pv.department                     AS department,
    pv.visit_date                     AS visit_date,
    va.action_type                    AS action_type,
    COALESCE(tt.task_type_name, va.action_type) AS task_type,
    va.title                          AS task_title,
    va.description                    AS task_description,
    va.follow_up_date                 AS follow_up_date
FROM visits_actions va
JOIN patients p          ON p.id = va.patient_id
LEFT JOIN patient_visits pv ON pv.id = va.visit_id
LEFT JOIN task_types tt  ON tt.id = va.task_type_id
WHERE p.workflow_type = 'opd'
  AND va.action_type = 'follow_up'
  AND va.follow_up_date BETWEEN %(start)s AND %(end)s
ORDER BY va.follow_up_date ASC, p.name ASC
LIMIT %(limit)s
"""


# --------------------------------------------------------------------------- Excel
H_DARK = "1F4E79"
ALT_A  = "EAF2FB"
ALT_B  = "FFFFFF"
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
    ("Patient UUID",      38, "left"),
    ("Name",              24, "left"),
    ("Age",                7, "center"),
    ("Doctor Name",       28, "left"),
    ("Department",        22, "left"),
    ("Visit Date",        14, "center"),
    ("Action Type",       14, "center"),
    ("Task Type",         18, "center"),
    ("Task Title",        38, "left"),
    ("Task Description",  50, "left"),
    ("Follow-Up Date",    16, "center"),
]


def build_excel(rows, filepath):
    wb = Workbook()
    ws = wb.active
    ws.title = "OPD Follow-Up This Week"
    ncols = len(COLUMNS)

    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    sc(ws["A1"], "Batra Hospital — OPD Follow-Up Patients (18-Jun-2026 to 26-Jun-2026)",
       bg=H_DARK, bold=True, size=13, color="FFFFFF")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{get_column_letter(ncols)}2")
    sc(ws["A2"], f"Generated: {datetime.now().strftime('%d %B %Y %H:%M')}   |   Total Patients/Tasks: {len(rows)}",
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
                   wrap=ci in (10, 11))
        ws.row_dimensions[ri].height = 16

    for ci, (_, width, _) in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = width

    ws.freeze_panes = "A4"
    wb.save(filepath)
    print(f"Saved: {filepath}  ({len(rows)} rows)")


def strip_tz(val):
    if isinstance(val, datetime) and val.tzinfo is not None:
        return val.replace(tzinfo=None)
    return val


def main():
    print("Connecting to batra-pilot DB...")
    conn = get_conn()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(SQL, {"start": WINDOW_START, "end": WINDOW_END, "limit": LIMIT})
            raw = cur.fetchall()
    finally:
        conn.close()

    print(f"Rows fetched: {len(raw)}")
    if not raw:
        print("No data found.")
        return

    rows = []
    for r in raw:
        rows.append((
            r["uhid"] or "",
            str(r["patient_uuid"]),
            r["patient_name"] or "",
            r["age"] or "",
            r["doctor_name"] or "",
            r["department"] or "",
            strip_tz(r["visit_date"]),
            r["action_type"] or "",
            r["task_type"] or "",
            r["task_title"] or "",
            r["task_description"] or "",
            r["follow_up_date"],
        ))

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            f"Batra_OPD_FollowUp_ThisWeek_{ts}.xlsx")
    build_excel(rows, out_path)
    print(f"Unique patients: {len({r[1] for r in rows})}")
    print(f"\nDone:\n  {out_path}")


if __name__ == "__main__":
    main()
