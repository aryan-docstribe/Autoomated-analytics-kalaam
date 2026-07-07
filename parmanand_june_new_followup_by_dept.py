"""
Parmanand — June-2026 Last-Visit Patients with an UNTOUCHED "New" Follow-Up Task
-----------------------------------------------------------------------------------
Patients whose most recent visit (MAX(patient_visits.visit_date)) falls in June
2026 AND who have a follow_up task (visits_actions.action_type = 'follow_up')
that is still fully untouched — all 4 workflow status fields equal 'new'
(workflow_status, workflow_sub_status, workflow_secondary_status,
workflow_secondary_sub_status). Exported as a department-wise Excel report
(one sheet per normalized department), including the follow-up task's due
date.

Columns: Patient ID, Client UHID, Name, Department (raw), Doctor Name, Phone,
Visit Date, Follow-Up Due Date, IP Potential Metrics (raw JSON).

Usage:
    python parmanand_june_new_followup_by_dept.py
"""

import os
import json
from datetime import datetime, date

import psycopg2
import psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

JUNE_START = date(2026, 6, 1)
JUNE_END   = date(2026, 7, 1)  # exclusive


def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


SQL = """
WITH last_visit AS (
    SELECT DISTINCT ON (pv.patient_id)
        pv.patient_id,
        pv.department             AS department,
        pv.doctor_name            AS doctor_name,
        pv.visit_date             AS visit_date,
        pv.ip_potential_metrics   AS visit_ip_potential_metrics
    FROM patient_visits pv
    ORDER BY pv.patient_id, pv.visit_date DESC
),
new_followup AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id,
        va.follow_up_date,
        va.due_date,
        va.created_at
    FROM visits_actions va
    WHERE va.action_type = 'follow_up'
      AND va.workflow_status = 'new'
      AND va.workflow_sub_status = 'new'
      AND va.workflow_secondary_status = 'new'
      AND va.workflow_secondary_sub_status = 'new'
    ORDER BY va.patient_id, va.follow_up_date ASC NULLS LAST, va.created_at DESC
)
SELECT
    p.id                             AS patient_id,
    COALESCE(p.client_uhid, p.uhid)  AS client_uhid,
    p.name                           AS name,
    p.phone                          AS phone,
    lv.department                    AS department,
    lv.doctor_name                   AS doctor_name,
    lv.visit_date                    AS visit_date,
    nf.follow_up_date                AS follow_up_due_date,
    COALESCE(lv.visit_ip_potential_metrics, p.ip_potential_metrics) AS ip_potential_metrics
FROM last_visit lv
JOIN patients p       ON p.id = lv.patient_id
JOIN new_followup nf  ON nf.patient_id = lv.patient_id
WHERE lv.visit_date >= %(start)s AND lv.visit_date < %(end)s
ORDER BY lv.department, nf.follow_up_date ASC NULLS LAST
"""


# ── Department normalization (same logic family as daily_analytics.py) ─────

def normalize_department(value):
    raw = str(value or "").strip()
    if not raw or raw.lower() in {"(blank)", "blank", "none", "null", "nan"}:
        return "Others"

    norm = raw.lower()
    for token in [".", ",", "&", "-", "_", "(", ")", "/"]:
        norm = norm.replace(token, " ")
    norm = " ".join(norm.split())

    if "obstetric" in norm or "gynaec" in norm or "gynae" in norm:
        return "Obstetrics & Gynaecology"
    if "ortho" in norm:
        return "Orthopaedics"
    if "endocr" in norm:
        return "Endocrinology"
    if "genito" in norm:
        return "Genito-Urinary Surgery"
    if "neuro surgery" in norm or "neurosurgery" in norm or "neuro surg" in norm:
        return "Neurosurgery"
    if "neuro" in norm:
        return "Neurology"
    if "uro" in norm:
        return "Urology"
    if "ent" in norm or "oto rhino" in norm or "laryngo" in norm:
        return "ENT"
    if "ophthal" in norm or "eye" in norm:
        return "Ophthalmology"
    if "derma" in norm or "skin" in norm:
        return "Dermatology"
    if "dental" in norm:
        return "Dental"
    if "ctvs" in norm:
        return "CTVS"
    if "nephro" in norm:
        return "Nephrology"
    if "onco" in norm:
        return "Oncology"
    if "pediatric" in norm or "paediatric" in norm or "child" in norm:
        return "Pediatrics"
    if "gastro" in norm:
        return "Gastroenterology"
    if "chest" in norm or "respiratory" in norm or "pulmon" in norm:
        return "Chest Medicine"
    if "cardio" in norm:
        return "Cardiology"
    if "rheumat" in norm:
        return "Rheumatology"
    if "psychi" in norm:
        return "Psychiatry"
    if "plastic" in norm:
        return "Plastic Surgery"
    if "spine" in norm:
        return "Spine"
    if "surgery" in norm:
        return "General Surgery"
    if "medicine" in norm:
        return "Medicine"
    if "consultant" in norm or "multi specialty" in norm or "excellence" in norm or "fellowship" in norm:
        return "Others"
    return "Others"


# ── Excel styling helpers ────────────────────────────────────────────────────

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
    ("Patient ID",                18, "left"),
    ("Client UHID",                18, "center"),
    ("Name",                       24, "left"),
    ("Department (Raw)",           22, "left"),
    ("Doctor Name",                28, "left"),
    ("Phone",                      15, "center"),
    ("Visit Date",                 14, "center"),
    ("Follow-Up Due Date",         16, "center"),
    ("IP Potential Metrics (raw JSON)", 70, "left"),
]


def sheet_safe_name(name):
    safe = "".join(c for c in name if c not in '[]:*?/\\')
    return safe[:31]


def build_sheet(wb, dept_name, rows):
    ws = wb.create_sheet(sheet_safe_name(dept_name))
    ncols = len(COLUMNS)

    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    sc(ws["A1"], f"Parmanand — {dept_name} — New/Untouched Follow-Up Tasks (Last Visit in June 2026)",
       bg=H_DARK, bold=True, size=13, color="FFFFFF")
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f"A2:{get_column_letter(ncols)}2")
    sc(ws["A2"], f"Generated: {datetime.now().strftime('%d %B %Y %H:%M')}   |   Total Patients: {len(rows)}",
       bg="F2F7FC", size=9, color="595959")
    ws.row_dimensions[2].height = 16

    for ci, (label, _, _) in enumerate(COLUMNS, 1):
        c = ws.cell(row=3, column=ci)
        sc(c, label, bg=H_DARK, bold=True, size=9, color="FFFFFF", wrap=True)
    ws.row_dimensions[3].height = 26

    for ri, row in enumerate(rows, 4):
        bg = ALT_A if ri % 2 == 0 else ALT_B
        for ci, (val, (_, _, ha)) in enumerate(zip(row, COLUMNS), 1):
            c = ws.cell(row=ri, column=ci)
            if isinstance(val, (datetime, date)) and not isinstance(val, bool):
                sc(c, val, bg=bg, size=9, halign="center", fmt="DD-MMM-YYYY")
            else:
                sc(c, "" if val is None else str(val), bg=bg, size=9, halign=ha,
                   wrap=(ci == ncols))
        ws.row_dimensions[ri].height = 16

    for ci, (_, width, _) in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = width

    ws.freeze_panes = "A4"
    print(f"  Sheet '{ws.title}' — {len(rows)} rows")


def raw_json(val):
    if val is None:
        return ""
    if isinstance(val, (dict, list)):
        return json.dumps(val, ensure_ascii=False)
    return str(val)


def strip_tz(val):
    if isinstance(val, datetime) and val.tzinfo is not None:
        return val.replace(tzinfo=None)
    return val


def main():
    print("Connecting to Parmanand DB...")
    conn = get_conn()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(SQL, {"start": JUNE_START, "end": JUNE_END})
            raw = cur.fetchall()
    finally:
        conn.close()

    print(f"Patients w/ last visit in June 2026 AND untouched new follow-up task: {len(raw)}")
    if not raw:
        print("No data found.")
        return

    by_dept = {}
    for r in raw:
        dept_norm = normalize_department(r["department"])
        by_dept.setdefault(dept_norm, []).append((
            str(r["patient_id"]),
            r["client_uhid"] or "",
            r["name"] or "",
            r["department"] or "",
            r["doctor_name"] or "",
            r["phone"] or "",
            strip_tz(r["visit_date"]),
            r["follow_up_due_date"],
            raw_json(r["ip_potential_metrics"]),
        ))

    wb = Workbook()
    del wb["Sheet"]

    print("\nBuilding department sheets …")
    for dept_name in sorted(by_dept, key=lambda d: -len(by_dept[d])):
        rows = sorted(by_dept[dept_name], key=lambda r: r[7] or date.max)
        build_sheet(wb, dept_name, rows)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             f"Parmanand_June2026_NewFollowUp_ByDepartment_{ts}.xlsx")
    wb.save(out_path)
    print(f"\nDone: {out_path}")
    print(f"Departments: {len(by_dept)}  |  Total patients: {len(raw)}")


if __name__ == "__main__":
    main()
