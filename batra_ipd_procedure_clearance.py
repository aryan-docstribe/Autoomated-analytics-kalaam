"""
Batra Pilot — IPD patients with BOTH:
  1. ip_admission task
  2. procedure task from a DIFFERENT department (clearance dept)

Logic: ip_admission ka department != procedure task ka department (after normalisation)
These are surgical candidates whose pre-op clearance procedure was advised by another dept.
"""

import os, sys, re, json
import psycopg2, psycopg2.extras
from dotenv import load_dotenv
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

DEPT_MAP = [
    (r"ortho",              "ORTHOPAEDIC"),
    (r"medicine|gen.*med|md.*med", "MEDICINE"),
    (r"gastro|gi.?surg",    "GASTRO"),
    (r"pulmo",              "PULMONOLOGY"),
    (r"onco",               "ONCOLOGY"),
    (r"surgery",            "SURGERY"),
]

def norm_dept(raw):
    if not raw:
        return "UNKNOWN"
    s = raw.strip().upper()
    for pat, name in DEPT_MAP:
        if re.search(pat, s, re.IGNORECASE):
            return name
    return s

def strip_tz(v):
    if isinstance(v, datetime) and v.tzinfo:
        return v.replace(tzinfo=None)
    return v

def safe_join(val):
    if not val:
        return ""
    if isinstance(val, list):
        return " | ".join(str(v) for v in val if v)
    return str(val)

def parse_extracted(ed):
    blank = dict(ip_reco="", referrals="", procedures="", lab_tests="", radiology="", diagnosis="", complaints="")
    if not isinstance(ed, dict):
        return blank
    rr  = ed.get("raw_record", {}) or {}
    da  = rr.get("doctors_advice", {}) or {}
    aci = rr.get("additional_clinical_info", {}) or {}
    ec  = rr.get("existing_complaints", {}) or {}
    return {
        "ip_reco":    safe_join(da.get("ip_recommendations")),
        "referrals":  safe_join(da.get("referrals")),
        "procedures": safe_join(da.get("procedures")),
        "lab_tests":  safe_join(da.get("lab_tests_advised")),
        "radiology":  safe_join(da.get("radiology_tests_advised")),
        "diagnosis":  safe_join(aci.get("diagnosis")),
        "complaints": safe_join(ec.get("complaints")),
    }

def parse_evidence(ev):
    if not ev:
        return ""
    if isinstance(ev, dict):
        item = ev.get("item", {})
        return item.get("name", json.dumps(ev)) if isinstance(item, dict) else json.dumps(ev)
    return str(ev)

def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST", "34.93.65.151"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME", "batra-pilot"),
        user=os.getenv("DB_USER", "postgres"),
        password=os.getenv("DB_PASSWORD", ""),
    )

SQL = """
WITH ipd_pts AS (
    SELECT DISTINCT p.id
    FROM patients p
    JOIN visits_actions va ON va.patient_id = p.id
    JOIN task_types tt     ON va.task_type_id = tt.id
    WHERE p.workflow_type = 'ipd'
      AND tt.task_type_code = 'ip_admission'
),
ip_task AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id,
        va.id               AS ip_task_id,
        va.status           AS ip_task_status,
        va.workflow_status  AS ip_task_wf_status,
        va.title            AS ip_task_title,
        va.created_at       AS ip_task_created_at,
        pv.department       AS ip_dept_raw,
        pv.doctor_name      AS ip_doctor,
        pv.visit_date       AS ip_visit_date
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    WHERE va.patient_id IN (SELECT id FROM ipd_pts)
      AND tt.task_type_code = 'ip_admission'
    ORDER BY va.patient_id, va.created_at DESC
),
proc_tasks AS (
    SELECT
        va.patient_id,
        va.id               AS proc_task_id,
        va.title            AS proc_title,
        va.description      AS proc_desc,
        va.evidence         AS proc_evidence,
        va.status           AS proc_status,
        va.workflow_status  AS proc_wf_status,
        va.due_date         AS proc_due_date,
        va.created_at       AS proc_created_at,
        pv.department       AS proc_dept_raw,
        pv.doctor_name      AS proc_doctor,
        pv.visit_date       AS proc_visit_date
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    WHERE va.patient_id IN (SELECT id FROM ipd_pts)
      AND tt.task_type_code = 'procedure'
),
rx AS (
    SELECT DISTINCT ON (p.id)
        p.id AS patient_id,
        pr.extracted_data,
        pr.ip_admission_advised
    FROM patients p
    JOIN patient_visits pv ON pv.patient_id = p.id
    JOIN prescriptions pr  ON pv.prescription_id = pr.id
    WHERE p.id IN (SELECT id FROM ipd_pts)
      AND pr.extracted_data IS NOT NULL
    ORDER BY p.id, pv.visit_date DESC
)
SELECT
    p.id                            AS patient_uuid,
    COALESCE(p.client_uhid, p.uhid) AS patient_id,
    p.name                          AS patient_name,
    p.age, p.gender, p.phone,
    p.workflow_status,
    p.workflow_sub_status,
    p.workflow_secondary_status,

    it.ip_task_id, it.ip_task_status, it.ip_task_wf_status,
    it.ip_task_title, it.ip_task_created_at,
    it.ip_dept_raw, it.ip_doctor, it.ip_visit_date,

    pt.proc_task_id, pt.proc_title, pt.proc_desc, pt.proc_evidence,
    pt.proc_status, pt.proc_wf_status,
    pt.proc_due_date, pt.proc_created_at,
    pt.proc_dept_raw, pt.proc_doctor, pt.proc_visit_date,

    rx.extracted_data, rx.ip_admission_advised

FROM patients p
JOIN ip_task it   ON it.patient_id = p.id
JOIN proc_tasks pt ON pt.patient_id = p.id
LEFT JOIN rx       ON rx.patient_id = p.id
ORDER BY p.name, pt.proc_created_at
"""

# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

C = dict(patient="1F4E79", ip="2E75B6", proc="375623", rx="5B3A8B")
ALT_A, ALT_B = "EAF2FB", "FFFFFF"
HIGHLIGHT = "FFF2CC"  # yellow for cross-dept rows

def bdr(style="thin", color="BFBFBF"):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

B = bdr()

def cs(cell, val=None, bg=None, bold=False, sz=10, fg="000000", ha="center", wrap=False, fmt=None):
    if val is not None:
        cell.value = val
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", bold=bold, size=sz, color=fg)
    cell.alignment = Alignment(horizontal=ha, vertical="center", wrap_text=wrap)
    if fmt:
        cell.number_format = fmt
    cell.border = B

COLS = [
    # label,                       group,      w,   left
    ("Patient UUID",               "patient",  36,  False),
    ("UHID",                       "patient",  15,  False),
    ("Patient Name",               "patient",  24,  True),
    ("Age",                        "patient",   7,  False),
    ("Gender",                     "patient",   9,  False),
    ("Phone",                      "patient",  14,  False),
    ("Workflow Status",            "patient",  18,  False),
    ("WF Sub-Status",              "patient",  18,  False),
    ("WF Secondary Status",        "patient",  20,  False),

    ("IP Task Status",             "ip",       16,  False),
    ("IP Task WF Status",          "ip",       18,  False),
    ("IP Task Title",              "ip",       28,  True),
    ("IP Dept (Raw)",              "ip",       22,  False),
    ("IP Dept (Normalised)",       "ip",       20,  False),
    ("IP Doctor",                  "ip",       28,  True),
    ("IP Visit Date",              "ip",       16,  False),
    ("IP Task Created At",         "ip",       20,  False),

    ("Procedure Title",            "proc",     36,  True),
    ("Procedure Dept (Raw)",       "proc",     24,  False),
    ("Procedure Dept (Normalised)","proc",     22,  False),
    ("Procedure Doctor",           "proc",     28,  True),
    ("Procedure Status",           "proc",     16,  False),
    ("Procedure WF Status",        "proc",     18,  False),
    ("Procedure Description",      "proc",     36,  True),
    ("Procedure Evidence",         "proc",     30,  True),
    ("Procedure Due Date",         "proc",     16,  False),
    ("Procedure Created At",       "proc",     20,  False),
    ("Procedure Visit Date",       "proc",     16,  False),

    ("IP Recommendations",         "rx",       40,  True),
    ("Diagnosis",                  "rx",       36,  True),
    ("Complaints",                 "rx",       36,  True),
    ("Procedures (from Rx)",       "rx",       36,  True),
    ("Lab Tests (from Rx)",        "rx",       36,  True),
    ("Referrals (from Rx)",        "rx",       36,  True),
    ("IP Admission Advised",       "rx",       20,  False),
]

GRP_LABEL = {"patient": "Patient", "ip": "IP Admission Task", "proc": "Procedure Task (Cross-Dept)", "rx": "Prescription Extract"}
GRP_COLOR = {"patient": C["patient"], "ip": C["ip"], "proc": C["proc"], "rx": C["rx"]}


def build_excel(rows, path, n_patients):
    wb = Workbook()
    ws = wb.active
    ws.title = "IPD Proc Cross-Dept"
    nc = len(COLS)

    # Title
    ws.merge_cells(f"A1:{get_column_letter(nc)}1")
    cs(ws["A1"],
       f"Batra — IPD Patients: IP Admission + Procedure task from DIFFERENT Department  |  "
       f"{n_patients} patients  |  {len(rows)} rows  |  {datetime.now().strftime('%d %b %Y %H:%M')}",
       bg=C["patient"], bold=True, sz=12, fg="FFFFFF")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{get_column_letter(nc)}2")
    cs(ws["A2"],
       "Only rows where procedure dept != ip_admission dept (after normalisation).  "
       "These are patients who have a surgical/procedure plan in one dept AND got a procedure advised by a different dept (pre-op clearance etc.)",
       bg="FFF2CC", sz=9, fg="7F6000")
    ws.row_dimensions[2].height = 16

    # Group headers row 3
    grp_spans = {}
    for ci, (_, grp, _, _) in enumerate(COLS, 1):
        grp_spans.setdefault(grp, [ci, ci])
        grp_spans[grp][1] = ci
    for grp, (s, e) in grp_spans.items():
        if e > s:
            ws.merge_cells(f"{get_column_letter(s)}3:{get_column_letter(e)}3")
        cell = ws.cell(row=3, column=s)
        cs(cell, GRP_LABEL[grp], bg=GRP_COLOR[grp], bold=True, sz=10, fg="FFFFFF")
    ws.row_dimensions[3].height = 20

    # Column headers row 4
    for ci, (label, grp, _, _) in enumerate(COLS, 1):
        cell = ws.cell(row=4, column=ci)
        cs(cell, label, bg=GRP_COLOR[grp], bold=True, sz=9, fg="FFFFFF", wrap=True)
    ws.row_dimensions[4].height = 40

    # Data rows
    for ri, row in enumerate(rows, 5):
        alt = ri % 2 == 0
        bg = ALT_A if alt else ALT_B
        for ci, (val, (_, _, _, left)) in enumerate(zip(row, COLS), 1):
            cell = ws.cell(row=ri, column=ci)
            if isinstance(val, datetime):
                cs(cell, val, bg=bg, sz=9, fmt="DD-MMM-YY HH:MM")
            elif isinstance(val, bool):
                cs(cell, "Yes" if val else "No", bg=bg, sz=9)
            else:
                txt = str(val) if val is not None else ""
                wrap = ci in (18, 23, 24, 25, 29, 30, 31, 32, 33, 34)
                cs(cell, txt, bg=bg, sz=9, ha="left" if left else "center", wrap=wrap)
        ws.row_dimensions[ri].height = 20

    for ci, (_, _, w, _) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.freeze_panes = "A5"
    wb.save(path)
    print(f"Saved: {path}  ({len(rows)} rows, {n_patients} patients)")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("Connecting...")
    conn = get_conn()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            print("Fetching...")
            cur.execute(SQL)
            raw = cur.fetchall()
    finally:
        conn.close()

    print(f"Total procedure rows fetched: {len(raw)}")

    kept = []
    for r in raw:
        ip_norm   = norm_dept(r["ip_dept_raw"])
        proc_norm = norm_dept(r["proc_dept_raw"])
        if ip_norm == proc_norm:
            continue  # same dept — skip

        ext = parse_extracted(r["extracted_data"])
        kept.append((
            str(r["patient_uuid"]),
            r["patient_id"] or "",
            r["patient_name"] or "",
            r["age"] or "",
            str(r["gender"]) if r["gender"] else "",
            r["phone"] or "",
            r["workflow_status"] or "",
            r["workflow_sub_status"] or "",
            r["workflow_secondary_status"] or "",

            r["ip_task_status"] or "",
            r["ip_task_wf_status"] or "",
            r["ip_task_title"] or "",
            r["ip_dept_raw"] or "",
            ip_norm,
            r["ip_doctor"] or "",
            strip_tz(r["ip_visit_date"]),
            strip_tz(r["ip_task_created_at"]),

            r["proc_title"] or "",
            r["proc_dept_raw"] or "",
            proc_norm,
            r["proc_doctor"] or "",
            r["proc_status"] or "",
            r["proc_wf_status"] or "",
            r["proc_desc"] or "",
            parse_evidence(r["proc_evidence"]),
            strip_tz(r["proc_due_date"]),
            strip_tz(r["proc_created_at"]),
            strip_tz(r["proc_visit_date"]),

            ext["ip_reco"],
            ext["diagnosis"],
            ext["complaints"],
            ext["procedures"],
            ext["lab_tests"],
            ext["referrals"],
            r["ip_admission_advised"],
        ))

    n_patients = len({r[0] for r in kept})
    print(f"Cross-dept procedure rows : {len(kept)}")
    print(f"Unique patients           : {n_patients}")

    if not kept:
        print("No cross-department procedure patients found.")
        return

    ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       f"Batra_IPD_ProcedureClearance_{ts}.xlsx")
    build_excel(kept, out, n_patients)
    print(f"Done: {out}")


if __name__ == "__main__":
    main()
