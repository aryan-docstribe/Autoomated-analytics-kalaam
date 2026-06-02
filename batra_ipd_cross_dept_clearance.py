"""
Batra Pilot — IPD Patients where IP Admission dept ≠ Clearance/Other task dept
-------------------------------------------------------------------------------
Logic:
  1. Patient is in IPD workflow (workflow_type = 'ipd')
  2. Has an ip_admission task → this gives us the "primary/IP department"
  3. Also has any OTHER task (referral, lab_test, medication, etc.) on a visit
     from a DIFFERENT department (after normalization)

Department normalisation groups:
  ORTHO*  → ORTHOPAEDIC
  MEDICINE / GENERAL MEDICINE / MD GENERAL MEDICINE → MEDICINE

This correctly identifies TRUE cross-department cases vs. just spelling variants.

Output: One row per cross-dept task.
Columns: Patient UUID | UHID | Name | Age | Gender | Phone | Workflow Status
         IP Dept (normalised) | IP Doctor | IP Task Status | IP Task WF Status
         Cross-dept Task Type | Task Title | Task Status | Task WF Status
         CL Dept (raw) | CL Dept (normalised) | CL Doctor | Task Created At
         IP Recommendations | Diagnosis | Complaints | Procedures | Lab Tests | Referrals
"""

import os, sys, re, json
import psycopg2, psycopg2.extras
from dotenv import load_dotenv
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# ---------------------------------------------------------------------------
# Department normalisation
# ---------------------------------------------------------------------------

DEPT_MAP = [
    # (regex pattern, canonical name)
    (r"ortho",        "ORTHOPAEDIC"),
    (r"medicine|gen.*med|md.*med", "MEDICINE"),
    (r"gastro|gi surg", "GASTRO"),
    (r"pulmo",        "PULMONOLOGY"),
    (r"onco",         "ONCOLOGY"),
    (r"surgery",      "SURGERY"),
]

def norm_dept(raw: str) -> str:
    if not raw:
        return "UNKNOWN"
    s = raw.strip().upper()
    for pattern, canonical in DEPT_MAP:
        if re.search(pattern, s, re.IGNORECASE):
            return canonical
    return s


# ---------------------------------------------------------------------------
# DB
# ---------------------------------------------------------------------------

def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST", "34.93.65.151"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME", "batra-pilot"),
        user=os.getenv("DB_USER", "postgres"),
        password=os.getenv("DB_PASSWORD", ""),
    )


SQL = """
WITH ipd_ip_patients AS (
    SELECT DISTINCT p.id AS patient_id
    FROM patients p
    JOIN visits_actions va ON va.patient_id = p.id
    JOIN task_types tt     ON va.task_type_id = tt.id
    WHERE p.workflow_type = 'ipd'
      AND tt.task_type_code = 'ip_admission'
),

ip_admission_tasks AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id,
        va.id               AS ip_task_id,
        va.status           AS ip_task_status,
        va.workflow_status  AS ip_task_wf_status,
        va.workflow_sub_status AS ip_task_wf_sub_status,
        va.title            AS ip_task_title,
        va.created_at       AS ip_task_created_at,
        pv.department       AS ip_dept_raw,
        pv.doctor_name      AS ip_doctor,
        pv.visit_date       AS ip_visit_date
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    WHERE va.patient_id IN (SELECT patient_id FROM ipd_ip_patients)
      AND tt.task_type_code = 'ip_admission'
    ORDER BY va.patient_id, va.created_at DESC
),

all_other_tasks AS (
    SELECT
        va.patient_id,
        va.id               AS cl_task_id,
        tt.task_type_code   AS cl_type_code,
        tt.task_type_name   AS cl_type_name,
        va.action_type,
        va.title            AS cl_title,
        va.description      AS cl_description,
        va.evidence         AS cl_evidence,
        va.status           AS cl_status,
        va.workflow_status  AS cl_wf_status,
        va.due_date         AS cl_due_date,
        va.created_at       AS cl_created_at,
        pv.department       AS cl_dept_raw,
        pv.doctor_name      AS cl_doctor,
        pv.visit_date       AS cl_visit_date,
        pv.id               AS cl_visit_id
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    WHERE va.patient_id IN (SELECT patient_id FROM ipd_ip_patients)
      AND tt.task_type_code != 'ip_admission'
),

patient_prescriptions AS (
    SELECT DISTINCT ON (p.id)
        p.id AS patient_id,
        pr.extracted_data,
        pr.ip_admission_advised
    FROM patients p
    JOIN patient_visits pv ON pv.patient_id = p.id
    JOIN prescriptions pr  ON pv.prescription_id = pr.id
    WHERE p.id IN (SELECT patient_id FROM ipd_ip_patients)
      AND pr.extracted_data IS NOT NULL
    ORDER BY p.id, pv.visit_date DESC
)

SELECT
    p.id                    AS patient_uuid,
    COALESCE(p.client_uhid, p.uhid) AS patient_id,
    p.name                  AS patient_name,
    p.age,
    p.gender,
    p.phone,
    p.workflow_status,
    p.workflow_sub_status,
    p.workflow_secondary_status,

    ipa.ip_task_id,
    ipa.ip_task_status,
    ipa.ip_task_wf_status,
    ipa.ip_task_wf_sub_status,
    ipa.ip_task_title,
    ipa.ip_task_created_at,
    ipa.ip_dept_raw,
    ipa.ip_doctor,
    ipa.ip_visit_date,

    ct.cl_task_id,
    ct.cl_type_code,
    ct.cl_type_name,
    ct.action_type,
    ct.cl_title,
    ct.cl_description,
    ct.cl_evidence,
    ct.cl_status,
    ct.cl_wf_status,
    ct.cl_due_date,
    ct.cl_created_at,
    ct.cl_dept_raw,
    ct.cl_doctor,
    ct.cl_visit_date,

    pp.extracted_data,
    pp.ip_admission_advised

FROM patients p
JOIN ip_admission_tasks ipa ON ipa.patient_id = p.id
JOIN all_other_tasks    ct  ON ct.patient_id  = p.id
LEFT JOIN patient_prescriptions pp ON pp.patient_id = p.id

ORDER BY p.name, ct.cl_created_at
"""


# ---------------------------------------------------------------------------
# Extracted data parser
# ---------------------------------------------------------------------------

def safe_join(val):
    if not val:
        return ""
    if isinstance(val, list):
        return " | ".join(str(v) for v in val if v)
    return str(val)

def parse_extracted(ed):
    blank = dict(ip_reco="", referrals="", procedures="",
                 lab_tests="", radiology="", diagnosis="", complaints="")
    if not isinstance(ed, dict):
        return blank
    rr = ed.get("raw_record", {}) or {}
    da = rr.get("doctors_advice", {}) or {}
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

def strip_tz(v):
    if isinstance(v, datetime) and v.tzinfo:
        return v.replace(tzinfo=None)
    return v


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

C_PATIENT = "1F4E79"   # dark blue
C_IP      = "2E75B6"   # medium blue
C_CL      = "375623"   # dark green
C_EXTRACT = "5B3A8B"   # purple
C_WARN    = "C55A11"   # orange — highlight cross-dept mismatch

def mk_border(style="thin", color="BFBFBF"):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

B_THIN = mk_border()
B_MED  = mk_border("medium", "1F4E79")

def cell_style(c, value=None, bg=None, bold=False, size=10,
               color="000000", halign="center", wrap=False, fmt=None):
    if value is not None:
        c.value = value
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.font = Font(name="Calibri", bold=bold, size=size, color=color)
    c.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=wrap)
    if fmt:
        c.number_format = fmt
    c.border = B_THIN


COLS = [
    # (label,                         group,      width, left-align?)
    ("Patient UUID",                  "Patient",   38,  False),
    ("UHID / Patient ID",             "Patient",   16,  False),
    ("Patient Name",                  "Patient",   24,  True),
    ("Age",                           "Patient",    7,  False),
    ("Gender",                        "Patient",    9,  False),
    ("Phone",                         "Patient",   14,  False),
    ("Workflow Status",               "Patient",   18,  False),
    ("Workflow Sub-Status",           "Patient",   20,  False),

    ("IP Task Status",                "IP Admission", 16, False),
    ("IP Task WF Status",             "IP Admission", 18, False),
    ("IP Task Title",                 "IP Admission", 28, True),
    ("IP Dept (Raw)",                 "IP Admission", 22, False),
    ("IP Dept (Normalised)",          "IP Admission", 22, False),
    ("IP Doctor",                     "IP Admission", 28, True),
    ("IP Visit Date",                 "IP Admission", 16, False),

    ("Task Type Code",                "Cross-Dept Task", 20, False),
    ("Task Type Name",                "Cross-Dept Task", 20, False),
    ("Task Title",                    "Cross-Dept Task", 36, True),
    ("Task Status",                   "Cross-Dept Task", 16, False),
    ("Task WF Status",                "Cross-Dept Task", 18, False),
    ("Task Dept (Raw)",               "Cross-Dept Task", 24, False),
    ("Task Dept (Normalised)",        "Cross-Dept Task", 24, False),
    ("Task Doctor",                   "Cross-Dept Task", 28, True),
    ("Task Description",              "Cross-Dept Task", 36, True),
    ("Task Evidence",                 "Cross-Dept Task", 30, True),
    ("Task Due Date",                 "Cross-Dept Task", 16, False),
    ("Task Created At",               "Cross-Dept Task", 20, False),

    ("IP Recommendations",            "Prescription",   40, True),
    ("Diagnosis",                     "Prescription",   36, True),
    ("Complaints",                    "Prescription",   36, True),
    ("Procedures (Extracted)",        "Prescription",   36, True),
    ("Lab Tests (Extracted)",         "Prescription",   36, True),
    ("Referrals (Extracted)",         "Prescription",   36, True),
    ("IP Admission Advised (flag)",   "Prescription",   22, False),
]

GROUP_COLOR = {
    "Patient":        C_PATIENT,
    "IP Admission":   C_IP,
    "Cross-Dept Task": C_CL,
    "Prescription":   C_EXTRACT,
}


def build_excel(rows, filepath, total_patients):
    wb = Workbook()
    ws = wb.active
    ws.title = "Cross-Dept Clearance"

    ncols = len(COLS)

    # Row 1 — Title
    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    cell_style(ws["A1"],
        f"Batra — IPD Patients: IP Admission Dept  ≠  Clearance/Task Dept  |  "
        f"{total_patients} patients  |  {len(rows)} task rows  |  "
        f"Generated {datetime.now().strftime('%d %b %Y %H:%M')}",
        bg=C_PATIENT, bold=True, size=12, color="FFFFFF")
    ws.row_dimensions[1].height = 30

    # Row 2 — legend
    ws.merge_cells(f"A2:{get_column_letter(ncols)}2")
    cell_style(ws["A2"],
        "Orange highlighted rows = REFERRAL tasks in a dept different from IP Admission dept  |  "
        "Dept names are normalised (ORTHO* → ORTHOPAEDIC, MEDICINE variants → MEDICINE)",
        bg="FFF2CC", size=9, color="7F6000")
    ws.row_dimensions[2].height = 16

    # Row 3 — group headers
    grp_spans = {}
    for ci, (_, grp, _, _) in enumerate(COLS, 1):
        if grp not in grp_spans:
            grp_spans[grp] = [ci, ci]
        else:
            grp_spans[grp][1] = ci
    for grp, (s, e) in grp_spans.items():
        if e > s:
            ws.merge_cells(f"{get_column_letter(s)}3:{get_column_letter(e)}3")
        c = ws.cell(row=3, column=s)
        cell_style(c, grp, bg=GROUP_COLOR.get(grp, "595959"),
                   bold=True, size=10, color="FFFFFF")
    ws.row_dimensions[3].height = 20

    # Row 4 — column headers
    for ci, (label, grp, _, _) in enumerate(COLS, 1):
        c = ws.cell(row=4, column=ci)
        cell_style(c, label, bg=GROUP_COLOR.get(grp, "595959"),
                   bold=True, size=9, color="FFFFFF", wrap=True)
    ws.row_dimensions[4].height = 40

    # Data
    ALT_A, ALT_B = "EAF2FB", "FFFFFF"
    REFERRAL_ROW = "FFF2CC"  # highlight referral cross-dept rows

    for ri, row_data in enumerate(rows, 5):
        alt = ri % 2 == 0
        is_referral = (row_data[15] == "referral")  # cl_type_code col index 15

        for ci, (val, (_, _, _, left)) in enumerate(zip(row_data, COLS), 1):
            c = ws.cell(row=ri, column=ci)
            bg = REFERRAL_ROW if is_referral else (ALT_A if alt else ALT_B)

            if isinstance(val, datetime):
                cell_style(c, val, bg=bg, size=9, fmt="DD-MMM-YY HH:MM")
            elif isinstance(val, bool):
                cell_style(c, "Yes" if val else "No", bg=bg, size=9)
            else:
                txt = str(val) if val is not None else ""
                ha = "left" if left else "center"
                wrap = ci in (18, 24, 25, 28, 29, 30, 31, 32, 33)
                cell_style(c, txt, bg=bg, size=9, halign=ha, wrap=wrap)

        ws.row_dimensions[ri].height = 18

    # Column widths
    for ci, (_, _, w, _) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.freeze_panes = "A5"
    wb.save(filepath)
    print(f"Saved: {filepath}  ({len(rows)} rows, {total_patients} patients)")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("Connecting to batra-pilot DB...")
    conn = get_conn()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            print("Fetching data...")
            cur.execute(SQL)
            raw = cur.fetchall()
    finally:
        conn.close()

    print(f"Raw rows: {len(raw)}")

    # Apply department normalisation and filter cross-dept rows
    kept = []
    for r in raw:
        ip_norm = norm_dept(r["ip_dept_raw"])
        cl_norm = norm_dept(r["cl_dept_raw"])
        if ip_norm == cl_norm:
            continue   # same dept after normalisation → skip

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

            r["ip_task_status"] or "",
            r["ip_task_wf_status"] or "",
            r["ip_task_title"] or "",
            r["ip_dept_raw"] or "",
            ip_norm,
            r["ip_doctor"] or "",
            strip_tz(r["ip_visit_date"]),

            r["cl_type_code"] or "",
            r["cl_type_name"] or "",
            r["cl_title"] or "",
            r["cl_status"] or "",
            r["cl_wf_status"] or "",
            r["cl_dept_raw"] or "",
            cl_norm,
            r["cl_doctor"] or "",
            r["cl_description"] or "",
            parse_evidence(r["cl_evidence"]),
            strip_tz(r["cl_due_date"]),
            strip_tz(r["cl_created_at"]),

            ext["ip_reco"],
            ext["diagnosis"],
            ext["complaints"],
            ext["procedures"],
            ext["lab_tests"],
            ext["referrals"],
            r["ip_admission_advised"],
        ))

    unique_patients = len({r[0] for r in kept})
    print(f"Cross-dept rows (after normalisation): {len(kept)}")
    print(f"Unique patients: {unique_patients}")

    if not kept:
        print("No cross-department data found.")
        return

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        f"Batra_IPD_CrossDept_Clearance_{ts}.xlsx"
    )
    build_excel(kept, out, unique_patients)
    print(f"\nDone → {out}")


if __name__ == "__main__":
    main()
