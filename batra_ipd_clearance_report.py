"""
Batra Pilot — IPD Workflow Patients with IP Admission Task + Clearance/Referral Tasks
--------------------------------------------------------------------------------------
Finds all patients who:
  1. Are in the IPD workflow (workflow_type = 'ipd')
  2. Have an ip_admission task (visits_actions with task_type_code = 'ip_admission')
  3. ALSO have at least one other task from another department (referral/clearance from
     cardiology, medicine, anaesthesia, neurology, nephro, gastro, etc.)

Output columns per row (one row per clearance/other-dept task):
  Patient UUID | Patient ID (UHID/client_uhid) | Patient Name | Age | Gender | Phone
  Primary Doctor | Primary Department
  ip_admission Task Status | ip_admission Task Workflow Status
  Clearance Task Title | Clearance Task Type | Clearance Task Status
  Clearance Task Dept | Clearance Task Doctor | Clearance Task Description
  Clearance Task Evidence | Clearance Task Due Date | Clearance Task Created At
  Prescription extracted_data: ip_recommendations | referrals | procedures | lab_tests | radiology_tests | diagnosis

Usage:
    python batra_ipd_clearance_report.py
"""

import os
import sys
import json
import psycopg2
import psycopg2.extras
from dotenv import load_dotenv
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# ---------------------------------------------------------------------------
# DB connection
# ---------------------------------------------------------------------------

def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST", "34.93.65.151"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME", "batra-pilot"),
        user=os.getenv("DB_USER", "postgres"),
        password=os.getenv("DB_PASSWORD", ""),
    )


# ---------------------------------------------------------------------------
# SQL — main data fetch
# ---------------------------------------------------------------------------

MAIN_SQL = """
WITH ipd_ip_patients AS (
    -- Patients in IPD workflow who have an ip_admission task
    SELECT DISTINCT p.id AS patient_id
    FROM patients p
    JOIN visits_actions va ON va.patient_id = p.id
    JOIN task_types tt     ON va.task_type_id = tt.id
    WHERE p.workflow_type = 'ipd'
      AND tt.task_type_code = 'ip_admission'
),

ip_admission_tasks AS (
    -- The ip_admission task details for each patient
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id,
        va.id               AS ip_task_id,
        va.status           AS ip_task_status,
        va.workflow_status  AS ip_task_wf_status,
        va.workflow_sub_status AS ip_task_wf_sub_status,
        va.title            AS ip_task_title,
        va.due_date         AS ip_task_due_date,
        va.created_at       AS ip_task_created_at,
        pv.doctor_name      AS ip_doctor_name,
        pv.department       AS ip_department,
        pv.id               AS ip_visit_id,
        pv.visit_date       AS ip_visit_date
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    WHERE va.patient_id IN (SELECT patient_id FROM ipd_ip_patients)
      AND tt.task_type_code = 'ip_admission'
    ORDER BY va.patient_id, va.created_at DESC
),

clearance_tasks AS (
    -- All NON ip_admission tasks for the same patients (other dept tasks / clearance)
    SELECT
        va.patient_id,
        va.id               AS cl_task_id,
        tt.task_type_code   AS cl_task_type_code,
        tt.task_type_name   AS cl_task_type_name,
        va.action_type      AS cl_action_type,
        va.title            AS cl_title,
        va.description      AS cl_description,
        va.evidence         AS cl_evidence,
        va.status           AS cl_status,
        va.workflow_status  AS cl_wf_status,
        va.due_date         AS cl_due_date,
        va.created_at       AS cl_created_at,
        pv.department       AS cl_department,
        pv.doctor_name      AS cl_doctor_name,
        pv.visit_date       AS cl_visit_date
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    WHERE va.patient_id IN (SELECT patient_id FROM ipd_ip_patients)
      AND tt.task_type_code != 'ip_admission'
),

-- Get prescription extracted_data for each patient's primary IPD visit
patient_prescriptions AS (
    SELECT DISTINCT ON (p.id)
        p.id AS patient_id,
        pr.extracted_data,
        pr.ip_admission_advised,
        pr.prescription_type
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

    -- ip_admission task
    ipa.ip_task_id,
    ipa.ip_task_status,
    ipa.ip_task_wf_status,
    ipa.ip_task_wf_sub_status,
    ipa.ip_task_title,
    ipa.ip_task_due_date,
    ipa.ip_task_created_at,
    ipa.ip_doctor_name,
    ipa.ip_department,
    ipa.ip_visit_date,

    -- clearance/other task
    ct.cl_task_id,
    ct.cl_task_type_code,
    ct.cl_task_type_name,
    ct.cl_action_type,
    ct.cl_title,
    ct.cl_description,
    ct.cl_evidence,
    ct.cl_status,
    ct.cl_wf_status,
    ct.cl_due_date,
    ct.cl_created_at,
    ct.cl_department,
    ct.cl_doctor_name,
    ct.cl_visit_date,

    -- prescription extracted data
    pp.extracted_data,
    pp.ip_admission_advised,
    pp.prescription_type

FROM patients p
JOIN ip_admission_tasks ipa ON ipa.patient_id = p.id
JOIN clearance_tasks    ct  ON ct.patient_id  = p.id
LEFT JOIN patient_prescriptions pp ON pp.patient_id = p.id

ORDER BY p.name, ct.cl_created_at DESC
"""


# ---------------------------------------------------------------------------
# Helpers to parse extracted_data
# ---------------------------------------------------------------------------

def safe_list(data, *path):
    """Drill into nested dict/list by path and return as joined string."""
    val = data
    for key in path:
        if isinstance(val, dict):
            val = val.get(key)
        elif isinstance(val, list):
            try:
                val = val[key]
            except (IndexError, TypeError):
                return ""
        else:
            return ""
    if val is None:
        return ""
    if isinstance(val, list):
        return " | ".join(str(v) for v in val if v)
    return str(val)


def parse_extracted(extracted_data):
    """Return a dict of flattened fields from extracted_data jsonb."""
    out = {
        "ip_recommendations": "",
        "referrals_extracted": "",
        "procedures_extracted": "",
        "lab_tests_extracted": "",
        "radiology_tests_extracted": "",
        "diagnosis": "",
        "complaints": "",
        "medications": "",
        "confidence": "",
        "prescription_type_extracted": "",
    }
    if not extracted_data or not isinstance(extracted_data, dict):
        return out

    rr = extracted_data.get("raw_record", {})
    da = rr.get("doctors_advice", {}) if isinstance(rr, dict) else {}
    aci = rr.get("additional_clinical_info", {}) if isinstance(rr, dict) else {}
    ec = rr.get("existing_complaints", {}) if isinstance(rr, dict) else {}
    meds = rr.get("medications", {}) if isinstance(rr, dict) else {}
    meta = extracted_data.get("metadata", {})

    out["ip_recommendations"]       = safe_list(da, "ip_recommendations")
    out["referrals_extracted"]      = safe_list(da, "referrals")
    out["procedures_extracted"]     = safe_list(da, "procedures")
    out["lab_tests_extracted"]      = safe_list(da, "lab_tests_advised")
    out["radiology_tests_extracted"]= safe_list(da, "radiology_tests_advised")
    out["diagnosis"]                = safe_list(aci, "diagnosis")
    out["complaints"]               = safe_list(ec, "complaints")

    presc_meds = meds.get("prescribed_medications", []) if isinstance(meds, dict) else []
    if isinstance(presc_meds, list):
        med_names = [m.get("name") or m.get("drug_name") or str(m) for m in presc_meds if m]
        out["medications"] = " | ".join(str(x) for x in med_names if x)

    out["confidence"]               = str(meta.get("confidence", "")) if isinstance(meta, dict) else ""
    out["prescription_type_extracted"] = str(rr.get("prescription_type", "")) if isinstance(rr, dict) else ""

    return out


def parse_evidence(evidence):
    """Parse evidence jsonb field."""
    if not evidence:
        return ""
    if isinstance(evidence, dict):
        item = evidence.get("item", {})
        if isinstance(item, dict):
            return item.get("name", str(evidence))
        return json.dumps(evidence)
    return str(evidence)


# ---------------------------------------------------------------------------
# Excel generation
# ---------------------------------------------------------------------------

H_DARK   = "1F4E79"
H_BLUE   = "2E75B6"
H_GREEN  = "375623"
H_PURPLE = "5B3A8B"
H_ORANGE = "843C0C"
H_GRAY   = "595959"
ALT_A    = "EAF2FB"
ALT_B    = "FFFFFF"

thin_s  = Side(style="thin",   color="BFBFBF")
med_s   = Side(style="medium", color="1F4E79")
B_THIN  = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
B_MED   = Border(left=med_s,  right=med_s,  top=med_s,  bottom=med_s)


def sc(cell, value=None, bg=None, bold=False, size=10, color="000000",
       halign="center", valign="center", wrap=False, fmt=None):
    if value is not None:
        cell.value = value
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", bold=bold, size=size, color=color)
    cell.alignment = Alignment(horizontal=halign, vertical=valign,
                               wrap_text=wrap)
    if fmt:
        cell.number_format = fmt
    cell.border = B_THIN


COLUMNS = [
    # (header_label, group, width)
    ("Patient UUID",                    "Patient",          38),
    ("Patient ID (UHID)",               "Patient",          16),
    ("Patient Name",                    "Patient",          22),
    ("Age",                             "Patient",          7),
    ("Gender",                          "Patient",          9),
    ("Phone",                           "Patient",          14),
    ("Workflow Status",                 "Patient",          18),
    ("Workflow Sub-Status",             "Patient",          20),
    ("Workflow Secondary Status",       "Patient",          22),

    ("IP Admission Task ID",            "IP Admission Task", 38),
    ("IP Task Status",                  "IP Admission Task", 16),
    ("IP Task WF Status",               "IP Admission Task", 18),
    ("IP Task WF Sub-Status",           "IP Admission Task", 20),
    ("IP Task Title",                   "IP Admission Task", 30),
    ("IP Task Due Date",                "IP Admission Task", 16),
    ("IP Task Created At",              "IP Admission Task", 20),
    ("Primary Doctor",                  "IP Admission Task", 28),
    ("Primary Department",              "IP Admission Task", 22),
    ("IP Visit Date",                   "IP Admission Task", 16),

    ("Clearance Task ID",               "Clearance / Other Task", 38),
    ("Task Type Code",                  "Clearance / Other Task", 20),
    ("Task Type Name",                  "Clearance / Other Task", 20),
    ("Action Type",                     "Clearance / Other Task", 16),
    ("Task Title",                      "Clearance / Other Task", 36),
    ("Task Description",                "Clearance / Other Task", 40),
    ("Task Evidence",                   "Clearance / Other Task", 30),
    ("Task Status",                     "Clearance / Other Task", 16),
    ("Task WF Status",                  "Clearance / Other Task", 18),
    ("Task Due Date",                   "Clearance / Other Task", 16),
    ("Task Created At",                 "Clearance / Other Task", 20),
    ("Task Department",                 "Clearance / Other Task", 22),
    ("Task Doctor",                     "Clearance / Other Task", 28),
    ("Task Visit Date",                 "Clearance / Other Task", 16),

    ("IP Recommendations",              "Prescription Extract", 40),
    ("Referrals (Extracted)",           "Prescription Extract", 36),
    ("Procedures (Extracted)",          "Prescription Extract", 36),
    ("Lab Tests (Extracted)",           "Prescription Extract", 36),
    ("Radiology Tests (Extracted)",     "Prescription Extract", 36),
    ("Diagnosis",                       "Prescription Extract", 36),
    ("Complaints",                      "Prescription Extract", 36),
    ("Medications",                     "Prescription Extract", 40),
    ("Extraction Confidence",           "Prescription Extract", 14),
    ("IP Admission Advised (flag)",     "Prescription Extract", 22),
    ("Prescription Type",               "Prescription Extract", 18),
]

GROUP_COLORS = {
    "Patient":                  H_DARK,
    "IP Admission Task":        H_BLUE,
    "Clearance / Other Task":   H_GREEN,
    "Prescription Extract":     H_PURPLE,
}


def build_excel(rows, filepath):
    wb = Workbook()
    ws = wb.active
    ws.title = "IPD Clearance Report"

    total_cols = len(COLUMNS)

    # Row 1: Title
    ws.merge_cells(f"A1:{get_column_letter(total_cols)}1")
    sc(ws["A1"],
       "Batra Hospital — IPD Patients: IP Admission + Clearance / Other Department Tasks",
       bg=H_DARK, bold=True, size=13, color="FFFFFF")
    ws.row_dimensions[1].height = 32

    # Row 2: Generated date
    ws.merge_cells(f"A2:{get_column_letter(total_cols)}2")
    sc(ws["A2"],
       f"Generated: {datetime.now().strftime('%d %B %Y  %H:%M')}   |   Total Rows: {len(rows)}",
       bg="F2F7FC", size=9, color="595959")
    ws.row_dimensions[2].height = 16

    # Row 3: Group headers
    groups_seen = {}
    for ci, (_, grp, _) in enumerate(COLUMNS, 1):
        if grp not in groups_seen:
            groups_seen[grp] = [ci, ci]
        else:
            groups_seen[grp][1] = ci

    for grp, (start_c, end_c) in groups_seen.items():
        if end_c > start_c:
            ws.merge_cells(
                f"{get_column_letter(start_c)}3:{get_column_letter(end_c)}3"
            )
        c = ws.cell(row=3, column=start_c)
        sc(c, grp, bg=GROUP_COLORS.get(grp, H_GRAY),
           bold=True, size=10, color="FFFFFF")
    ws.row_dimensions[3].height = 20

    # Row 4: Column headers
    for ci, (label, grp, _) in enumerate(COLUMNS, 1):
        c = ws.cell(row=4, column=ci)
        sc(c, label, bg=GROUP_COLORS.get(grp, H_GRAY),
           bold=True, size=9, color="FFFFFF", wrap=True)
    ws.row_dimensions[4].height = 40

    # Data rows
    for ri, row in enumerate(rows, 5):
        alt = ri % 2 == 0
        bg = ALT_A if alt else ALT_B

        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci)
            if isinstance(val, datetime):
                sc(c, val, bg=bg, size=9, halign="center", fmt="DD-MMM-YYYY HH:MM")
            elif isinstance(val, bool):
                sc(c, "Yes" if val else "No", bg=bg, size=9, halign="center")
            else:
                txt = str(val) if val is not None else ""
                ha = "left" if ci in (3, 14, 24, 25, 26, 17, 32) else "center"
                sc(c, txt, bg=bg, size=9, halign=ha, wrap=(ci in (24, 25, 26, 34, 35, 36, 37, 38, 39, 40, 41)))
        ws.row_dimensions[ri].height = 18

    # Column widths
    for ci, (_, _, width) in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = width

    ws.freeze_panes = "A5"
    wb.save(filepath)
    print(f"Saved: {filepath}  ({len(rows)} rows)")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("Connecting to batra-pilot DB...")
    conn = get_conn()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            print("Fetching IPD patients with ip_admission + clearance/other tasks...")
            cur.execute(MAIN_SQL)
            raw_rows = cur.fetchall()
    finally:
        conn.close()

    print(f"Raw rows fetched: {len(raw_rows)}")

    if not raw_rows:
        print("No data found. Exiting.")
        sys.exit(0)

    def strip_tz(val):
        """Remove timezone info from datetime so openpyxl can write it."""
        if isinstance(val, datetime) and val.tzinfo is not None:
            return val.replace(tzinfo=None)
        return val

    # Build flat rows for Excel
    excel_rows = []
    for r in raw_rows:
        ext = parse_extracted(r["extracted_data"])

        row = (
            str(r["patient_uuid"]),
            r["patient_id"] or "",
            r["patient_name"] or "",
            r["age"] or "",
            str(r["gender"]) if r["gender"] else "",
            r["phone"] or "",
            r["workflow_status"] or "",
            r["workflow_sub_status"] or "",
            r["workflow_secondary_status"] or "",

            str(r["ip_task_id"]) if r["ip_task_id"] else "",
            r["ip_task_status"] or "",
            r["ip_task_wf_status"] or "",
            r["ip_task_wf_sub_status"] or "",
            r["ip_task_title"] or "",
            strip_tz(r["ip_task_due_date"]),
            strip_tz(r["ip_task_created_at"]),
            r["ip_doctor_name"] or "",
            r["ip_department"] or "",
            strip_tz(r["ip_visit_date"]),

            str(r["cl_task_id"]) if r["cl_task_id"] else "",
            r["cl_task_type_code"] or "",
            r["cl_task_type_name"] or "",
            r["cl_action_type"] or "",
            r["cl_title"] or "",
            r["cl_description"] or "",
            parse_evidence(r["cl_evidence"]),
            r["cl_status"] or "",
            r["cl_wf_status"] or "",
            strip_tz(r["cl_due_date"]),
            strip_tz(r["cl_created_at"]),
            r["cl_department"] or "",
            r["cl_doctor_name"] or "",
            strip_tz(r["cl_visit_date"]),

            ext["ip_recommendations"],
            ext["referrals_extracted"],
            ext["procedures_extracted"],
            ext["lab_tests_extracted"],
            ext["radiology_tests_extracted"],
            ext["diagnosis"],
            ext["complaints"],
            ext["medications"],
            ext["confidence"],
            r["ip_admission_advised"],
            r["prescription_type"] or ext["prescription_type_extracted"],
        )
        excel_rows.append(row)

    # Unique patients
    unique_patients = len({r[0] for r in excel_rows})
    print(f"Unique patients : {unique_patients}")
    print(f"Total task rows : {len(excel_rows)}")

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        f"Batra_IPD_Clearance_Tasks_{ts}.xlsx"
    )

    build_excel(excel_rows, out_path)
    print(f"\nDone. File saved to:\n  {out_path}")


if __name__ == "__main__":
    main()
