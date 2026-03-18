import os
from collections import Counter, defaultdict
from datetime import datetime, timedelta

import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

load_dotenv()

COLORS = {
    "dark_blue": "1F4E78",
    "header_blue": "BDD7EE",
    "light_green": "E2F0D9",
    "gray": "F2F2F2",
    "white": "FFFFFF",
}

TASK_LABELS = {
    "obstetrics": "Obstetrics",
    "ip_admission": "IP Admission",
    "procedure": "Procedure",
    "vaccination": "Vaccination",
    "radiology_test": "Radiology Test",
    "lab_test": "Lab Test",
    "follow_up": "Follow Up",
    "referral": "Referral",
    "medication": "Medications",
}

GYNAE_WORKFLOW_IDS = {
    "2254e0f4-f5b5-43fd-aeec-60edfd145e78",
    "54360be6-fc75-45aa-bce9-16daf57d8f10",
}
PEDIATRIC_WORKFLOW_IDS = {
    "6c5aff0f-ca94-4d82-a87b-fa7cb8c3f215",
    "8498276c-1f83-4057-bfd5-f2d427f910c5",
}


def get_db_connection():
    return psycopg2.connect(
        host=os.getenv("DB_HOST", "localhost"),
        database=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        port=os.getenv("DB_PORT", "5432"),
    )


def parse_date(value):
    return datetime.strptime(value, "%d-%m-%Y").date()


def ask_inputs():
    while True:
        try:
            start_date = parse_date(input("Enter START date (DD-MM-YYYY): ").strip())
            end_date = parse_date(input("Enter END date (DD-MM-YYYY): ").strip())
            if end_date < start_date:
                print("End date must be >= start date.")
                continue
            break
        except ValueError:
            print("Invalid format. Use DD-MM-YYYY.")

    center_name = input("Enter center name (optional): ").strip() or None
    return start_date, end_date, center_name


def pct(num, den):
    if not den:
        return 0
    return int(((num / den) * 100) + 0.5)


def normalize_trimester(value):
    v = str(value or "").strip().lower()
    v = v.replace("-", " ").replace("_", " ")
    if v in {"t1", "t 1", "1", "first", "first trimester", "trimester 1", "trimester1", "tri 1"}:
        return "T1"
    if v in {"t2", "t 2", "2", "second", "second trimester", "trimester 2", "trimester2", "tri 2"}:
        return "T2"
    if v in {"t3", "t 3", "3", "third", "third trimester", "trimester 3", "trimester3", "tri 3"}:
        return "T3"
    return "Others"


def normalize_admission_type(value):
    v = str(value or "").strip().lower()
    if "surg" in v:
        return "Surgical"
    if "deliver" in v or "c-section" in v or "caes" in v:
        return "Delivery"
    return "Others"


def normalize_admission_captured_bucket(value):
    v = str(value or "").strip().lower()
    if "medical" in v:
        return "Medical Management"
    return "Others"


def normalize_department(department, workflow_code=None, workflow_id=None, allow_workflow_code_fallback=True):
    wid = str(workflow_id or "").strip().lower()
    wcode = str(workflow_code or "").strip().lower()
    if wid in GYNAE_WORKFLOW_IDS:
        return "Gynecology"
    if wid in PEDIATRIC_WORKFLOW_IDS:
        return "Pediatrics"
    # Upload-side fallback from prescription workflow_code (as per reference query)
    if allow_workflow_code_fallback:
        if wcode == "upload_gynae_obs_workflow":
            return "Gynecology"
        if wcode == "upload_prescription_workflow":
            return "Pediatrics"
    return "Others"


def style_cell(cell, fill=None, bold=False, font_color="000000", align="center"):
    if fill:
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    cell.font = Font(name="Calibri", size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    thin = Side(style="thin", color="000000")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def fetch_uploader_breakup(conn, start_date, end_date, center_name):
    start_ts = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
    end_ts = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

    query = """
    SELECT
        p.id AS prescription_id,
        pv.id AS visit_id,
        pv.patient_id AS visit_patient_id,
        p.center_id,
        c.name AS center_name,
        c.hospital_id,
        h.name AS hospital_name,
        p.uploaded_by,
        COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown') AS uploader_name,
        p.status,
        p.form_data->>'workflow_code' AS workflow_code,
        CASE
            WHEN p.form_data->>'workflow_code' = 'upload_prescription_workflow' THEN 'Other OPD'
            WHEN p.form_data->>'workflow_code' = 'upload_gynae_obs_workflow' THEN 'Gynaecology OPD'
            ELSE 'Unknown'
        END AS workflow_name,
        pv.department,
        pv.workflow_id AS visit_workflow_id,
        w.workflow_code AS visit_workflow_code,
        (p.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS created_at_ist,
        p.created_at AS created_at_utc
    FROM public.prescriptions p
    LEFT JOIN public.patient_visits pv
        ON p.id = pv.prescription_id
    LEFT JOIN public.users u
        ON p.uploaded_by = u.id
    LEFT JOIN public.centers c
        ON p.center_id = c.id
    LEFT JOIN public.hospitals h
        ON c.hospital_id = h.id
    LEFT JOIN public.workflows w
        ON pv.workflow_id = w.id
    WHERE p.created_at >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
      AND p.created_at <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
      AND (%s IS NULL OR c.name = %s)
    ORDER BY p.created_at ASC;
    """
    with conn.cursor() as cur:
        cur.execute(query, (start_ts, end_ts, center_name, center_name))
        return cur.fetchall()


def fetch_opportunities_detail(conn, start_date, end_date, center_name):
    start_ts = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
    end_ts = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

    query = """
    WITH base AS (
        SELECT
            va.visit_id,
            va.patient_id,
            va.agent_id,
            va.action_type AS task_type,
            CASE
                WHEN va.workflow_status = 'visited' THEN 'visited'
                WHEN va.workflow_status = 'booking' THEN 'booking'
                WHEN va.workflow_status = 'cost_help' THEN 'cost_help'
                WHEN va.workflow_status = 'insurance_loan_pending' THEN 'insurance_loan_pending'
                WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 'waiting_for_doctor_reports'
                WHEN va.workflow_status = 'fitness_awaited' THEN 'fitness_awaited'
                WHEN va.workflow_status = 'on_medications' THEN 'on_medications'
                WHEN va.workflow_status = 'second_opinion' THEN 'second_opinion'
                WHEN va.workflow_status = 'follow_up' THEN 'follow_up'
                WHEN va.workflow_status = 'not_interested' THEN 'not_interested'
                WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach' THEN 'not_connected'
                ELSE 'pending'
            END AS status,
            CASE
                WHEN va.workflow_status = 'visited' THEN 1
                WHEN va.workflow_status = 'booking' THEN 2
                WHEN va.workflow_status = 'cost_help' THEN 3
                WHEN va.workflow_status = 'insurance_loan_pending' THEN 4
                WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 5
                WHEN va.workflow_status = 'fitness_awaited' THEN 6
                WHEN va.workflow_status = 'on_medications' THEN 7
                WHEN va.workflow_status = 'second_opinion' THEN 8
                WHEN va.workflow_status = 'follow_up' THEN 9
                WHEN va.workflow_status = 'not_interested' THEN 10
                WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
                ELSE 12
            END AS priority,
            va.created_at
        FROM public.visits_actions va
        INNER JOIN public.patient_visits pv
            ON va.visit_id = pv.id
        LEFT JOIN public.prescriptions pr
            ON pv.prescription_id = pr.id
        LEFT JOIN public.centers c
            ON pr.center_id = c.id
        WHERE va.action_type IN (
            'ip_admission', 'obstetrics', 'radiology_test',
            'lab_test', 'follow_up', 'referral', 'medication'
        )
          AND va.workflow_status <> 'not_advised'
          AND pv.visit_date >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
          AND pv.visit_date <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
          AND (%s IS NULL OR c.name = %s)
    ),
    patient_level_tasks AS (
        SELECT DISTINCT ON (b.patient_id, b.task_type)
            b.visit_id, b.patient_id, b.task_type, b.agent_id, b.status, b.created_at
        FROM base b
        WHERE b.task_type IN ('ip_admission', 'obstetrics')
        ORDER BY b.patient_id, b.task_type, b.priority, b.created_at DESC
    ),
    visit_level_tasks AS (
        SELECT DISTINCT ON (b.visit_id, b.task_type)
            b.visit_id, b.patient_id, b.task_type, b.agent_id, b.status, b.created_at
        FROM base b
        WHERE b.task_type IN ('radiology_test', 'lab_test', 'follow_up', 'referral', 'medication')
        ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
    )
    SELECT
        t.task_type,
        t.agent_id,
        COALESCE(NULLIF(TRIM(ua.first_name), ''), t.agent_id, 'Unassigned') AS agent_name,
        pv.department,
        pv.workflow_id AS visit_workflow_id,
        w.workflow_code AS visit_workflow_code,
        CASE
            WHEN t.status IN (
                'cost_help', 'insurance_loan_pending', 'waiting_for_doctor_reports',
                'fitness_awaited', 'on_medications', 'second_opinion'
            ) THEN 'follow_up'
            ELSE t.status
        END AS final_status,
        CASE
            WHEN t.task_type = 'ip_admission'
            THEN p.clinical_summary->'medical_tags'->>'admission_type'
            ELSE NULL
        END AS admission_type,
        CASE
            WHEN t.task_type = 'obstetrics'
            THEN p.clinical_summary->'pregnancy_dating'->>'trimester'
            ELSE NULL
        END AS timester,
        COALESCE(p.first_visit, false) AS first_visit
    FROM (
        SELECT * FROM patient_level_tasks
        UNION ALL
        SELECT * FROM visit_level_tasks
    ) t
    LEFT JOIN public.patient_visits pv
           ON t.visit_id = pv.id
    LEFT JOIN public.prescriptions pr
           ON pv.prescription_id = pr.id
    LEFT JOIN public.centers c
           ON pr.center_id = c.id
    LEFT JOIN public.hospitals h
           ON c.hospital_id = h.id
    LEFT JOIN public.workflows w
           ON pv.workflow_id = w.id
    LEFT JOIN public.users ua
           ON t.agent_id = ua.id
    LEFT JOIN public.patients p
           ON t.patient_id = p.id
    WHERE p.is_active = true
      AND (%s IS NULL OR c.name = %s)
    ORDER BY (pv.visit_date AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') DESC;
    """
    with conn.cursor() as cur:
        cur.execute(query, (start_ts, end_ts, center_name, center_name, center_name, center_name))
        rows = cur.fetchall()
    return rows


def create_uploader_sheet(wb, end_date, uploader_rows):
    ws = wb.active
    ws.title = "Uploader-wise Uploads"
    ws.merge_cells("A1:G1")
    ws["A1"] = f"User-wise Prescriptions Upload - {end_date.strftime('%d %b')}"
    style_cell(ws["A1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    for c in ["B1", "C1", "D1", "E1", "F1", "G1"]:
        style_cell(ws[c], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])

    headers = ["Uploader Name", "Workflow Codes", "Gynaecology", "Pediatrics", "Grand Total", "Distribution"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=2, column=i, value=h)
        style_cell(ws.cell(row=2, column=i), fill=COLORS["header_blue"], bold=True)

    # Deduplicate at prescription level, but infer department from all joined visit rows.
    per_rx = {}
    for row in uploader_rows:
        prescription_id = row[0]
        uploader_name = row[8]
        form_workflow_code = row[10]
        department = row[12]
        visit_workflow_id = row[13]
        visit_workflow_code = row[14]
        norm_dept = normalize_department(department, visit_workflow_code or form_workflow_code, visit_workflow_id)
        if prescription_id not in per_rx:
            per_rx[prescription_id] = {
                "uploader_name": uploader_name,
                "departments": set(),
                "workflow_codes": set(),
            }
        if form_workflow_code:
            per_rx[prescription_id]["workflow_codes"].add(str(form_workflow_code))
        if visit_workflow_code:
            per_rx[prescription_id]["workflow_codes"].add(str(visit_workflow_code))
        if norm_dept in {"Gynecology", "Pediatrics"}:
            per_rx[prescription_id]["departments"].add(norm_dept)

    counts = defaultdict(lambda: {"Gynecology": 0, "Pediatrics": 0, "workflow_codes": set()})
    for item in per_rx.values():
        uploader = item["uploader_name"]
        depts = item["departments"]
        counts[uploader]["workflow_codes"].update(item["workflow_codes"])
        if "Gynecology" in depts:
            counts[uploader]["Gynecology"] += 1
        elif "Pediatrics" in depts:
            counts[uploader]["Pediatrics"] += 1

    uploader_summary = []
    for uploader, dept_counts in counts.items():
        g = dept_counts["Gynecology"]
        p = dept_counts["Pediatrics"]
        t = g + p
        if t > 0:
            wf = ", ".join(sorted(dept_counts["workflow_codes"])) if dept_counts["workflow_codes"] else ""
            uploader_summary.append((uploader, wf, g, p, t))
    uploader_summary.sort(key=lambda x: (-x[4], x[0].lower()))

    total = sum(r[4] for r in uploader_summary)
    row = 3
    for uploader_name, wf_codes, gyn_count, ped_count, grand_total in uploader_summary:
        ws.cell(row=row, column=1, value=uploader_name)
        ws.cell(row=row, column=2, value=wf_codes)
        ws.cell(row=row, column=3, value=int(gyn_count or 0))
        ws.cell(row=row, column=4, value=int(ped_count or 0))
        ws.cell(row=row, column=5, value=int(grand_total or 0))
        ws.cell(row=row, column=6, value=f"{pct(grand_total or 0, total)}%")
        for col in range(1, 7):
            style_cell(ws.cell(row=row, column=col), fill=COLORS["gray"])
        row += 1

    ws.cell(row=row, column=1, value="Grand Total")
    ws.cell(row=row, column=2, value="")
    ws.cell(row=row, column=3, value=sum(int(r[2] or 0) for r in uploader_summary))
    ws.cell(row=row, column=4, value=sum(int(r[3] or 0) for r in uploader_summary))
    ws.cell(row=row, column=5, value=int(total))
    ws.cell(row=row, column=6, value="100%")
    for col in range(1, 7):
        style_cell(ws.cell(row=row, column=col), fill=COLORS["header_blue"], bold=True)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 12


def create_opportunities_sheet(wb, end_date, detail_rows, uploader_rows):
    ws = wb.create_sheet("Dept-wise Opportunities")
    ws.merge_cells("A1:H1")
    ws["A1"] = f"Department-wise Opportunities Created - {end_date.strftime('%d %b')}"
    style_cell(ws["A1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    for c in ["B1", "C1", "D1", "E1", "F1", "G1", "H1"]:
        style_cell(ws[c], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    # Header block (exact 2-row layout)
    ws.merge_cells("A2:B3")
    ws["A2"] = "Actionables"
    style_cell(ws["A2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["B2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["A3"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["B3"], fill=COLORS["header_blue"], bold=True)

    ws.merge_cells("C2:D2")
    ws["C2"] = "Gynaecology"
    style_cell(ws["C2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["D2"], fill=COLORS["header_blue"], bold=True)

    ws.merge_cells("E2:F2")
    ws["E2"] = "Pediatrics"
    style_cell(ws["E2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["F2"], fill=COLORS["header_blue"], bold=True)

    ws.merge_cells("G2:H2")
    ws["G2"] = "Grand Total"
    style_cell(ws["G2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["H2"], fill=COLORS["header_blue"], bold=True)

    ws["C3"] = "Count"
    ws["D3"] = "Distribution"
    ws["E3"] = "Count"
    ws["F3"] = "Distribution"
    ws["G3"] = "Count"
    ws["H3"] = "Distribution"
    for c in ["C3", "D3", "E3", "F3", "G3", "H3"]:
        style_cell(ws[c], fill=COLORS["header_blue"], bold=True)

    # Total Patients must align with uploader-wise grand totals (unique prescriptions).
    upload_totals = {"Gynecology": 0, "Pediatrics": 0}
    rx_dept_map = {}
    for row in uploader_rows:
        rx_id = row[0]
        form_workflow_code = row[10]
        department = row[12]
        visit_workflow_id = row[13]
        visit_workflow_code = row[14]
        dept = normalize_department(department, visit_workflow_code or form_workflow_code, visit_workflow_id)
        if rx_id not in rx_dept_map:
            rx_dept_map[rx_id] = set()
        if dept in {"Gynecology", "Pediatrics"}:
            rx_dept_map[rx_id].add(dept)
    for depts in rx_dept_map.values():
        if "Gynecology" in depts:
            upload_totals["Gynecology"] += 1
        elif "Pediatrics" in depts:
            upload_totals["Pediatrics"] += 1

    dept_totals = {"Gynecology": 0, "Pediatrics": 0}
    task_dept_counts = defaultdict(lambda: {"Gynecology": 0, "Pediatrics": 0})

    obst_trim = {"Gynecology": Counter(), "Pediatrics": Counter()}
    ip_type = {"Gynecology": Counter(), "Pediatrics": Counter()}

    for task_type, _agent_id, _agent_name, department, visit_workflow_id, visit_workflow_code, _final_status, admission_type, timester, _first_visit in detail_rows:
        dept = normalize_department(
            department,
            visit_workflow_code,
            visit_workflow_id,
            allow_workflow_code_fallback=False,
        )
        if dept not in ("Gynecology", "Pediatrics"):
            continue
        dept_totals[dept] += 1
        task_dept_counts[task_type][dept] += 1
        if task_type == "obstetrics":
            obst_trim[dept][normalize_trimester(timester)] += 1
        if task_type == "ip_admission":
            ip_type[dept][normalize_admission_type(admission_type)] += 1

    grand_total = dept_totals["Gynecology"] + dept_totals["Pediatrics"]
    row = 4

    ordered_tasks = [
        "obstetrics",
        "ip_admission",
        "radiology_test",
        "lab_test",
        "follow_up",
        "referral",
        "medication",
    ]

    for task in ordered_tasks:
        g = task_dept_counts[task]["Gynecology"]
        p = task_dept_counts[task]["Pediatrics"]
        t = g + p
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value=TASK_LABELS[task])
        ws.cell(row=row, column=3, value=g if g else "")
        ws.cell(row=row, column=4, value=f"{pct(g, dept_totals['Gynecology'])}%" if dept_totals["Gynecology"] else "0%")
        ws.cell(row=row, column=5, value=p if p else "")
        ws.cell(row=row, column=6, value=f"{pct(p, dept_totals['Pediatrics'])}%" if dept_totals["Pediatrics"] else "0%")
        ws.cell(row=row, column=7, value=t if t else "")
        ws.cell(row=row, column=8, value=f"{pct(t, grand_total)}%" if grand_total else "0%")
        for col in range(1, 9):
            style_cell(ws.cell(row=row, column=col), fill=COLORS["light_green"] if task in ("obstetrics", "ip_admission") else COLORS["gray"], bold=task in ("obstetrics", "ip_admission"))
        row += 1

        if task == "obstetrics" and t:
            for key in ["T1", "T2", "T3", "Others"]:
                gg = obst_trim["Gynecology"][key]
                pp = obst_trim["Pediatrics"][key]
                ws.cell(row=row, column=1, value="")
                ws.cell(row=row, column=2, value=f"-{key}")
                ws.cell(row=row, column=3, value=f"{gg} ({pct(gg, g)}%)" if g else "")
                ws.cell(row=row, column=5, value=f"{pp} ({pct(pp, p)}%)" if p else "")
                for col in range(1, 9):
                    style_cell(ws.cell(row=row, column=col), fill=COLORS["gray"])
                row += 1

        if task == "ip_admission" and t:
            for key in ["Surgical", "Delivery", "Others"]:
                gg = ip_type["Gynecology"][key]
                pp = ip_type["Pediatrics"][key]
                ws.cell(row=row, column=1, value="")
                ws.cell(row=row, column=2, value=f"-{key}")
                ws.cell(row=row, column=3, value=f"{gg} ({pct(gg, g)}%)" if g else "")
                ws.cell(row=row, column=5, value=f"{pp} ({pct(pp, p)}%)" if p else "")
                for col in range(1, 9):
                    style_cell(ws.cell(row=row, column=col), fill=COLORS["gray"])
                row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.cell(row=row, column=1, value="Total Patients")
    ws.cell(row=row, column=3, value=upload_totals["Gynecology"])
    ws.cell(row=row, column=4, value="100%")
    ws.cell(row=row, column=5, value=upload_totals["Pediatrics"])
    ws.cell(row=row, column=6, value="100%")
    ws.cell(row=row, column=7, value=upload_totals["Gynecology"] + upload_totals["Pediatrics"])
    ws.cell(row=row, column=8, value="100%")
    for col in range(1, 9):
        style_cell(ws.cell(row=row, column=col), fill=COLORS["header_blue"], bold=True)

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 14
    ws.column_dimensions["G"].width = 14
    ws.column_dimensions["H"].width = 14


def create_agent_wise_sheet(wb, end_date, uploader_rows):
    ws = wb.create_sheet("Agent-wise Uploads")
    ws.merge_cells("A1:G1")
    ws["A1"] = f"Agent-wise Prescription Uploads - {end_date.strftime('%d %b')}"
    style_cell(ws["A1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    for c in ["B1", "C1", "D1", "E1", "F1", "G1"]:
        style_cell(ws[c], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])

    headers = ["Agent", "Workflow Codes", "Gynecology", "Pediatrics", "Grand Total", "Distribution"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=2, column=i, value=h)
        style_cell(ws.cell(row=2, column=i), fill=COLORS["header_blue"], bold=True)

    # Agent-wise uploads from prescription upload query (same source as uploader-wise).
    per_rx = {}
    for row in uploader_rows:
        prescription_id = row[0]
        uploader_name = row[8]
        form_workflow_code = row[10]
        department = row[12]
        visit_workflow_id = row[13]
        visit_workflow_code = row[14]
        dept = normalize_department(department, visit_workflow_code or form_workflow_code, visit_workflow_id)
        if prescription_id not in per_rx:
            per_rx[prescription_id] = {"agent": uploader_name, "departments": set(), "workflow_codes": set()}
        if form_workflow_code:
            per_rx[prescription_id]["workflow_codes"].add(str(form_workflow_code))
        if visit_workflow_code:
            per_rx[prescription_id]["workflow_codes"].add(str(visit_workflow_code))
        if dept in {"Gynecology", "Pediatrics"}:
            per_rx[prescription_id]["departments"].add(dept)

    agent_counts = defaultdict(lambda: {"Gynecology": 0, "Pediatrics": 0, "workflow_codes": set()})
    for item in per_rx.values():
        depts = item["departments"]
        agent = item["agent"]
        agent_counts[agent]["workflow_codes"].update(item["workflow_codes"])
        if "Gynecology" in depts:
            agent_counts[agent]["Gynecology"] += 1
        elif "Pediatrics" in depts:
            agent_counts[agent]["Pediatrics"] += 1

    rows = []
    for agent, c in agent_counts.items():
        g = c["Gynecology"]
        p = c["Pediatrics"]
        t = g + p
        if t > 0:
            wf = ", ".join(sorted(c["workflow_codes"])) if c["workflow_codes"] else ""
            rows.append((agent, wf, g, p, t))
    rows.sort(key=lambda x: (-x[4], x[0].lower()))

    total = sum(r[4] for r in rows)
    row = 3
    for agent, wf_codes, g, p, t in rows:
        ws.cell(row=row, column=1, value=agent)
        ws.cell(row=row, column=2, value=wf_codes)
        ws.cell(row=row, column=3, value=g)
        ws.cell(row=row, column=4, value=p)
        ws.cell(row=row, column=5, value=t)
        ws.cell(row=row, column=6, value=f"{pct(t, total)}%")
        for col in range(1, 7):
            style_cell(ws.cell(row=row, column=col), fill=COLORS["gray"])
        row += 1

    ws.cell(row=row, column=1, value="Grand Total")
    ws.cell(row=row, column=2, value="")
    ws.cell(row=row, column=3, value=sum(r[2] for r in rows))
    ws.cell(row=row, column=4, value=sum(r[3] for r in rows))
    ws.cell(row=row, column=5, value=total)
    ws.cell(row=row, column=6, value="100%")
    for col in range(1, 7):
        style_cell(ws.cell(row=row, column=col), fill=COLORS["header_blue"], bold=True)

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 12


def create_opportunities_captured_sheet(wb, end_date, detail_rows, uploader_rows):
    ws = wb.create_sheet("Opportunities Captured")
    ws.merge_cells("A1:F1")
    ws["A1"] = f"Opportunities Captured - {end_date.strftime('%d %b')}"
    style_cell(ws["A1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    for c in ["B1", "C1", "D1", "E1", "F1"]:
        style_cell(ws[c], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])

    # Total prescriptions (unique, classified to gyn/ped using upload source)
    rx_map = {}
    for row in uploader_rows:
        rx_id = row[0]
        form_workflow_code = row[10]
        department = row[12]
        visit_workflow_id = row[13]
        visit_workflow_code = row[14]
        dept = normalize_department(department, visit_workflow_code or form_workflow_code, visit_workflow_id)
        if rx_id not in rx_map:
            rx_map[rx_id] = set()
        if dept in {"Gynecology", "Pediatrics"}:
            rx_map[rx_id].add(dept)
    total_prescriptions = sum(1 for v in rx_map.values() if v)

    ws.merge_cells("A2:B2")
    ws["A2"] = "Total Prescriptions"
    ws.merge_cells("C2:F2")
    ws["C2"] = int(total_prescriptions)
    for c in ["A2", "B2", "C2", "D2", "E2", "F2"]:
        style_cell(ws[c], fill=COLORS["header_blue"], bold=True)

    headers = ["Actionables", "First Visit", "Multiple Visits", "Total", "Distribution"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=3, column=i, value=h)
        style_cell(ws.cell(row=3, column=i), fill=COLORS["header_blue"], bold=True)

    # strict workflow-id-based classification for opportunities
    filtered = []
    for r in detail_rows:
        task_type, _aid, _aname, department, visit_workflow_id, visit_workflow_code, _fstatus, admission_type, timester, first_visit = r
        dept = normalize_department(
            department,
            visit_workflow_code,
            visit_workflow_id,
            allow_workflow_code_fallback=False,
        )
        if dept in {"Gynecology", "Pediatrics"}:
            filtered.append((task_type, admission_type, timester, bool(first_visit)))

    task_counts = Counter(x[0] for x in filtered)
    row = 4

    # Obstetrics block
    obst = [x for x in filtered if x[0] == "obstetrics"]
    if obst:
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 4, end_column=1)
        ws.cell(row=row, column=1, value="Obstetrics")
        style_cell(ws.cell(row=row, column=1), fill=COLORS["gray"], bold=True)

        for idx, key in enumerate(["T1", "T2", "T3", "Others"]):
            rr = row + idx
            subset = [x for x in obst if normalize_trimester(x[2]) == key]
            first_c = sum(1 for x in subset if x[3] is True)
            mult_c = sum(1 for x in subset if x[3] is not True)
            tot_c = first_c + mult_c
            ws.cell(row=rr, column=2, value=key)
            ws.cell(row=rr, column=3, value=first_c if first_c else "")
            ws.cell(row=rr, column=4, value=mult_c if mult_c else "")
            ws.cell(row=rr, column=5, value=f"{tot_c} ({pct(tot_c, len(obst))}%)" if tot_c else "0 (0%)")
            ws.cell(row=rr, column=6, value="")
            for c in range(2, 7):
                style_cell(ws.cell(row=rr, column=c), fill=COLORS["gray"])

        rr = row + 4
        first_t = sum(1 for x in obst if x[3] is True)
        mult_t = sum(1 for x in obst if x[3] is not True)
        tot_t = len(obst)
        ws.cell(row=rr, column=2, value="Total")
        ws.cell(row=rr, column=3, value=first_t if first_t else "")
        ws.cell(row=rr, column=4, value=mult_t if mult_t else "")
        ws.cell(row=rr, column=5, value=tot_t)
        ws.cell(row=rr, column=6, value=f"{pct(tot_t, total_prescriptions)}%")
        for c in range(2, 7):
            style_cell(ws.cell(row=rr, column=c), fill=COLORS["header_blue"], bold=True)
        row = rr + 1

    # IP Admissions block
    ipr = [x for x in filtered if x[0] == "ip_admission"]
    if ipr:
        ws.merge_cells(start_row=row, start_column=1, end_row=row + 2, end_column=1)
        ws.cell(row=row, column=1, value="IP Admissions")
        style_cell(ws.cell(row=row, column=1), fill=COLORS["gray"], bold=True)
        for idx, key in enumerate(["Medical Management", "Others"]):
            rr = row + idx
            cnt = sum(1 for x in ipr if normalize_admission_captured_bucket(x[1]) == key)
            ws.cell(row=rr, column=2, value=key)
            ws.cell(row=rr, column=3, value="")
            ws.cell(row=rr, column=4, value="")
            ws.cell(row=rr, column=5, value=f"{cnt} ({pct(cnt, len(ipr))}%)" if cnt else "0 (0%)")
            ws.cell(row=rr, column=6, value="")
            for c in range(2, 7):
                style_cell(ws.cell(row=rr, column=c), fill=COLORS["gray"])
        rr = row + 2
        ws.cell(row=rr, column=2, value="Total")
        ws.cell(row=rr, column=5, value=len(ipr))
        ws.cell(row=rr, column=6, value=f"{pct(len(ipr), total_prescriptions)}%")
        for c in range(2, 7):
            style_cell(ws.cell(row=rr, column=c), fill=COLORS["header_blue"], bold=True)
        row = rr + 1

    # Remaining rows (same order as sample)
    remain = [
        ("Procedure", task_counts.get("procedure", 0)),
        ("Vaccination", task_counts.get("vaccination", 0)),
        ("Follow Up", task_counts.get("follow_up", 0)),
        ("Radiology", task_counts.get("radiology_test", 0)),
        ("Lab Tests", task_counts.get("lab_test", 0)),
        ("Referral", task_counts.get("referral", 0)),
        ("Medications", task_counts.get("medication", 0)),
    ]
    for label, cnt in remain:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=5, value=cnt if cnt else "")
        ws.cell(row=row, column=6, value=f"{pct(cnt, total_prescriptions)}%")
        for c in range(1, 7):
            style_cell(ws.cell(row=row, column=c), fill=COLORS["gray"], bold=(label in {"Procedure", "Vaccination", "Follow Up", "Radiology", "Lab Tests", "Referral", "Medications"}))
        row += 1

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 14


def create_daily_upload_trend_sheet(wb, start_date, end_date, uploader_rows):
    ws = wb.create_sheet("Daily Upload Trend")
    ws.merge_cells("A1:D1")
    ws["A1"] = f"Prescription Upload Trend (Day-wise) - {start_date.strftime('%d %b')} to {end_date.strftime('%d %b')}"
    style_cell(ws["A1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    style_cell(ws["B1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    style_cell(ws["C1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    style_cell(ws["D1"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])

    headers = ["Date", "Obs Prescription Count", "Gynae Prescription Count", "Total Prescriptions"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=2, column=i, value=h)
        style_cell(ws.cell(row=2, column=i), fill=COLORS["header_blue"], bold=True)

    # Day-wise unique prescription counts using upload workflow_code from prescriptions.form_data.
    # Mapping per requirement:
    # - upload_gynae_obs_workflow -> Obs
    # - upload_prescription_workflow -> Gynae
    day_map = defaultdict(lambda: {"obs": set(), "gynae": set()})
    for row in uploader_rows:
        prescription_id = row[0]
        workflow_code = str(row[10] or "").strip().lower()
        created_at_ist = row[15]
        if not created_at_ist:
            continue
        day_key = created_at_ist.date()

        if workflow_code == "upload_gynae_obs_workflow":
            day_map[day_key]["obs"].add(prescription_id)
        elif workflow_code == "upload_prescription_workflow":
            day_map[day_key]["gynae"].add(prescription_id)

    row = 3
    current = start_date
    while current <= end_date:
        obs_count = len(day_map[current]["obs"])
        gynae_count = len(day_map[current]["gynae"])

        ws.cell(row=row, column=1, value=current.strftime("%d-%m-%Y"))
        ws.cell(row=row, column=2, value=obs_count)
        total_count = obs_count + gynae_count
        ws.cell(row=row, column=3, value=gynae_count)
        ws.cell(row=row, column=4, value=total_count)
        for col in range(1, 5):
            style_cell(ws.cell(row=row, column=col), fill=COLORS["gray"])
        row += 1
        current += timedelta(days=1)

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 20
def main():
    start_date, end_date, center_name = ask_inputs()
    conn = get_db_connection()
    try:
        uploader_rows = fetch_uploader_breakup(conn, start_date, end_date, center_name)
        detail_rows = fetch_opportunities_detail(conn, start_date, end_date, center_name)
    finally:
        conn.close()

    wb = Workbook()
    create_uploader_sheet(wb, end_date, uploader_rows)
    create_opportunities_sheet(wb, end_date, detail_rows, uploader_rows)
    create_opportunities_captured_sheet(wb, end_date, detail_rows, uploader_rows)
    create_agent_wise_sheet(wb, end_date, uploader_rows)
    create_daily_upload_trend_sheet(wb, start_date, end_date, uploader_rows)

    out = f"Uploader_Department_Opportunities_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx"
    wb.save(out)
    print(f"Report generated: {out}")
    if center_name:
        print(f"Center filter: {center_name}")
    else:
        print("Center filter: ALL")


if __name__ == "__main__":
    main()


