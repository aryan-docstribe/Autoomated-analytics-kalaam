import os
from collections import Counter
from datetime import datetime, timedelta

import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

load_dotenv()

COLORS = {
    "dark_blue": "1F4E78",
    "header_blue": "9DC3E6",
    "section_blue": "B4C7E7",
    "gray": "E7E6E6",
    "white": "FFFFFF",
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
                print("End date must be on or after start date.")
                continue
            break
        except ValueError:
            print("Invalid date format. Please use DD-MM-YYYY.")

    center_name = input("Enter center name [Motherhood_Gurugram]: ").strip() or "Motherhood_Gurugram"
    return start_date, end_date, center_name


def fetch_total_prescriptions(conn, start_date, end_date, center_name):
    query = """
    SELECT COUNT(p.id)
    FROM public.prescriptions p
    LEFT JOIN public.centers c ON p.center_id = c.id
    WHERE c.name = %s
      AND (p.created_at AT TIME ZONE 'Asia/Kolkata')::date >= %s
      AND (p.created_at AT TIME ZONE 'Asia/Kolkata')::date <= %s;
    """
    with conn.cursor() as cur:
        cur.execute(query, (center_name, start_date, end_date))
        return cur.fetchone()[0] or 0


def fetch_opportunity_rows(conn, start_date, end_date, center_name):
    start_ts = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
    end_exclusive = end_date + timedelta(days=1)
    end_ts = f"{end_exclusive.strftime('%Y-%m-%d')} 00:00:00"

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
                WHEN va.workflow_status = 'new'
                     AND va.workflow_secondary_status = 'couldnt_reach' THEN 'not_connected'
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
                WHEN va.workflow_status = 'new'
                     AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
                ELSE 12
            END AS priority,
            va.created_at
        FROM public.visits_actions va
        INNER JOIN public.patient_visits pv ON va.visit_id = pv.id
        WHERE va.action_type IN (
            'ip_admission', 'obstetrics', 'radiology_test', 'lab_test',
            'follow_up', 'referral', 'medication'
        )
          AND va.workflow_status <> 'not_advised'
          AND pv.visit_date >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
          AND pv.visit_date <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
    ),
    patient_level_tasks AS (
        SELECT DISTINCT ON (b.patient_id, b.task_type)
            b.visit_id,
            b.patient_id,
            b.task_type,
            b.agent_id,
            b.status,
            b.created_at
        FROM base b
        WHERE b.task_type IN ('ip_admission', 'obstetrics')
        ORDER BY b.patient_id, b.task_type, b.priority, b.created_at DESC
    ),
    visit_level_tasks AS (
        SELECT DISTINCT ON (b.visit_id, b.task_type)
            b.visit_id,
            b.patient_id,
            b.task_type,
            b.agent_id,
            b.status,
            b.created_at
        FROM base b
        WHERE b.task_type IN ('radiology_test', 'lab_test', 'follow_up', 'referral', 'medication')
        ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
    ),
    final_rows AS (
        SELECT
            t.visit_id,
            t.patient_id,
            t.task_type,
            c.name AS center_name,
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
                WHEN t.task_type = 'ip_admission'
                THEN p.clinical_summary->'medical_tags'->>'admission_plan_type'
                ELSE NULL
            END AS admission_plan_type,
            CASE
                WHEN t.task_type = 'obstetrics'
                THEN p.clinical_summary->'pregnancy_dating'->>'trimester'
                ELSE NULL
            END AS trimester,
            p.first_visit,
            p.is_active
        FROM (
            SELECT * FROM patient_level_tasks
            UNION ALL
            SELECT * FROM visit_level_tasks
        ) t
        LEFT JOIN public.patient_visits pv ON t.visit_id = pv.id
        LEFT JOIN public.prescriptions pr ON pv.prescription_id = pr.id
        LEFT JOIN public.centers c ON pr.center_id = c.id
        LEFT JOIN public.patients p ON t.patient_id = p.id
        WHERE c.name = %s
    )
    SELECT
        fr.task_type,
        fr.trimester,
        fr.admission_type,
        fr.admission_plan_type,
        CASE
            WHEN fr.task_type = 'obstetrics' AND fr.first_visit = true THEN 'first'
            ELSE 'multiple'
        END AS obst_visit_bucket
    FROM final_rows fr
    WHERE fr.is_active = true;
    """

    with conn.cursor() as cur:
        cur.execute(query, (start_ts, end_ts, center_name))
        rows = cur.fetchall()

    result = []
    for row in rows:
        result.append(
            {
                "task_type": row[0],
                "trimester": row[1],
                "admission_type": row[2],
                "admission_plan_type": row[3],
                "obst_visit_bucket": row[4],
            }
        )
    return result


def normalize_trimester(value):
    v = (value or "").strip().lower()
    if v in {"t1", "1", "first", "first trimester", "trimester 1"}:
        return "T1"
    if v in {"t2", "2", "second", "second trimester", "trimester 2"}:
        return "T2"
    if v in {"t3", "3", "third", "third trimester", "trimester 3"}:
        return "T3"
    return "Others"


def normalize_admission_kind(admission_type, admission_plan_type):
    text = f"{(admission_type or '').lower()} {(admission_plan_type or '').lower()}"
    if "delivery" in text or "c-section" in text or "caesarean" in text:
        return "Delivery"
    if "surg" in text:
        return "Surgical"
    return "Surgical"


def pct(count, total):
    if not total:
        return "0%"
    return f"{int(((count / total) * 100) + 0.5)}%"


def style_cell(cell, fill=None, bold=False, color="000000", align="center"):
    if fill:
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    cell.font = Font(name="Calibri", size=12, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    thin = Side(style="thin", color="000000")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def create_report(start_date, end_date, center_name, total_prescriptions, rows):
    task_counts = Counter(r["task_type"] for r in rows)

    obst_rows = [r for r in rows if r["task_type"] == "obstetrics"]
    obst_trimester_counts = Counter(normalize_trimester(r["trimester"]) for r in obst_rows)
    obst_first = Counter(normalize_trimester(r["trimester"]) for r in obst_rows if r["obst_visit_bucket"] == "first")
    obst_multiple = Counter(normalize_trimester(r["trimester"]) for r in obst_rows if r["obst_visit_bucket"] == "multiple")
    obst_total = len(obst_rows)

    adm_rows = [r for r in rows if r["task_type"] == "ip_admission"]
    adm_counts = Counter(normalize_admission_kind(r["admission_type"], r["admission_plan_type"]) for r in adm_rows)
    adm_total = len(adm_rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "Opportunities Captured"

    ws.merge_cells("A1:F1")
    ws["A1"] = f"Opportunities Captured - {end_date.strftime('%d %b')}"
    style_cell(ws["A1"], fill=COLORS["dark_blue"], bold=True, color=COLORS["white"])

    ws.merge_cells("A2:C2")
    ws["A2"] = "Total Prescriptions"
    ws.merge_cells("D2:F2")
    ws["D2"] = int(total_prescriptions)
    style_cell(ws["A2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["D2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["B2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["C2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["E2"], fill=COLORS["header_blue"], bold=True)
    style_cell(ws["F2"], fill=COLORS["header_blue"], bold=True)

    ws.merge_cells("A3:A8")
    ws["A3"] = "Obstetrics"
    for r in range(3, 9):
        style_cell(ws[f"A{r}"], bold=True)

    headers = ["Trimester", "First Visit", "Multiple Visit", "Total", "Distribution"]
    for idx, head in enumerate(headers, start=2):
        cell = ws.cell(row=3, column=idx)
        cell.value = head
        style_cell(cell, bold=True)

    trim_order = ["T1", "T2", "T3", "Others"]
    current_row = 4
    for tr in trim_order:
        ws[f"B{current_row}"] = tr
        ws[f"C{current_row}"] = obst_first.get(tr, 0)
        ws[f"D{current_row}"] = obst_multiple.get(tr, 0)
        ws[f"E{current_row}"] = obst_trimester_counts.get(tr, 0)
        ws[f"F{current_row}"] = pct(obst_trimester_counts.get(tr, 0), total_prescriptions)
        for col in "BCDEF":
            style_cell(ws[f"{col}{current_row}"])
        current_row += 1

    ws["B8"] = "Total"
    ws["C8"] = sum(obst_first.values())
    ws["D8"] = sum(obst_multiple.values())
    ws["E8"] = obst_total
    ws["F8"] = pct(obst_total, total_prescriptions)
    for col in "BCDEF":
        style_cell(ws[f"{col}8"], fill=COLORS["section_blue"], bold=True)

    ws.merge_cells("A9:A11")
    ws["A9"] = "Admissions"
    for r in range(9, 12):
        style_cell(ws[f"A{r}"], bold=True)

    ws["B9"] = "Surgical"
    ws["E9"] = adm_counts.get("Surgical", 0)
    ws["F9"] = pct(adm_counts.get("Surgical", 0), adm_total)

    ws["B10"] = "Delivery"
    ws["E10"] = adm_counts.get("Delivery", 0)
    ws["F10"] = pct(adm_counts.get("Delivery", 0), adm_total)

    for r in (9, 10):
        for col in "BCDEF":
            style_cell(ws[f"{col}{r}"])

    ws["B11"] = "Total"
    ws["E11"] = adm_total
    ws["F11"] = "100%" if adm_total else "0%"
    for col in "BCDEF":
        style_cell(ws[f"{col}11"], fill=COLORS["section_blue"], bold=True)

    tail_rows = [
        (12, "Radiology", task_counts.get("radiology_test", 0)),
        (13, "Lab test", task_counts.get("lab_test", 0)),
        (14, "Follow up", task_counts.get("follow_up", 0)),
        (15, "Referral", task_counts.get("referral", 0)),
        (16, "Medication", task_counts.get("medication", 0)),
    ]

    for r, label, count in tail_rows:
        ws.merge_cells(f"A{r}:C{r}")
        ws[f"A{r}"] = label
        ws[f"E{r}"] = count
        ws[f"F{r}"] = pct(count, total_prescriptions)
        style_cell(ws[f"A{r}"], bold=True)
        style_cell(ws[f"B{r}"])
        style_cell(ws[f"C{r}"])
        style_cell(ws[f"D{r}"])
        style_cell(ws[f"E{r}"])
        style_cell(ws[f"F{r}"])

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 14

    filename = f"Opportunities_Captured_{center_name}_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx"
    try:
        wb.save(filename)
        return filename
    except PermissionError:
        fallback = (
            f"Opportunities_Captured_{center_name}_{start_date.strftime('%d-%m-%Y')}"
            f"_to_{end_date.strftime('%d-%m-%Y')}_{datetime.now().strftime('%H%M%S')}.xlsx"
        )
        wb.save(fallback)
        return fallback


def main():
    start_date, end_date, center_name = ask_inputs()
    conn = get_db_connection()
    try:
        total_prescriptions = fetch_total_prescriptions(conn, start_date, end_date, center_name)
        rows = fetch_opportunity_rows(conn, start_date, end_date, center_name)
    finally:
        conn.close()

    output = create_report(start_date, end_date, center_name, total_prescriptions, rows)
    print(f"Report created: {output}")


if __name__ == "__main__":
    main()
