import os
from datetime import datetime, timedelta

import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

load_dotenv()

COLORS = {
    "title": "0F5A78",
    "header": "A9CDDD",
    "light_green": "D9EAD3",
    "green": "4EA72E",
    "light_blue": "C9D6E3",
    "red": "D40000",
    "beige": "EBD6C9",
    "yellow": "EEF09A",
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
                print("End date must be >= start date.")
                continue
            break
        except ValueError:
            print("Invalid date format. Use DD-MM-YYYY.")

    summary_center = input("Enter summary center name [KPHB branch]: ").strip() or "KPHB branch"
    extraction_methods_str = input("Enter extraction_method(s) comma-separated [csv_import_obs_followup]: ").strip() or "csv_import_obs_followup"
    extraction_methods = [x.strip() for x in extraction_methods_str.split(",") if x.strip()]
    return start_date, end_date, summary_center, extraction_methods


def style_cell(cell, fill=None, bold=False, color="000000", align="center", size=12):
    if fill:
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    cell.font = Font(name="Calibri", size=size, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    thin = Side(style="thin", color="333333")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def pct(num, den):
    if not den:
        return "0%"
    return f"{int(((num / den) * 100) + 0.5)}%"


def fetch_raw_rows(conn, start_date, end_date, extraction_methods):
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
        LEFT JOIN public.prescriptions pr ON pv.prescription_id = pr.id
        WHERE va.action_type IN (
            'ip_admission','obstetrics','radiology_test','lab_test','follow_up',
            'referral','medication','procedure','vaccination'
        )
          AND va.workflow_status <> 'not_advised'
          AND COALESCE(pr.extraction_method, '') = ANY(%s)
          AND pv.visit_date >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
          AND pv.visit_date <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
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
        ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
    )
    SELECT
        t.visit_id,
        t.patient_id,
        t.task_type,
        pr.center_id,
        c.name AS center_name,
        c.hospital_id,
        h.name AS hospital_name,
        pv.department,
        pv.doctor_name,
        (pv.visit_date AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS visit_date_ist,
        t.agent_id,
        t.status,
        CASE
            WHEN t.status IN (
                'cost_help','insurance_loan_pending','waiting_for_doctor_reports',
                'fitness_awaited','on_medications','second_opinion'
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
            THEN p.clinical_summary->'medical_tags'->>'admission_urgency'
            ELSE NULL
        END AS admission_urgency,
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
        (t.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata') AS last_action_date_ist,
        p.is_active
    FROM visit_level_tasks t
    LEFT JOIN public.patient_visits pv ON t.visit_id = pv.id
    LEFT JOIN public.prescriptions pr ON pv.prescription_id = pr.id
    LEFT JOIN public.centers c ON pr.center_id = c.id
    LEFT JOIN public.hospitals h ON c.hospital_id = h.id
    LEFT JOIN public.patients p ON t.patient_id = p.id
    ORDER BY visit_date_ist DESC;
    """

    with conn.cursor() as cur:
        cur.execute(query, (extraction_methods, start_ts, end_ts))
        rows = cur.fetchall()

    columns = [
        "visit_id", "patient_id", "task_type", "center_id", "center_name", "hospital_id", "hospital_name",
        "department", "doctor_name", "visit_date_ist", "agent_id", "status", "final_status",
        "admission_type", "admission_urgency", "admission_plan_type", "trimester", "last_action_date_ist", "is_active"
    ]
    return columns, rows


def build_summary(rows, summary_center):
    frows = [r for r in rows if str(r[4] or "").strip().lower() == summary_center.strip().lower() and bool(r[18])]

    total = len(frows)
    attempted = sum(1 for r in frows if str(r[12]) != "pending")
    connected = sum(1 for r in frows if str(r[12]) not in {"pending", "not_connected"})
    visited = sum(1 for r in frows if str(r[12]) == "visited")
    booking = sum(1 for r in frows if str(r[12]) == "booking")
    follow_up = sum(1 for r in frows if str(r[12]) == "follow_up")
    not_interested = sum(1 for r in frows if str(r[12]) == "not_interested")
    not_connected = sum(1 for r in frows if str(r[12]) == "not_connected")
    pending = sum(1 for r in frows if str(r[12]) == "pending")

    conversion_den = connected
    conversion_num = visited + booking

    return {
        "total": total,
        "attempted": attempted,
        "connected": connected,
        "visited": visited,
        "booking": booking,
        "follow_up": follow_up,
        "not_interested": not_interested,
        "not_connected": not_connected,
        "pending": pending,
        "attempted_pct": pct(attempted, total),
        "connected_pct": pct(connected, attempted),
        "visited_pct": pct(visited, connected),
        "booking_pct": pct(booking, connected),
        "follow_up_pct": pct(follow_up, connected),
        "not_interested_pct": pct(not_interested, connected),
        "conversion_pct": pct(conversion_num, conversion_den),
    }


def create_report(start_date, end_date, summary_center, columns, rows, metrics):
    wb = Workbook()

    raw_ws = wb.active
    raw_ws.title = "Raw_Data"

    for i, col in enumerate(columns, start=1):
        raw_ws.cell(row=1, column=i, value=col)
        style_cell(raw_ws.cell(row=1, column=i), fill=COLORS["header"], bold=True, size=11)

    for r_idx, row in enumerate(rows, start=2):
        for c_idx, value in enumerate(row, start=1):
            raw_ws.cell(row=r_idx, column=c_idx, value=value)
            style_cell(raw_ws.cell(row=r_idx, column=c_idx), size=10)

    for col in range(1, len(columns) + 1):
        raw_ws.column_dimensions[chr(64 + col) if col <= 26 else "A"].width = 18

    ws = wb.create_sheet("OPD_Opportunities")
    ws.merge_cells("A1:C1")
    ws["A1"] = "OPD Opportunities"
    style_cell(ws["A1"], fill=COLORS["title"], bold=True, color=COLORS["white"], align="center", size=16)

    ws["A2"] = "Units"
    ws["B2"] = summary_center
    ws["C2"] = ""
    style_cell(ws["A2"], fill=COLORS["header"], bold=True, size=14)
    style_cell(ws["B2"], fill=COLORS["header"], bold=True, size=14)
    style_cell(ws["C2"], fill=COLORS["header"], bold=True, size=14)

    rows_out = [
        ("Total Opportunities", str(metrics["total"]), ""),
        ("Attempted", f"{metrics['attempted']} ({metrics['attempted_pct']})", ""),
        ("Connected", f"{metrics['connected']} ({metrics['connected_pct']})", ""),
        ("Visited", str(metrics["visited"]), metrics["visited_pct"]),
        ("Future Bookings", str(metrics["booking"]), metrics["booking_pct"]),
        ("Conversion ((Visited + Bookings) / Connected Patients)", metrics["conversion_pct"], ""),
        ("Follow Up", str(metrics["follow_up"]), metrics["follow_up_pct"]),
        ("Not Interested", str(metrics["not_interested"]), metrics["not_interested_pct"]),
        ("Not Connected", str(metrics["not_connected"]), ""),
        ("Pending", str(metrics["pending"]), ""),
    ]

    for idx, (label, v1, v2) in enumerate(rows_out, start=3):
        ws[f"A{idx}"] = label
        ws[f"B{idx}"] = v1
        ws[f"C{idx}"] = v2

        fill = COLORS["white"]
        font_color = "000000"
        if idx in (6, 7):
            fill = COLORS["light_green"]
        elif idx == 8:
            fill = COLORS["green"]
            font_color = COLORS["white"]
        elif idx == 9:
            fill = COLORS["light_blue"]
        elif idx == 10:
            fill = COLORS["red"]
            font_color = COLORS["white"]
        elif idx == 11:
            fill = COLORS["beige"]
        elif idx == 12:
            fill = COLORS["yellow"]

        style_cell(ws[f"A{idx}"], fill=fill, bold=True if idx in (8, 10) else False, color=font_color)
        style_cell(ws[f"B{idx}"], fill=fill, bold=True if idx in (8, 10) else False, color=font_color)
        style_cell(ws[f"C{idx}"], fill=fill, bold=True if idx in (8, 10) else False, color=font_color)

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 14

    out = f"CSV_Sravani_{summary_center.replace(' ', '_')}_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx"
    wb.save(out)
    return out


def main():
    print("=" * 100)
    print("CSV SRAVANI REPORT".center(100))
    print("=" * 100)

    start_date, end_date, summary_center, extraction_methods = ask_inputs()

    conn = get_db_connection()
    try:
        columns, rows = fetch_raw_rows(conn, start_date, end_date, extraction_methods)
    finally:
        conn.close()

    metrics = build_summary(rows, summary_center)
    out = create_report(start_date, end_date, summary_center, columns, rows, metrics)

    print(f"\nReport generated: {out}")
    print(f"Raw rows: {len(rows)}")
    print(f"Extraction methods: {', '.join(extraction_methods)}")
    print(f"{summary_center} opportunities (is_active=true): {metrics['total']}")


if __name__ == "__main__":
    main()
