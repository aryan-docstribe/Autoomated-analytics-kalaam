import os
from datetime import datetime, timedelta

import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from tabulate import tabulate

load_dotenv()

COLORS = {
    "title_fill": "0F5D7A",
    "header_fill": "D9EAF7",
    "bar_fill": "5BB6DE",
    "ipd_fill": "F28C38",
    "line_fill": "F2F2F2",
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
        except ValueError:
            print("Invalid date format. Use DD-MM-YYYY.")
            continue

        if end_date < start_date:
            print("End date must be >= start date.")
            continue

        center_name = input("Enter center name: ").strip()
        if not center_name:
            print("Center name is required.")
            continue

        return start_date, end_date, center_name


def fetch_prescription_rows(start_date, end_date, center_name):
    start_ts = f"{start_date:%Y-%m-%d} 00:00:00"
    end_ts = f"{(end_date + timedelta(days=1)):%Y-%m-%d} 00:00:00"

    query = """
    WITH prescriptions_in_scope AS (
        SELECT
            p.id AS prescription_id,
            p.center_id,
            c.name AS center_name,
            c.hospital_id,
            h.name AS hospital_name,
            p.uploaded_by,
            u.first_name AS uploader_name,
            p.status,
            p.form_data->>'workflow_code' AS workflow_code,
            CASE
                WHEN p.form_data->>'workflow_code' = 'upload_prescription_workflow'
                    THEN 'Other OPD'
                WHEN p.form_data->>'workflow_code' = 'upload_gynae_obs_workflow'
                    THEN 'Gynaecology OPD'
                ELSE 'Unknown'
            END AS workflow_name,
            (p.created_at AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')::date AS created_date_ist,
            p.created_at AS created_at_utc
        FROM public.prescriptions p
        LEFT JOIN public.users u
            ON p.uploaded_by = u.id
        LEFT JOIN public.centers c
            ON p.center_id = c.id
        LEFT JOIN public.hospitals h
            ON c.hospital_id = h.id
        WHERE p.created_at >= (
            TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
        )
          AND p.created_at < (
            TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
        )
          AND c.name = %s
    ),
    prescription_department AS (
        SELECT DISTINCT ON (pv.prescription_id)
            pv.prescription_id,
            COALESCE(NULLIF(TRIM(pv.department), ''), 'Others') AS department
        FROM public.patient_visits pv
        INNER JOIN prescriptions_in_scope pis
            ON pis.prescription_id = pv.prescription_id
        ORDER BY pv.prescription_id, pv.visit_date DESC NULLS LAST, pv.id DESC
    ),
    base AS (
        SELECT
            pis.prescription_id,
            va.visit_id,
            va.patient_id,
            va.agent_id,
            va.action_type AS task_type,
            va.source,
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
        INNER JOIN public.patient_visits pv
            ON va.visit_id = pv.id
        INNER JOIN prescriptions_in_scope pis
            ON pis.prescription_id = pv.prescription_id
        WHERE va.action_type IN (
            'ip_admission',
            'obstetrics',
            'radiology_test',
            'lab_test',
            'follow_up',
            'referral',
            'medication',
            'procedure',
            'vaccination'
        )
          AND va.workflow_status <> 'not_advised'
          AND COALESCE(va.source, '') <> 'csv_import_kphb'
    ),
    patient_level_tasks AS (
        SELECT DISTINCT ON (b.prescription_id, b.patient_id, b.task_type)
            b.prescription_id,
            b.visit_id,
            b.patient_id,
            b.task_type,
            b.agent_id,
            b.status,
            b.created_at
        FROM base b
        WHERE b.task_type IN ('ip_admission', 'obstetrics')
        ORDER BY b.prescription_id, b.patient_id, b.task_type, b.priority, b.created_at DESC
    ),
    visit_level_tasks AS (
        SELECT DISTINCT ON (b.prescription_id, b.visit_id, b.task_type)
            b.prescription_id,
            b.visit_id,
            b.patient_id,
            b.task_type,
            b.agent_id,
            b.status,
            b.created_at
        FROM base b
        WHERE b.task_type IN (
            'radiology_test',
            'lab_test',
            'follow_up',
            'referral',
            'medication',
            'procedure',
            'vaccination'
        )
        ORDER BY b.prescription_id, b.visit_id, b.task_type, b.priority, b.created_at DESC
    ),
    final_tasks AS (
        SELECT * FROM patient_level_tasks
        UNION ALL
        SELECT * FROM visit_level_tasks
    ),
    ipd_prescriptions AS (
        SELECT DISTINCT
            ft.prescription_id
        FROM final_tasks ft
        WHERE ft.task_type = 'ip_admission'
    )
    SELECT DISTINCT
        pis.prescription_id,
        pis.created_date_ist,
        pis.center_name,
        COALESCE(pd.department, 'Others') AS department,
        CASE
            WHEN ip.prescription_id IS NOT NULL THEN 1
            ELSE 0
        END AS has_ipd_advised
    FROM prescriptions_in_scope pis
    LEFT JOIN prescription_department pd
        ON pd.prescription_id = pis.prescription_id
    LEFT JOIN ipd_prescriptions ip
        ON ip.prescription_id = pis.prescription_id
    ORDER BY pis.created_date_ist ASC, pis.prescription_id, department;
    """

    conn = get_db_connection()
    try:
        with conn.cursor() as cur:
            cur.execute(query, (start_ts, end_ts, center_name))
            rows = cur.fetchall()
        return [
            {
                "prescription_id": row[0],
                "created_date": row[1],
                "center_name": row[2],
                "department": row[3],
                "has_ipd_advised": bool(row[4]),
            }
            for row in rows
        ]
    finally:
        conn.close()


def build_weekly_summary(rows, start_date, end_date):
    unique_rows = {}
    for row in rows:
        unique_rows[row["prescription_id"]] = row

    week_ranges = []
    bucket_start = start_date
    while bucket_start <= end_date:
        bucket_end = min(bucket_start + timedelta(days=6), end_date)
        week_ranges.append(
            {
                "start": bucket_start,
                "end": bucket_end,
                "label": f"{bucket_start:%b %d} - {bucket_end:%b %d}",
                "opd_count": 0,
                "ipd_advised_count": 0,
                "pct": 0,
            }
        )
        bucket_start = bucket_end + timedelta(days=1)

    for row in unique_rows.values():
        created_date = row["created_date"]
        if created_date is None or created_date < start_date or created_date > end_date:
            continue

        bucket_index = (created_date - start_date).days // 7
        week_ranges[bucket_index]["opd_count"] += 1
        if row["has_ipd_advised"]:
            week_ranges[bucket_index]["ipd_advised_count"] += 1

    for bucket in week_ranges:
        opd_count = bucket["opd_count"]
        if opd_count > 0:
            bucket["pct"] = round((bucket["ipd_advised_count"] / opd_count) * 100)

    return week_ranges


def build_department_summary(rows):
    summary = {}

    for row in rows:
        department = row["department"] or "Others"
        item = summary.setdefault(
            department,
            {
                "department": department,
                "prescription_ids": set(),
                "ipd_prescription_ids": set(),
            },
        )
        item["prescription_ids"].add(row["prescription_id"])
        if row["has_ipd_advised"]:
            item["ipd_prescription_ids"].add(row["prescription_id"])

    department_rows = []
    for department, item in summary.items():
        opd_count = len(item["prescription_ids"])
        ipd_count = len(item["ipd_prescription_ids"])
        pct = round((ipd_count / opd_count) * 100) if opd_count > 0 else 0
        department_rows.append(
            {
                "department": department,
                "opd_count": opd_count,
                "ipd_advised_count": ipd_count,
                "pct": pct,
            }
        )

    department_rows.sort(key=lambda row: (-row["opd_count"], row["department"]))
    return department_rows


def print_summary(summary_rows, center_name, start_date, end_date):
    table_rows = [
        [row["label"], row["opd_count"], row["ipd_advised_count"], f'{row["pct"]}%']
        for row in summary_rows
    ]
    print(f"\nCenter: {center_name}")
    print(f"Date Range: {start_date:%d-%m-%Y} to {end_date:%d-%m-%Y}")
    print(tabulate(table_rows, headers=["Date", "OPD Count", "IPD Advised Count", "%"], tablefmt="grid"))


def print_department_summary(summary_rows):
    table_rows = [
        [row["department"], row["opd_count"], row["ipd_advised_count"], f'{row["pct"]}%']
        for row in summary_rows
    ]
    print("\nDepartment-wise Summary")
    print(tabulate(table_rows, headers=["Department", "OPD", "IPD", "IP Advise %"], tablefmt="grid"))


def style_cell(cell, fill=None, bold=False, font_color="000000", align="center"):
    if fill:
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    cell.font = Font(name="Calibri", size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    thin = Side(style="thin", color="000000")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def write_excel_report(summary_rows, department_rows, center_name, start_date, end_date):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Weekly Summary"

    sheet.merge_cells("A1:D1")
    sheet["A1"] = f"Weekly OPD vs IPD Summary - {center_name}"
    style_cell(sheet["A1"], fill=COLORS["title_fill"], bold=True, font_color=COLORS["white"])

    sheet["A2"] = f"Date Range: {start_date:%d-%m-%Y} to {end_date:%d-%m-%Y}"
    sheet.merge_cells("A2:D2")
    style_cell(sheet["A2"], fill=COLORS["header_fill"], bold=True, align="left")

    headers = ["Date", "OPD Count", "IPD Advised Count", "%"]
    for col_idx, header in enumerate(headers, start=1):
        cell = sheet.cell(row=4, column=col_idx, value=header)
        style_cell(cell, fill=COLORS["header_fill"], bold=True)

    current_row = 5
    for item in summary_rows:
        sheet.cell(row=current_row, column=1, value=item["label"])
        sheet.cell(row=current_row, column=2, value=item["opd_count"])
        sheet.cell(row=current_row, column=3, value=item["ipd_advised_count"])
        pct_cell = sheet.cell(row=current_row, column=4, value=item["pct"] / 100)
        pct_cell.number_format = "0%"
        for col_idx in range(1, 5):
            style_cell(sheet.cell(row=current_row, column=col_idx))
        current_row += 1

    sheet.column_dimensions["A"].width = 18
    sheet.column_dimensions["B"].width = 14
    sheet.column_dimensions["C"].width = 18
    sheet.column_dimensions["D"].width = 10

    data_start_row = 4
    data_end_row = current_row - 1

    bar_chart = BarChart()
    bar_chart.type = "col"
    bar_chart.style = 10
    bar_chart.title = "Weekly OPD vs IPD"
    bar_chart.y_axis.title = "Count"
    bar_chart.x_axis.title = "Week"
    bar_chart.height = 9
    bar_chart.width = 20
    bar_chart.legend.position = "t"

    data = Reference(sheet, min_col=2, max_col=3, min_row=data_start_row, max_row=data_end_row)
    cats = Reference(sheet, min_col=1, min_row=data_start_row + 1, max_row=data_end_row)
    bar_chart.add_data(data, titles_from_data=True)
    bar_chart.set_categories(cats)
    bar_chart.series[0].graphicalProperties.solidFill = COLORS["bar_fill"]
    bar_chart.series[1].graphicalProperties.solidFill = COLORS["ipd_fill"]

    line_chart = LineChart()
    line_chart.y_axis.axId = 200
    line_chart.y_axis.title = "%"
    line_chart.y_axis.crosses = "max"
    line_chart.height = 9
    line_chart.width = 20
    line_chart.legend = None

    pct_data = Reference(sheet, min_col=4, max_col=4, min_row=data_start_row, max_row=data_end_row)
    line_chart.add_data(pct_data, titles_from_data=True)
    line_chart.set_categories(cats)
    line_chart.series[0].graphicalProperties.line.solidFill = COLORS["line_fill"]
    line_chart.series[0].graphicalProperties.solidFill = COLORS["line_fill"]
    line_chart.series[0].marker.symbol = "circle"
    line_chart.series[0].marker.size = 7
    line_chart.series[0].dLbls = DataLabelList()
    line_chart.series[0].dLbls.showVal = True
    line_chart.y_axis.number_format = "0%"

    bar_chart += line_chart
    sheet.add_chart(bar_chart, "F4")

    dept_sheet = workbook.create_sheet("Department Summary")
    dept_sheet.merge_cells("A1:D1")
    dept_sheet["A1"] = f"Department-wise OPD vs IPD - {center_name}"
    style_cell(dept_sheet["A1"], fill=COLORS["title_fill"], bold=True, font_color=COLORS["white"])

    dept_sheet["A2"] = f"Date Range: {start_date:%d-%m-%Y} to {end_date:%d-%m-%Y}"
    dept_sheet.merge_cells("A2:D2")
    style_cell(dept_sheet["A2"], fill=COLORS["header_fill"], bold=True, align="left")

    dept_headers = ["Department", "OPD", "IPD", "IP Advise %"]
    for col_idx, header in enumerate(dept_headers, start=1):
        cell = dept_sheet.cell(row=4, column=col_idx, value=header)
        style_cell(cell, fill=COLORS["header_fill"], bold=True)

    dept_row = 5
    for item in department_rows:
        dept_sheet.cell(row=dept_row, column=1, value=item["department"])
        dept_sheet.cell(row=dept_row, column=2, value=item["opd_count"])
        dept_sheet.cell(row=dept_row, column=3, value=item["ipd_advised_count"])
        pct_cell = dept_sheet.cell(row=dept_row, column=4, value=item["pct"] / 100)
        pct_cell.number_format = "0%"
        style_cell(dept_sheet.cell(row=dept_row, column=1), align="left")
        for col_idx in range(2, 5):
            style_cell(dept_sheet.cell(row=dept_row, column=col_idx))
        dept_row += 1

    dept_sheet.column_dimensions["A"].width = 28
    dept_sheet.column_dimensions["B"].width = 12
    dept_sheet.column_dimensions["C"].width = 12
    dept_sheet.column_dimensions["D"].width = 14

    safe_center = "".join(ch if ch.isalnum() or ch in (" ", "_", "-") else "_" for ch in center_name).strip()
    safe_center = safe_center.replace(" ", "_") or "Center"
    output_file = (
        f"Weekly_OPD_IPD_Summary_{safe_center}_{start_date:%d-%m-%Y}_to_{end_date:%d-%m-%Y}.xlsx"
    )
    if os.path.exists(output_file):
        output_file = (
            f"Weekly_OPD_IPD_Summary_{safe_center}_{start_date:%d-%m-%Y}_to_{end_date:%d-%m-%Y}_"
            f"{datetime.now():%H%M%S}.xlsx"
        )

    workbook.save(output_file)
    return output_file


def main():
    print("Weekly OPD vs IPD Summary")
    print("Date format: DD-MM-YYYY")

    start_date, end_date, center_name = ask_inputs()
    rows = fetch_prescription_rows(start_date, end_date, center_name)
    summary_rows = build_weekly_summary(rows, start_date, end_date)
    department_rows = build_department_summary(rows)

    if not rows:
        print("No opportunity records found for the selected filters.")
        return

    print_summary(summary_rows, center_name, start_date, end_date)
    print_department_summary(department_rows)
    output_file = write_excel_report(summary_rows, department_rows, center_name, start_date, end_date)
    print(f"\nExcel report saved: {output_file}")


if __name__ == "__main__":
    main()
