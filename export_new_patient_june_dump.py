"""
Export OPD NEW bucket patients for requested June 2026 visit windows.

Patient-level NEW bucket in this DB is:
  workflow_status = 'new'
  workflow_sub_status = ''
  workflow_secondary_status = 'new'
  workflow_secondary_sub_status = ''

The workbook contains two sheets:
  - 01-10 Jun 2026
  - 08-10 Jun 2026
"""

import os
from datetime import date, datetime

import psycopg2
import psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

load_dotenv()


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
),
latest_follow_up AS (
    SELECT DISTINCT ON (va.patient_id)
        va.patient_id,
        va.follow_up_date
    FROM visits_actions va
    WHERE va.action_type = 'follow_up'
    ORDER BY va.patient_id, va.follow_up_date DESC NULLS LAST, va.created_at DESC
)
SELECT
    COALESCE(p.client_uhid, p.uhid) AS patient_id,
    p.name                          AS patient_name,
    COALESCE(lv.department, p.last_visit ->> 'department') AS department,
    COALESCE(lv.doctor_name, p.last_visit ->> 'doctor_name') AS doctor_name,
    p.phone                         AS phone,
    p.age                           AS age,
    p.gender                        AS gender,
    lv.visit_date                   AS last_visit_date,
    COALESCE(lfu.follow_up_date, p.follow_up_date) AS follow_up_date
FROM patients p
JOIN last_visit lv ON lv.patient_id = p.id
LEFT JOIN latest_follow_up lfu ON lfu.patient_id = p.id
WHERE p.workflow_type = 'opd'
  AND p.workflow_status = 'new'
  AND COALESCE(p.workflow_sub_status, '') = ''
  AND p.workflow_secondary_status = 'new'
  AND COALESCE(p.workflow_secondary_sub_status, '') = ''
  AND lv.visit_date >= %(start_date)s
  AND lv.visit_date < %(end_exclusive)s
ORDER BY lv.visit_date ASC, p.name ASC;
"""


COLUMNS = [
    ("Patient ID", 18, "center"),
    ("Name", 28, "left"),
    ("Department", 24, "left"),
    ("Doctor Name", 28, "left"),
    ("Phone", 16, "center"),
    ("Age", 8, "center"),
    ("Gender", 10, "center"),
    ("Last Visit Date", 16, "center"),
    ("Follow Up Date", 16, "center"),
]

HEADER = "1F4E79"
SUBHEADER = "EAF2FB"
ALT_A = "F7FBFF"
ALT_B = "FFFFFF"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def get_conn():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT", 5432)),
        database=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


def strip_tz(value):
    if isinstance(value, datetime) and value.tzinfo is not None:
        return value.replace(tzinfo=None)
    return value


def style_cell(cell, value=None, bg=None, bold=False, color="000000", halign="center", fmt=None):
    if value is not None:
        cell.value = value
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=True)
    cell.border = BORDER
    if fmt:
        cell.number_format = fmt


def fetch_rows(conn, start_date, end_exclusive):
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(SQL, {"start_date": start_date, "end_exclusive": end_exclusive})
        return cur.fetchall()


def add_sheet(wb, title, rows, start_date, end_date):
    ws = wb.create_sheet(title)
    ncols = len(COLUMNS)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    style_cell(
        ws["A1"],
        f"OPD NEW Patients | Last Visit {start_date:%d %b %Y} to {end_date:%d %b %Y}",
        bg=HEADER,
        bold=True,
        color="FFFFFF",
    )
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    style_cell(
        ws["A2"],
        f"Total Patients: {len(rows)} | Generated: {datetime.now():%d %b %Y %H:%M}",
        bg=SUBHEADER,
        color="595959",
    )

    for col_idx, (label, width, _) in enumerate(COLUMNS, 1):
        style_cell(ws.cell(row=3, column=col_idx), label, bg=HEADER, bold=True, color="FFFFFF")
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[3].height = 28

    for row_idx, record in enumerate(rows, 4):
        bg = ALT_A if row_idx % 2 == 0 else ALT_B
        values = [
            record["patient_id"],
            record["patient_name"],
            record["department"],
            record["doctor_name"],
            record["phone"],
            record["age"],
            record["gender"],
            strip_tz(record["last_visit_date"]),
            strip_tz(record["follow_up_date"]),
        ]
        for col_idx, (value, (_, _, halign)) in enumerate(zip(values, COLUMNS), 1):
            fmt = "DD-MMM-YYYY" if isinstance(value, (date, datetime)) else None
            style_cell(
                ws.cell(row=row_idx, column=col_idx),
                "" if value is None else value,
                bg=bg,
                halign=halign,
                fmt=fmt,
            )
        ws.row_dimensions[row_idx].height = 18

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncols)}{max(3, len(rows) + 3)}"


def main():
    windows = [
        ("01-10 Jun 2026", date(2026, 6, 1), date(2026, 6, 11), date(2026, 6, 10)),
        ("08-10 Jun 2026", date(2026, 6, 8), date(2026, 6, 11), date(2026, 6, 10)),
    ]

    conn = get_conn()
    try:
        datasets = [
            (title, start, display_end, fetch_rows(conn, start, end_exclusive))
            for title, start, end_exclusive, display_end in windows
        ]
    finally:
        conn.close()

    wb = Workbook()
    wb.remove(wb.active)
    for title, start, display_end, rows in datasets:
        add_sheet(wb, title, rows, start, display_end)

    output = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        f"NEW_OPD_Patients_June_Dump_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
    )
    wb.save(output)

    for title, _, _, rows in datasets:
        print(f"{title}: {len(rows)} patients")
    print(f"Saved: {output}")


if __name__ == "__main__":
    main()
