#!/usr/bin/env python3
"""
OPD Report Generator — Sant Parmanand Hospital
Usage:
    python opd_report.py                                          # prompts for start/end dates
    python opd_report.py --start 01-05-2026 --end 05-05-2026      # specific date range from DB
    python opd_report.py input.csv                                # from CSV file
    python opd_report.py input.csv out.xlsx --start 01-05-2026 --end 05-05-2026
"""

import sys
import csv
import argparse
import os
from datetime import date, timedelta
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Colors ────────────────────────────────────────────────────────────────────
C_HEADER = "1F4E79"
C_TOTAL  = "8B6914"
C_GEN    = "2E75B6"
C_PRIV   = "375623"
C_SUMM   = "5B3A8B"
C_GRAY   = "D9D9D9"

C_BASE_A = "E8EEF4"; C_BASE_B = "FFFFFF"
C_TOT_A  = "FFF9DB"; C_TOT_B  = "FFFDE7"
C_GEN_A  = "EBF3FB"; C_GEN_B  = "F5F9FD"
C_PRIV_A = "EDF7E8"; C_PRIV_B = "F5FBF2"
C_SUMM_A = "EDE0F7"; C_SUMM_B = "F5EEFF"

# ── Borders ───────────────────────────────────────────────────────────────────
thin   = Side(style='thin',   color='BFBFBF')
medium = Side(style='medium', color='1F4E79')
B_THIN = Border(left=thin,   right=thin,   top=thin,   bottom=thin)
B_MED  = Border(left=medium, right=medium, top=medium, bottom=medium)

def b_left_medium(cell):
    b = cell.border
    cell.border = Border(left=medium, right=b.right, top=b.top, bottom=b.bottom)

def style(cell, value=None, bg=None, bold=False, size=10, color="000000",
          halign='center', valign='center', wrap=False, fmt=None, indent=0):
    if value is not None:
        cell.value = value
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name='Arial', bold=bold, size=size, color=color)
    cell.alignment = Alignment(horizontal=halign, vertical=valign,
                                wrap_text=wrap, indent=indent)
    if fmt:
        cell.number_format = fmt
    cell.border = B_THIN


def fetch_from_db(start_date: date, end_date: date, center_code: str = 'CL') -> list:
    """Fetch OPD prescription data from sushruta-pilot DB for date range."""
    try:
        import psycopg2
    except ImportError:
        print("ERROR: psycopg2 not installed. Run: pip install psycopg2-binary")
        sys.exit(1)

    from dotenv import load_dotenv
    load_dotenv(dotenv_path=Path(__file__).parent / ".env", override=True)

    conn = psycopg2.connect(
        host=os.environ.get("DB_HOST", "34.93.65.151"),
        port=int(os.environ.get("DB_PORT", 5432)),
        dbname="sushruta-pilot",
        user=os.environ.get("DB_USER", "postgres"),
        password=os.environ.get("DB_PASSWORD", ""),
    )

    query = """
    WITH group_names AS (
        SELECT
            ev.group_pat_no,
            ev.visit_date::date AS v_date,
            MIN(ev.source_group_code) AS primary_cons_code,
            STRING_AGG(
                DISTINCT COALESCE(c.full_name, ev.doctor_name, ev.cons_code),
                ' / '
                ORDER BY COALESCE(c.full_name, ev.doctor_name, ev.cons_code)
            ) AS combined_name
        FROM external_visits ev
        LEFT JOIN consultants c ON c.employee_code = ev.cons_code
        WHERE ev.visit_date::date BETWEEN %(start_date)s AND %(end_date)s
          AND ev.center_code = %(center_code)s
          AND ev.group_pat_no IS NOT NULL
          AND ev.opd_type != 'EMERGENCY'
        GROUP BY ev.group_pat_no, ev.visit_date::date
    ),
    deduped_group AS (
        SELECT DISTINCT ON (ev.group_pat_no, ev.visit_date::date)
            gn.primary_cons_code AS cons_code,
            gn.combined_name     AS doctor_name,
            ev.opd_type,
            ev.prescription_json
        FROM external_visits ev
        JOIN group_names gn
          ON gn.group_pat_no = ev.group_pat_no
         AND gn.v_date = ev.visit_date::date
        WHERE ev.visit_date::date BETWEEN %(start_date)s AND %(end_date)s
          AND ev.center_code = %(center_code)s
          AND ev.opd_type != 'EMERGENCY'
        ORDER BY ev.group_pat_no, ev.visit_date::date, ev.created_at
    ),
    all_visits AS (
        SELECT
            ev.cons_code,
            COALESCE(c.full_name, ev.doctor_name, ev.cons_code) AS doctor_name,
            ev.opd_type,
            ev.prescription_json
        FROM external_visits ev
        LEFT JOIN consultants c ON c.employee_code = ev.cons_code
        WHERE ev.visit_date::date BETWEEN %(start_date)s AND %(end_date)s
          AND ev.center_code = %(center_code)s
          AND ev.group_pat_no IS NULL
          AND ev.opd_type != 'EMERGENCY'

        UNION ALL

        SELECT cons_code, doctor_name, opd_type, prescription_json
        FROM deduped_group
    )
    SELECT
        COALESCE(cons_code, '')          AS cons_code,
        COALESCE(doctor_name, 'Unknown') AS doctor_name,
        COUNT(*)                         AS total,
        COUNT(*) FILTER (WHERE opd_type = 'GENERAL OPD')                                    AS general_total,
        COUNT(*) FILTER (WHERE opd_type = 'GENERAL OPD' AND prescription_json IS NOT NULL)  AS general_consulted,
        COUNT(*) FILTER (WHERE opd_type = 'GENERAL OPD' AND prescription_json IS NULL)      AS general_not_seen,
        COUNT(*) FILTER (WHERE opd_type = 'PRIVATE OPD')                                    AS private_total,
        COUNT(*) FILTER (WHERE opd_type = 'PRIVATE OPD' AND prescription_json IS NOT NULL)  AS private_consulted,
        COUNT(*) FILTER (WHERE opd_type = 'PRIVATE OPD' AND prescription_json IS NULL)      AS private_not_seen
    FROM all_visits
    GROUP BY cons_code, doctor_name
    HAVING COUNT(*) > 0
    ORDER BY total DESC;
    """

    try:
        cur = conn.cursor()
        cur.execute(query, {
            "start_date": start_date,
            "end_date": end_date,
            "center_code": center_code,
        })
        rows = cur.fetchall()
        return [
            (str(r[0]), str(r[1]), int(r[2]), int(r[3]), int(r[4]),
             int(r[5]), int(r[6]), int(r[7]), int(r[8]))
            for r in rows
        ]
    finally:
        conn.close()


def load_from_csv(path: str) -> list:
    rows = []
    with open(path, newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for r in reader:
            rows.append((
                r['cons_code'].strip(),
                r['doctor_name'].strip(),
                int(r['total']),
                int(r['general_total']),
                int(r['general_consulted']),
                int(r['general_not_seen']),
                int(r['private_total']),
                int(r['private_consulted']),
                int(r['private_not_seen']),
            ))
    return rows


def generate(rows: list, output_xlsx: str, report_date: str, hospital: str):
    # Sort by consulted % desc, then total desc
    rows.sort(key=lambda x: (-((x[4]+x[7])/x[2]) if x[2] > 0 else 0, -x[2]))

    n          = len(rows)
    DATA_START = 4
    DATA_END   = DATA_START + n - 1
    TOTAL_ROW  = DATA_END + 1

    wb = openpyxl.Workbook()
    ws = wb.active
    # Sheet title cannot exceed 31 chars or contain certain chars
    safe_title = f"OPD {report_date}"[:31]
    ws.title = safe_title

    # ── Row 1: Title ──────────────────────────────────────────────────────────
    ws.merge_cells('A1:K1')
    c = ws['A1']
    style(c, f"{hospital}  |  Consultant OPD Summary  |  {report_date}",
          bg=C_HEADER, bold=True, size=12, color="FFFFFF")
    ws.row_dimensions[1].height = 28

    # ── Row 2: Group headers ──────────────────────────────────────────────────
    groups = [
        ('A2', C_HEADER, ""),   ('B2', C_HEADER, ""),
        ('C2', C_TOTAL,  "Total"),
        ('D2', C_GEN,    "General"), ('E2', C_GEN, ""), ('F2', C_GEN, ""),
        ('G2', C_PRIV,   "Private"), ('H2', C_PRIV,""), ('I2', C_PRIV,""),
        ('J2', C_SUMM,   "Summary"), ('K2', C_SUMM,""),
    ]
    for addr, bg, label in groups:
        c = ws[addr]
        style(c, label, bg=bg, bold=True, color="FFFFFF")
    ws.merge_cells('A2:B2')
    ws.merge_cells('D2:F2')
    ws.merge_cells('G2:I2')
    ws.merge_cells('J2:K2')
    ws.row_dimensions[2].height = 20

    # ── Row 3: Column headers ─────────────────────────────────────────────────
    HEADERS = [
        ("Code",             C_HEADER),
        ("Doctor Name",      C_HEADER),
        ("Total",            C_TOTAL),
        ("Total",            C_GEN),
        ("Consulted",        C_GEN),
        ("Not Seen",         C_GEN),
        ("Total",            C_PRIV),
        ("Consulted",        C_PRIV),
        ("Not Seen",         C_PRIV),
        ("Total\nConsulted", C_SUMM),
        ("Consulted %",      C_SUMM),
    ]
    for i, (label, color) in enumerate(HEADERS, 1):
        c = ws.cell(row=3, column=i)
        style(c, label, bg=color, bold=True, size=9, color="FFFFFF", wrap=True)
    ws.row_dimensions[3].height = 30

    # ── Data rows ─────────────────────────────────────────────────────────────
    for ri, row in enumerate(rows, DATA_START):
        alt = ri % 2 == 1
        ba, gb, pb, sb = (
            C_BASE_A if alt else C_BASE_B,
            C_GEN_A  if alt else C_GEN_B,
            C_PRIV_A if alt else C_PRIV_B,
            C_SUMM_A if alt else C_SUMM_B,
        )
        ta = C_TOT_A if alt else C_TOT_B

        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci)
            if ci == 1:
                style(c, val, bg=ba, size=9)
            elif ci == 2:
                style(c, val, bg=ba, size=9, halign='left', indent=1)
            elif ci == 3:
                style(c, val, bg=ta, bold=True)
            elif ci <= 6:
                style(c, val, bg=gb)
            else:
                style(c, val, bg=pb)

        total_consulted = row[4] + row[7]
        total_visits    = row[2]
        pct             = (total_consulted / total_visits) if total_visits else 0
        c = ws.cell(row=ri, column=10)
        style(c, total_consulted, bg=sb, bold=True)
        c = ws.cell(row=ri, column=11)
        style(c, pct, bg=sb, bold=True, fmt='0.0%')
        ws.row_dimensions[ri].height = 18

    # ── Totals row ────────────────────────────────────────────────────────────
    ws.cell(row=TOTAL_ROW, column=2).value = "TOTAL"
    ws.cell(row=TOTAL_ROW, column=2).font = Font(name='Arial', bold=True, size=10)
    ws.cell(row=TOTAL_ROW, column=2).alignment = Alignment(horizontal='left', vertical='center', indent=1)

    col_totals = {col: 0 for col in range(3, 10)}
    for r in rows:
        col_totals[3] += r[2]
        col_totals[4] += r[3]
        col_totals[5] += r[4]
        col_totals[6] += r[5]
        col_totals[7] += r[6]
        col_totals[8] += r[7]
        col_totals[9] += r[8]
    grand_consulted = col_totals[5] + col_totals[8]
    grand_total     = col_totals[3]
    grand_pct       = (grand_consulted / grand_total) if grand_total else 0

    for col in range(1, 12):
        c = ws.cell(row=TOTAL_ROW, column=col)
        c.fill = PatternFill("solid", fgColor=C_GRAY)
        c.border = B_MED
        if col >= 3:
            c.font = Font(name='Arial', bold=True, size=10)
            c.alignment = Alignment(horizontal='center', vertical='center')
            if col == 10:
                c.value = grand_consulted
            elif col == 11:
                c.value = grand_pct
                c.number_format = '0.0%'
            else:
                c.value = col_totals[col]
    ws.row_dimensions[TOTAL_ROW].height = 22

    # ── Section dividers ──────────────────────────────────────────────────────
    for row in range(2, TOTAL_ROW + 1):
        for col in [3, 7, 10]:
            b_left_medium(ws.cell(row=row, column=col))

    # ── Column widths & freeze ────────────────────────────────────────────────
    for i, w in enumerate([9, 30, 8, 9, 11, 9, 9, 11, 9, 13, 11], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = 'C4'
    wb.save(output_xlsx)
    print(f"Saved: {output_xlsx}  ({n} doctors)")


def parse_ddmmyyyy(s: str) -> date:
    """Parse a date string in dd-mm-yyyy format."""
    from datetime import datetime
    return datetime.strptime(s.strip(), "%d-%m-%Y").date()


def prompt_date(prompt_text: str, default: date = None) -> date:
    while True:
        default_hint = f" [default: {default.strftime('%d-%m-%Y')}]" if default else ""
        raw = input(f"{prompt_text}{default_hint}: ").strip()
        if not raw and default is not None:
            return default
        try:
            return parse_ddmmyyyy(raw)
        except ValueError:
            print("  Invalid format. Use dd-mm-yyyy (e.g. 01-05-2026)")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="OPD Report Generator")
    parser.add_argument("input",    nargs='?', default=None,
                        help="Input CSV file (optional — omit to fetch from DB)")
    parser.add_argument("output",   nargs='?', default=None,
                        help="Output XLSX (default: auto-named)")
    parser.add_argument("--start",  default=None,
                        help="Start date in dd-mm-yyyy format (e.g. 01-05-2026)")
    parser.add_argument("--end",    default=None,
                        help="End date in dd-mm-yyyy format (e.g. 05-05-2026)")
    parser.add_argument("--hospital", default=None,
                        help="Hospital name for title (default: derived from center)")
    parser.add_argument("--center",  default=None,
                        help="Center code: CL or SPH")
    args = parser.parse_args()

    CENTER_HOSPITAL = {
        "CL":  "Sant Parmanand Hospital – Civil Lines",
        "SPH": "Sant Parmanand Hospital",
    }

    # Resolve start & end dates
    yesterday = date.today() - timedelta(days=1)

    if args.start:
        try:
            start_date = parse_ddmmyyyy(args.start)
        except ValueError:
            print(f"  Invalid --start format. Use dd-mm-yyyy (e.g. 01-05-2026)")
            sys.exit(1)
    elif args.input:
        start_date = yesterday
    else:
        start_date = prompt_date("Enter START date (dd-mm-yyyy)", default=yesterday)

    if args.end:
        try:
            end_date = parse_ddmmyyyy(args.end)
        except ValueError:
            print(f"  Invalid --end format. Use dd-mm-yyyy (e.g. 05-05-2026)")
            sys.exit(1)
    elif args.input:
        end_date = start_date
    else:
        end_date = prompt_date("Enter END date (dd-mm-yyyy)", default=start_date)

    if end_date < start_date:
        print(f"  ERROR: End date ({end_date.strftime('%d-%m-%Y')}) is before start date ({start_date.strftime('%d-%m-%Y')}).")
        sys.exit(1)

    # Resolve center
    if args.center:
        center_code = args.center.strip().upper()
    elif args.input:
        center_code = "CL"
    else:
        while True:
            raw = input("Enter center code (CL / SPH) [default: CL]: ").strip().upper()
            if not raw:
                center_code = "CL"
                break
            if raw in CENTER_HOSPITAL:
                center_code = raw
                break
            print("  Invalid. Enter CL or SPH.")

    if args.hospital is None:
        args.hospital = CENTER_HOSPITAL.get(center_code, center_code)

    # Build label & filename slug in dd-mm-yyyy
    start_label = start_date.strftime("%d-%m-%Y")
    end_label   = end_date.strftime("%d-%m-%Y")
    if start_date == end_date:
        report_date_label = start_label
        date_slug         = start_label
    else:
        report_date_label = f"{start_label} to {end_label}"
        date_slug         = f"{start_label}_to_{end_label}"

    # Default output name
    if args.output is None:
        args.output = f"OPD_Report_{center_code}_{date_slug}.xlsx"

    # Load data
    if args.input:
        rows = load_from_csv(args.input)
    else:
        print(f"Fetching data for {report_date_label} ({center_code}) from DB...")
        rows = fetch_from_db(start_date, end_date, center_code)
        print(f"Fetched {len(rows)} doctors.")

    generate(rows, args.output, report_date_label, args.hospital)
