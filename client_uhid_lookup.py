#!/usr/bin/env python3
"""
Client UHID Lookup — Parmanand DB

Reads a list of client_uhids (one per line, or comma/space separated) and
exports an Excel report with: client_uhid, patient_id, name, phone,
doctor_name, department.

Usage:
    python client_uhid_lookup.py uhids.txt
    python client_uhid_lookup.py uhids.txt --out report.xlsx
"""

import os
import sys
import argparse
import re
from pathlib import Path

import psycopg2
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv


def read_uhids(path: str) -> list:
    raw = Path(path).read_text(encoding="utf-8")
    tokens = re.split(r"[\s,;]+", raw)
    seen, out = set(), []
    for t in tokens:
        t = t.strip()
        if t and t not in seen:
            seen.add(t)
            out.append(t)
    return out


def fetch(uhids: list) -> list:
    load_dotenv(dotenv_path=Path(__file__).parent / ".env", override=True)
    conn = psycopg2.connect(
        host=os.environ["DB_HOST"],
        port=int(os.environ["DB_PORT"]),
        dbname="parmanand",
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
    )

    # For each patient, pick the MOST RECENT visit's doctor/department.
    # Fall back to most recent appointment if no visit exists.
    query = """
    WITH input_uhids AS (
        SELECT UNNEST(%(uhids)s::text[]) AS client_uhid
    ),
    matched AS (
        SELECT p.id              AS patient_id,
               p.client_uhid     AS client_uhid,
               p.uhid            AS internal_uhid,
               p.name            AS name,
               p.phone           AS phone,
               p.secondary_phone AS secondary_phone
        FROM input_uhids i
        JOIN public.patients p ON p.client_uhid = i.client_uhid
    ),
    last_visit AS (
        SELECT DISTINCT ON (pv.patient_id)
               pv.patient_id,
               pv.doctor_id,
               pv.doctor_name,
               pv.department,
               pv.visit_date
        FROM public.patient_visits pv
        WHERE pv.patient_id IN (SELECT patient_id FROM matched)
        ORDER BY pv.patient_id, pv.visit_date DESC NULLS LAST
    ),
    last_appt AS (
        SELECT DISTINCT ON (a.patient_id)
               a.patient_id,
               a.doctor_id,
               a.appointment_date
        FROM public.appointments a
        WHERE a.patient_id IN (SELECT patient_id FROM matched)
        ORDER BY a.patient_id, a.appointment_date DESC NULLS LAST
    )
    SELECT m.client_uhid,
           m.internal_uhid,
           m.patient_id::text,
           m.name,
           COALESCE(m.phone, m.secondary_phone) AS phone,
           COALESCE(lv.doctor_name, d_appt.name)            AS doctor_name,
           COALESCE(lv.department, dep_appt.name)           AS department
    FROM matched m
    LEFT JOIN last_visit lv ON lv.patient_id = m.patient_id
    LEFT JOIN public.doctors d_lv     ON d_lv.id     = lv.doctor_id
    LEFT JOIN last_appt la             ON la.patient_id = m.patient_id
    LEFT JOIN public.doctors d_appt    ON d_appt.id   = la.doctor_id
    LEFT JOIN public.departments dep_appt ON dep_appt.id = d_appt.department_id
    ORDER BY m.client_uhid;
    """

    try:
        cur = conn.cursor()
        cur.execute(query, {"uhids": uhids})
        rows = cur.fetchall()
        return rows
    finally:
        conn.close()


def write_excel(rows: list, requested: list, out_path: str):
    found_uhids = {r[0] for r in rows}
    missing = [u for u in requested if u not in found_uhids]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Client UHID Lookup"

    HEADERS = ["Client UHID", "Internal UHID", "Patient ID", "Name", "Phone",
               "Doctor Name", "Department"]

    header_font  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill  = PatternFill("solid", fgColor="1F4E79")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", indent=1)

    for i, h in enumerate(HEADERS, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border
    ws.row_dimensions[1].height = 26

    for ri, row in enumerate(rows, 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val if val is not None else "")
            c.border = border
            c.alignment = left if ci in (4, 6, 7) else center
            c.font = Font(name="Arial", size=10)
        ws.row_dimensions[ri].height = 18

    widths = [16, 14, 38, 28, 16, 28, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    if missing:
        ws2 = wb.create_sheet("Not Found")
        ws2.cell(row=1, column=1, value="Client UHID (not in DB)").font = header_font
        ws2.cell(row=1, column=1).fill = header_fill
        ws2.cell(row=1, column=1).alignment = center
        ws2.cell(row=1, column=1).border = border
        ws2.column_dimensions["A"].width = 22
        for ri, u in enumerate(missing, 2):
            c = ws2.cell(row=ri, column=1, value=u)
            c.border = border
            c.alignment = center
            c.font = Font(name="Arial", size=10)

    wb.save(out_path)
    print(f"Saved: {out_path}")
    print(f"  Matched: {len(rows)}  |  Not found: {len(missing)}  |  Total requested: {len(requested)}")
    if missing:
        print("  First few not found:", missing[:10])


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("input", help="Text file with client_uhids (one per line, or comma/space separated)")
    p.add_argument("--out", default="client_uhid_lookup.xlsx", help="Output xlsx path")
    args = p.parse_args()

    uhids = read_uhids(args.input)
    print(f"Read {len(uhids)} unique UHIDs from {args.input}")
    rows = fetch(uhids)
    write_excel(rows, uhids, args.out)
