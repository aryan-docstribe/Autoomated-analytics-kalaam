#!/usr/bin/env python3
"""
Patient Lookup — Parmanand DB

Reads a list of patient_ids (UUIDs) from a text file and exports an Excel
report with TWO sheets:

  Sheet 1 "Patients" — one row per input line (duplicates kept):
      Patient ID, Client UHID, Internal UHID, Name, Phone, Doctor Name, Department
  Sheet 2 "Doctor Counts" — unique doctors with appointment count (sorted desc)

Usage:
    python patient_lookup.py                          # uses patient_id.txt
    python patient_lookup.py patient_id.txt
    python patient_lookup.py patient_id.txt --out patient_report.xlsx
"""

import os
import sys
import argparse
import re
from pathlib import Path
from collections import Counter

import psycopg2
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv


UUID_RE = re.compile(
    r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b"
)


def normalize_doctor(name: str) -> str:
    """Collapse case/punctuation/prefix variants so the same doctor merges.

    Examples that should map to the same key:
        'DR. SHEKHAR SRIVASTAV', 'Dr. Shekhar Srivastav', 'Dr SHEKHAR SRIVASTAV',
        'SHEKHAR SRIVASTAV', 'Dr. SHEKHAR SRIVASTAVA' (last 'A' kept — different spelling)
    """
    if not name:
        return ""
    s = name.upper()
    # Remove dots and commas
    s = s.replace(".", " ").replace(",", " ")
    # Strip leading "DR" / "DOCTOR" prefixes (with or without trailing space)
    s = re.sub(r"^\s*(DR|DOCTOR)\b\s*", "", s)
    # Collapse whitespace
    s = re.sub(r"\s+", " ", s).strip()
    return s


def read_patient_ids(path: str):
    """Return list of patient_ids in original order (duplicates included)."""
    raw = Path(path).read_text(encoding="utf-8")
    return [m.lower() for m in UUID_RE.findall(raw)]


def fetch(unique_ids: list) -> dict:
    """Returns {patient_id: row_dict} keyed by patient_id (lowercase)."""
    load_dotenv(dotenv_path=Path(__file__).parent / ".env", override=True)
    conn = psycopg2.connect(
        host=os.environ["DB_HOST"],
        port=int(os.environ["DB_PORT"]),
        dbname="parmanand",
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
    )

    query = """
    WITH input_ids AS (
        SELECT UNNEST(%(ids)s::uuid[]) AS patient_id
    ),
    matched AS (
        SELECT p.id              AS patient_id,
               p.client_uhid     AS client_uhid,
               p.uhid            AS internal_uhid,
               p.name            AS name,
               p.phone           AS phone,
               p.secondary_phone AS secondary_phone
        FROM input_ids i
        JOIN public.patients p ON p.id = i.patient_id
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
    SELECT m.patient_id::text                        AS patient_id,
           m.client_uhid                             AS client_uhid,
           m.internal_uhid                           AS internal_uhid,
           m.name                                    AS name,
           COALESCE(m.phone, m.secondary_phone)      AS phone,
           COALESCE(lv.doctor_name, d_appt.name)     AS doctor_name,
           COALESCE(lv.department, dep_appt.name)    AS department
    FROM matched m
    LEFT JOIN last_visit lv          ON lv.patient_id = m.patient_id
    LEFT JOIN last_appt   la          ON la.patient_id = m.patient_id
    LEFT JOIN public.doctors d_appt   ON d_appt.id    = la.doctor_id
    LEFT JOIN public.departments dep_appt ON dep_appt.id = d_appt.department_id;
    """

    try:
        cur = conn.cursor()
        cur.execute(query, {"ids": unique_ids})
        cols = [d[0] for d in cur.description]
        out = {}
        for r in cur.fetchall():
            d = dict(zip(cols, r))
            out[str(d["patient_id"]).lower()] = d
        return out
    finally:
        conn.close()


def style_header(cell):
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="BFBFBF")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def write_excel(all_ids: list, by_id: dict, out_path: str):
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", indent=1)
    body   = Font(name="Arial", size=10)

    wb = openpyxl.Workbook()

    # ── Sheet 1: Patients (one row per input line, duplicates kept) ───────────
    ws = wb.active
    ws.title = "Patients"

    HEADERS = ["#", "Patient ID", "Client UHID", "Internal UHID",
               "Name", "Phone", "Doctor Name", "Department"]
    for i, h in enumerate(HEADERS, 1):
        c = ws.cell(row=1, column=i, value=h)
        style_header(c)
    ws.row_dimensions[1].height = 26

    not_found = []
    doctor_counter = Counter()           # normalized_key -> count
    doctor_variant_counter = {}          # normalized_key -> Counter(raw_name -> n)

    for ri, pid in enumerate(all_ids, 2):
        rec = by_id.get(pid)
        if rec is None:
            not_found.append(pid)
            row_vals = [ri - 1, pid, "", "", "(NOT FOUND)", "", "", ""]
        else:
            doc_raw = (rec.get("doctor_name") or "").strip() or "(Unknown)"
            doc_key = normalize_doctor(doc_raw) or "(UNKNOWN)"
            doctor_counter[doc_key] += 1
            doctor_variant_counter.setdefault(doc_key, Counter())[doc_raw] += 1
            row_vals = [
                ri - 1,
                rec.get("patient_id", ""),
                rec.get("client_uhid") or "",
                rec.get("internal_uhid") or "",
                rec.get("name") or "",
                rec.get("phone") or "",
                rec.get("doctor_name") or "",
                rec.get("department") or "",
            ]
        for ci, val in enumerate(row_vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = border
            c.alignment = left if ci in (5, 7, 8) else center
            c.font = body
        ws.row_dimensions[ri].height = 18

    widths = [6, 38, 16, 14, 28, 16, 28, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    # ── Sheet 2: Doctor Counts (unique doctors, desc by count) ────────────────
    ws2 = wb.create_sheet("Doctor Counts")
    DC_HEADERS = ["#", "Doctor Name", "Appointment Count"]
    for i, h in enumerate(DC_HEADERS, 1):
        style_header(ws2.cell(row=1, column=i, value=h))
    ws2.row_dimensions[1].height = 26

    # For each normalized key, pick the most common raw spelling as the display name
    sorted_docs = sorted(doctor_counter.items(), key=lambda x: (-x[1], x[0]))
    total = 0
    for ri, (doc_key, cnt) in enumerate(sorted_docs, 2):
        total += cnt
        display = doctor_variant_counter[doc_key].most_common(1)[0][0]
        for ci, val in enumerate([ri - 1, display, cnt], 1):
            c = ws2.cell(row=ri, column=ci, value=val)
            c.border = border
            c.alignment = left if ci == 2 else center
            c.font = body
        ws2.row_dimensions[ri].height = 18

    # Totals row
    tr = len(sorted_docs) + 2
    for ci, val in enumerate(["", "TOTAL", total], 1):
        c = ws2.cell(row=tr, column=ci, value=val)
        c.border = border
        c.font = Font(name="Arial", bold=True, size=10)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
        c.alignment = left if ci == 2 else center

    ws2.column_dimensions["A"].width = 6
    ws2.column_dimensions["B"].width = 36
    ws2.column_dimensions["C"].width = 20
    ws2.freeze_panes = "A2"

    # ── Sheet 3: Not Found (only if any) ──────────────────────────────────────
    if not_found:
        ws3 = wb.create_sheet("Not Found")
        style_header(ws3.cell(row=1, column=1, value="Patient ID (not in DB)"))
        ws3.column_dimensions["A"].width = 40
        for ri, pid in enumerate(not_found, 2):
            c = ws3.cell(row=ri, column=1, value=pid)
            c.border = border
            c.alignment = center
            c.font = body

    wb.save(out_path)
    print(f"Saved: {out_path}")
    print(f"  Total rows in input  : {len(all_ids)}")
    print(f"  Rows in Patients tab : {len(all_ids)}  (duplicates kept)")
    print(f"  Unique doctors       : {len(sorted_docs)}")
    print(f"  Not found            : {len(not_found)}")


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("input", nargs="?", default="patient_id.txt",
                   help="Text file with patient_ids (UUIDs). Default: patient_id.txt")
    p.add_argument("--out", default="patient_report.xlsx", help="Output xlsx path")
    args = p.parse_args()

    if not Path(args.input).exists():
        print(f"ERROR: Input file not found: {args.input}")
        print("Usage: python patient_lookup.py [input.txt] [--out output.xlsx]")
        sys.exit(1)

    all_ids = read_patient_ids(args.input)
    unique_ids = list(dict.fromkeys(all_ids))
    print(f"Read {len(all_ids)} UUIDs ({len(unique_ids)} unique) from {args.input}")
    if not all_ids:
        print("ERROR: No valid UUIDs found in input file.")
        sys.exit(1)

    by_id = fetch(unique_ids)
    write_excel(all_ids, by_id, args.out)
