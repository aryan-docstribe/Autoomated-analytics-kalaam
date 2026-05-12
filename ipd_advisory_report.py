"""
IPD Advisory Report
-------------------
Fetches doctor-department wise OPD vs IPD advisory data for a given date
and exports to Excel + PNG report.

Usage:
    python ipd_advisory_report.py              # uses today's date (UTC)
    python ipd_advisory_report.py 2026-04-20   # specific date
"""

import argparse
import os
import re
import sys
from datetime import date, datetime

import psycopg2
import psycopg2.extras
from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Border, Font, GradientFill, PatternFill, Side
)
from openpyxl.utils import get_column_letter
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import numpy as np

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

DB_CONFIG = dict(
    host="34.93.65.151",
    port=5432,
    dbname="continental-pilot",
    user="postgres",
    password=")IKS]x2fkTk7Uj6i",
)

# Departments treated as medical-clearance depts — deprioritised when
# assigning IPD credit to a patient advised across multiple departments.
# Change this list as needed.
CLEARANCE_DEPARTMENTS = ["CARDIOLOGY", "NEUROLOGY"]

PRESCRIPTION_SOURCES = ("csv_import", "excel_import")

# ---------------------------------------------------------------------------
# Name normalisation
# ---------------------------------------------------------------------------

def _norm_key(name: str) -> str:
    """Deduplication key: lowercase, strip all non-alphanumeric chars."""
    return re.sub(r"[^a-z0-9]", "", name.lower())


def _canonical_name(names: list[str]) -> str:
    """
    Pick the canonical display name from a list of raw variants.
    Strategy: collapse internal whitespace, then title-case.
    Prefer the shortest cleaned variant as the base (fewest extra spaces/dots).
    """
    cleaned = [re.sub(r"\s+", " ", n).strip() for n in names]
    # pick the one closest to title-case (fewest ALL-CAPS characters)
    base = min(cleaned, key=lambda n: sum(1 for c in n if c.isupper()))
    # title-case it, but keep "Dr." prefix intact
    words = base.split()
    result = []
    for w in words:
        # keep abbreviations like "G", "K", "KL", "MK" as-is after title-case
        result.append(w.capitalize() if len(w) > 1 else w.upper())
    return " ".join(result)


def _norm_dept(dept: str) -> str:
    """Normalise department: strip, collapse spaces, upper-case."""
    return re.sub(r"\s+", " ", dept).strip().upper()


def normalise_rows(rows):
    """
    Given raw DB rows (dicts with doctor_name / department),
    return new list of dicts with normalised doctor_name and department.
    Also builds a canonical name map so all variants resolve to one name.
    """
    # Pass 1: collect all raw names per (norm_dept, norm_doctor_key)
    from collections import defaultdict
    name_variants: dict = defaultdict(list)
    for r in rows:
        dept = _norm_dept(r["department"] or "UNKNOWN")
        doc  = (r["doctor_name"] or "UNKNOWN").strip()
        key  = (dept, _norm_key(doc))
        if doc not in name_variants[key]:
            name_variants[key].append(doc)

    # Pass 2: build canonical lookup
    canonical: dict = {key: _canonical_name(variants) for key, variants in name_variants.items()}

    # Pass 3: rewrite rows
    out = []
    for r in rows:
        dept = _norm_dept(r["department"] or "UNKNOWN")
        doc  = (r["doctor_name"] or "UNKNOWN").strip()
        key  = (dept, _norm_key(doc))
        new_r = dict(r)
        new_r["department"]  = dept
        new_r["doctor_name"] = canonical[key]
        out.append(new_r)
    return out


# ---------------------------------------------------------------------------
# DB helpers
# ---------------------------------------------------------------------------

def get_connection():
    return psycopg2.connect(**DB_CONFIG)


def fetch_visits(conn, run_date: date):
    """All qualifying visits (csv/excel prescription) for run_date."""
    sql = """
        SELECT
            pv.id          AS visit_id,
            pv.patient_id,
            pv.doctor_name,
            pv.department,
            pv.visit_date
        FROM patient_visits pv
        JOIN prescriptions p ON pv.prescription_id = p.id
        WHERE DATE(pv.visit_date) = %(run_date)s
          AND p.extraction_method IN %(sources)s
    """
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(sql, {"run_date": run_date, "sources": PRESCRIPTION_SOURCES})
        return cur.fetchall()


def fetch_ipd_actions(conn, run_date: date):
    """
    All IPD-qualifying actions for qualifying visits on run_date.
    A visit qualifies as IPD if it has a visits_action with
    task_type_code = 'ip_admission'  OR  workflow_type = 'ipd'.
    Returns one row per (patient_id, department, visit_date) combination.
    """
    sql = """
        SELECT DISTINCT
            va.patient_id,
            pv.department,
            pv.visit_date
        FROM visits_actions va
        JOIN patient_visits pv  ON va.visit_id  = pv.id
        JOIN prescriptions  p   ON pv.prescription_id = p.id
        LEFT JOIN task_types tt ON va.task_type_id = tt.id
        WHERE DATE(pv.visit_date) = %(run_date)s
          AND p.extraction_method IN %(sources)s
          AND (
                tt.task_type_code = 'ip_admission'
                OR va.workflow_type = 'ipd'
              )
    """
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(sql, {"run_date": run_date, "sources": PRESCRIPTION_SOURCES})
        return cur.fetchall()


# ---------------------------------------------------------------------------
# IPD assignment logic
# ---------------------------------------------------------------------------

def assign_ipd_departments(ipd_rows):
    """
    Returns a dict: patient_id -> assigned_department

    Priority rules:
    1. If a patient has IPD actions in departments OUTSIDE CLEARANCE_DEPARTMENTS,
       pick the earliest such visit's department.
    2. Otherwise (patient only has clearance-dept IPD actions), pick the
       earliest clearance-dept visit's department.
    """
    from collections import defaultdict

    # patient_id -> list of (visit_date, department)
    patient_depts: dict = defaultdict(list)
    for row in ipd_rows:
        patient_depts[str(row["patient_id"])].append(
            (row["visit_date"], row["department"])
        )

    clearance_upper = {_norm_dept(d) for d in CLEARANCE_DEPARTMENTS}
    assigned = {}

    for patient_id, entries in patient_depts.items():
        entries.sort(key=lambda x: x[0])

        non_clearance = [
            (vd, dept) for vd, dept in entries
            if _norm_dept(dept or "") not in clearance_upper
        ]

        if non_clearance:
            assigned[patient_id] = non_clearance[0][1]
        else:
            assigned[patient_id] = entries[0][1]

    return assigned


# ---------------------------------------------------------------------------
# Aggregation
# ---------------------------------------------------------------------------

def build_report(visits, ipd_assignment: dict):
    """
    Returns:
        dept_rows   — dict: department -> {doctor -> {opd, ipd, patients}}
        total       — dict with global totals
    """
    from collections import defaultdict

    dept_rows = defaultdict(lambda: defaultdict(lambda: {"opd": 0, "ipd": 0, "patients": set()}))
    all_patients = set()
    all_ipd_patients = set()

    for v in visits:
        dept = v["department"] or "UNKNOWN"
        doctor = v["doctor_name"] or "UNKNOWN"
        patient_id = str(v["patient_id"])

        dept_rows[dept][doctor]["opd"] += 1
        dept_rows[dept][doctor]["patients"].add(patient_id)
        all_patients.add(patient_id)

    # Assign IPD counts to the correct department
    dept_ipd_patients = defaultdict(set)  # dept -> set of patient_ids
    for patient_id, dept in ipd_assignment.items():
        dept = dept or "UNKNOWN"
        dept_ipd_patients[dept].add(patient_id)
        all_ipd_patients.add(patient_id)

    # Distribute IPD patients down to doctor level within the assigned dept.
    # A patient is credited to every doctor they visited in the assigned dept
    # (but counted once per doctor row).
    visit_map = defaultdict(lambda: defaultdict(set))  # dept -> patient -> set of doctors
    for v in visits:
        dept = v["department"] or "UNKNOWN"
        doctor = v["doctor_name"] or "UNKNOWN"
        visit_map[dept][str(v["patient_id"])].add(doctor)

    for dept, patients in dept_ipd_patients.items():
        for patient_id in patients:
            for doctor in visit_map[dept].get(patient_id, set()):
                dept_rows[dept][doctor]["ipd"] += 1

    total_opd = sum(
        dept_rows[d][doc]["opd"]
        for d in dept_rows for doc in dept_rows[d]
    )
    total = {
        "opd": total_opd,
        "unique_opd": len(all_patients),
        "ipd": len(all_ipd_patients),
    }

    return dict(dept_rows), total


def ipd_pct(ipd, opd):
    if opd == 0:
        return 0.0
    return round(ipd / opd * 100, 1)


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

HEADER_COLOR   = "1F4E79"   # dark blue
DEPT_COLOR     = "2E75B6"   # medium blue
SUBHDR_COLOR   = "D6E4F0"   # light blue
TOTAL_COLOR    = "1F4E79"   # same as header
ALT_ROW_COLOR  = "EAF2FB"   # very light blue
WHITE          = "FFFFFF"
ACCENT_GREEN   = "70AD47"
ACCENT_ORANGE  = "ED7D31"


def _border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)


def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def write_excel(dept_rows, total, run_date: date, filepath: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "IPD Advisory Report"

    # Column widths
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 18

    col_headers = ["Doctor / Department", "Total OPD", "Total IPD Advised", "IP Advised %"]

    # ---- Title ----
    ws.merge_cells("A1:D1")
    title_cell = ws["A1"]
    title_cell.value = f"IPD Advisory Report — {run_date.strftime('%d %B %Y')}"
    title_cell.font = Font(name="Calibri", bold=True, size=16, color=WHITE)
    title_cell.fill = _fill(HEADER_COLOR)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # ---- Sub-header: sources ----
    ws.merge_cells("A2:D2")
    sub = ws["A2"]
    sub.value = f"Source: CSV Import & Excel Import   |   Clearance Depts (excluded from primary IPD credit): {', '.join(CLEARANCE_DEPARTMENTS)}"
    sub.font = Font(name="Calibri", italic=True, size=9, color="595959")
    sub.fill = _fill("F2F7FC")
    sub.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # ---- Column headers ----
    row = 3
    for col, h in enumerate(col_headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = Font(name="Calibri", bold=True, size=11, color=WHITE)
        c.fill = _fill(DEPT_COLOR)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _border()
    ws.row_dimensions[row].height = 30

    row += 1
    for dept in sorted(dept_rows.keys()):
        doctors = dept_rows[dept]

        # Dept OPD / IPD totals
        dept_opd = sum(d["opd"] for d in doctors.values())
        dept_unique_opd = len(set().union(*[d["patients"] for d in doctors.values()]))
        dept_ipd = sum(d["ipd"] for d in doctors.values())

        # ---- Department header row ----
        dept_label = f"  {dept}"
        for col in range(1, 5):
            c = ws.cell(row=row, column=col)
            c.fill = _fill(DEPT_COLOR)
            c.font = Font(name="Calibri", bold=True, size=11, color=WHITE)
            c.border = _border()
            c.alignment = Alignment(horizontal="center" if col > 1 else "left",
                                    vertical="center", indent=1 if col == 1 else 0)
        ws.cell(row=row, column=1).value = dept_label
        ws.cell(row=row, column=2).value = f"{dept_opd}  (Unique:{dept_unique_opd})"
        ws.cell(row=row, column=3).value = dept_ipd
        ws.cell(row=row, column=4).value = f"{ipd_pct(dept_ipd, dept_opd)}%"
        ws.row_dimensions[row].height = 22
        row += 1

        # ---- Doctor rows ----
        for i, (doctor, stats) in enumerate(sorted(doctors.items())):
            bg = ALT_ROW_COLOR if i % 2 == 0 else WHITE
            pct = ipd_pct(stats["ipd"], stats["opd"])

            for col in range(1, 5):
                c = ws.cell(row=row, column=col)
                c.fill = _fill(bg)
                c.font = Font(name="Calibri", size=10)
                c.border = _border("thin")
                c.alignment = Alignment(horizontal="center" if col > 1 else "left",
                                        vertical="center", indent=2 if col == 1 else 0)

            ws.cell(row=row, column=1).value = f"    {doctor}"
            ws.cell(row=row, column=2).value = stats["opd"]
            ws.cell(row=row, column=3).value = stats["ipd"]

            pct_cell = ws.cell(row=row, column=4, value=f"{pct}%")
            if pct >= 20:
                pct_cell.font = Font(name="Calibri", size=10, bold=True, color=ACCENT_GREEN)
            elif pct >= 10:
                pct_cell.font = Font(name="Calibri", size=10, color=ACCENT_ORANGE)

            ws.row_dimensions[row].height = 18
            row += 1

    # ---- Total row ----
    total_pct = ipd_pct(total["ipd"], total["unique_opd"])
    total_values = [
        "  TOTAL",
        f"{total['opd']}  (Unique:{total['unique_opd']})",
        total["ipd"],
        f"{total_pct}%",
    ]
    for col, val in enumerate(total_values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.font = Font(name="Calibri", bold=True, size=11, color=WHITE)
        c.fill = _fill(TOTAL_COLOR)
        c.alignment = Alignment(horizontal="center" if col > 1 else "left",
                                vertical="center", indent=1 if col == 1 else 0)
        c.border = _border("medium")
    ws.row_dimensions[row].height = 26

    # Freeze panes below headers
    ws.freeze_panes = "A4"

    wb.save(filepath)
    print(f"Excel saved: {filepath}")


# ---------------------------------------------------------------------------
# PNG report
# ---------------------------------------------------------------------------

PNG_FONT       = "Segoe UI"
PNG_DARK_BLUE  = "#1A3A5C"
PNG_MED_BLUE   = "#2563A8"
PNG_ALT_ROW    = "#F0F6FF"
PNG_WHITE      = "#FFFFFF"
PNG_GREEN_FG   = "#1E6B2E"
PNG_GREEN_BG   = "#D6F0DC"
PNG_ORANGE_FG  = "#8B4000"
PNG_ORANGE_BG  = "#FDE8D8"
PNG_BORDER_CLR = "#C8D8E8"
PNG_BG_PAGE    = "#F4F7FB"

# Row heights in inches at the figure's DPI
DOC_ROW_H   = 0.30   # doctor rows
DEPT_ROW_H  = 0.34   # department header rows
GAP_H       = 0.10   # gap between departments
HEADER_H    = 0.38   # column header row
TITLE_H     = 0.60   # title block
TOTAL_H     = 0.36
MARGIN_V    = 0.20   # top/bottom margin
FIG_W       = 14.0   # inches


def write_png(dept_rows, total, run_date: date, filepath: str):

    # ---- Build logical row list ----
    # Each entry: (kind, c1, c2, c3, c4)
    sections = []
    for dept in sorted(dept_rows.keys()):
        doctors  = dept_rows[dept]
        d_opd    = sum(d["opd"] for d in doctors.values())
        d_uniq   = len(set().union(*[d["patients"] for d in doctors.values()]))
        d_ipd    = sum(d["ipd"] for d in doctors.values())
        d_pct    = ipd_pct(d_ipd, d_opd)
        sections.append([("dept", dept, f"{d_opd}  (Unique: {d_uniq})", str(d_ipd), f"{d_pct}%")])
        for doctor, stats in sorted(doctors.items()):
            pct = ipd_pct(stats["ipd"], stats["opd"])
            sections[-1].append(("doc", doctor, str(stats["opd"]), str(stats["ipd"]), f"{pct}%"))

    total_pct = ipd_pct(total["ipd"], total["unique_opd"])
    total_row = ("total", "TOTAL",
                 f"{total['opd']}  (Unique: {total['unique_opd']})",
                 str(total["ipd"]),
                 f"{total_pct}%")

    # ---- Compute figure height ----
    # section[0] is the dept header (DEPT_ROW_H), remaining are doctor rows (DOC_ROW_H each)
    fig_h = (MARGIN_V * 2 + TITLE_H + HEADER_H
             + sum(DEPT_ROW_H + (len(s) - 1) * DOC_ROW_H for s in sections)
             + GAP_H * (len(sections) - 1)
             + GAP_H * 0.5 + TOTAL_H)

    fig, ax = plt.subplots(figsize=(FIG_W, fig_h))
    ax.set_xlim(0, FIG_W)
    ax.set_ylim(0, fig_h)
    ax.axis("off")
    fig.patch.set_facecolor(PNG_BG_PAGE)
    ax.set_facecolor(PNG_BG_PAGE)

    # ---- Helpers ----
    def cell(x, y, w, h, text, bg, fg, bold=False, fs=10.5, ha="left", pad_l=0.18):
        ax.add_patch(plt.Rectangle((x, y), w, h, color=bg, zorder=2))
        # subtle bottom border
        ax.plot([x, x + w], [y, y], color=PNG_BORDER_CLR, lw=0.5, zorder=3)
        tx = x + pad_l if ha == "left" else x + w / 2
        ax.text(tx, y + h / 2, text,
                ha=ha, va="center",
                fontsize=fs, fontfamily=PNG_FONT,
                fontweight="bold" if bold else "normal",
                color=fg, zorder=4, clip_on=False)

    col_fracs  = [0.42, 0.17, 0.22, 0.19]
    col_x_abs  = [sum(col_fracs[:i]) * FIG_W for i in range(4)]
    col_w_abs  = [f * FIG_W for f in col_fracs]
    col_hdrs   = ["Doctor / Department", "Total OPD", "Total IPD Advised", "IP Advised %"]

    # cursor starts from the TOP and moves DOWN (y decreases)
    y = fig_h - MARGIN_V

    # ---- Title block ----
    ax.add_patch(plt.Rectangle((0, y - TITLE_H), FIG_W, TITLE_H,
                                color=PNG_DARK_BLUE, zorder=1))
    ax.text(FIG_W / 2, y - TITLE_H / 2,
            f"IPD Advisory Report  —  {run_date.strftime('%d %B %Y')}",
            ha="center", va="center",
            fontsize=22, fontfamily=PNG_FONT, fontweight="bold",
            color="white", zorder=4)
    y -= TITLE_H

    # ---- Column headers ----
    for i, (cx, cw, ch) in enumerate(zip(col_x_abs, col_w_abs, col_hdrs)):
        ha = "left" if i == 0 else "center"
        cell(cx, y - HEADER_H, cw, HEADER_H, ch,
             bg=PNG_MED_BLUE, fg="white", bold=True, fs=13, ha=ha)
    y -= HEADER_H

    # ---- Department sections ----
    for s_idx, section in enumerate(sections):
        if s_idx > 0:
            y -= GAP_H   # breathing room between departments

        for row_idx, row_data in enumerate(section):
            kind = row_data[0]
            _, c1, c2, c3, c4 = row_data
            rh   = DEPT_ROW_H if kind == "dept" else DOC_ROW_H

            if kind == "dept":
                row_bg = PNG_MED_BLUE
                row_fg = "white"
                bold   = True
                fs     = 13
            else:
                row_bg = PNG_ALT_ROW if row_idx % 2 == 1 else PNG_WHITE
                row_fg = "#1A1A2E"
                bold   = False
                fs     = 12.5

            vals = [c1, c2, c3, c4]
            for i, (cx, cw, val) in enumerate(zip(col_x_abs, col_w_abs, vals)):
                ha      = "left" if i == 0 else "center"
                cell_bg = row_bg
                cell_fg = row_fg
                cell_bold = bold
                cell_fs   = fs

                if kind == "doc" and i == 3:
                    try:
                        pv = float(val.replace("%", ""))
                        if pv >= 20:
                            cell_bg, cell_fg, cell_bold = PNG_GREEN_BG, PNG_GREEN_FG, True
                        elif pv >= 10:
                            cell_bg, cell_fg, cell_bold = PNG_ORANGE_BG, PNG_ORANGE_FG, True
                    except ValueError:
                        pass

                cell(cx, y - rh, cw, rh, val,
                     bg=cell_bg, fg=cell_fg, bold=cell_bold, fs=cell_fs, ha=ha)
            y -= rh

    # ---- Total row ----
    y -= GAP_H * 0.5
    _, c1, c2, c3, c4 = total_row
    for i, (cx, cw, val) in enumerate(zip(col_x_abs, col_w_abs, [c1, c2, c3, c4])):
        ha = "left" if i == 0 else "center"
        cell(cx, y - TOTAL_H, cw, TOTAL_H, val,
             bg=PNG_DARK_BLUE, fg="white", bold=True, fs=14, ha=ha)

    plt.subplots_adjust(left=0, right=1, top=1, bottom=0)
    plt.savefig(filepath, dpi=160, bbox_inches="tight",
                facecolor=PNG_BG_PAGE, pad_inches=0.05)
    plt.close()
    print(f"PNG saved:   {filepath}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def parse_args():
    parser = argparse.ArgumentParser(description="IPD Advisory Report")
    parser.add_argument(
        "date",
        nargs="?",
        default=None,
        help="Report date in YYYY-MM-DD format (default: today UTC)",
    )
    return parser.parse_args()


def main():
    args = parse_args()

    if args.date:
        try:
            run_date = datetime.strptime(args.date, "%Y-%m-%d").date()
        except ValueError:
            print(f"ERROR: Invalid date format '{args.date}'. Use YYYY-MM-DD.")
            sys.exit(1)
    else:
        while True:
            user_input = input("Enter report date (YYYY-MM-DD): ").strip()
            try:
                run_date = datetime.strptime(user_input, "%Y-%m-%d").date()
                break
            except ValueError:
                print(f"Invalid date format '{user_input}'. Please use YYYY-MM-DD.")

    print(f"Generating IPD Advisory Report for {run_date} ...")

    conn = get_connection()
    try:
        visits     = fetch_visits(conn, run_date)
        ipd_rows   = fetch_ipd_actions(conn, run_date)
    finally:
        conn.close()

    if not visits:
        print(f"No qualifying visits found for {run_date}.")
        sys.exit(0)

    print(f"  Visits fetched      : {len(visits)}")
    print(f"  IPD actions fetched : {len(ipd_rows)}")

    # Normalise doctor names and department names (merges case/spacing variants)
    visits   = normalise_rows(visits)
    # ipd_rows only has patient_id/department/visit_date — just normalise dept
    ipd_rows = [dict(r, department=_norm_dept(r["department"] or "UNKNOWN")) for r in ipd_rows]

    ipd_assignment      = assign_ipd_departments(ipd_rows)
    dept_rows, total    = build_report(visits, ipd_assignment)

    script_dir  = os.path.dirname(os.path.abspath(__file__))
    date_str    = run_date.strftime("%Y-%m-%d")
    excel_path  = os.path.join(script_dir, f"IPD_Advisory_Report_{date_str}.xlsx")
    png_path    = os.path.join(script_dir, f"IPD_Advisory_Report_{date_str}.png")

    write_excel(dept_rows, total, run_date, excel_path)
    write_png(dept_rows, total, run_date, png_path)

    print("\nDone.")
    print(f"  Total OPD    : {total['opd']}  (Unique: {total['unique_opd']})")
    print(f"  Total IPD    : {total['ipd']}")
    print(f"  IP Advised % : {ipd_pct(total['ipd'], total['unique_opd'])}%")


if __name__ == "__main__":
    main()
