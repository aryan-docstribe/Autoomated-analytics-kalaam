"""
Prompt Analysis — Hospital IP Admission Pipeline Analyser
----------------------------------------------------------
Reads a Patient Summary Excel sheet from the `prompt_analysis_input/` folder,
processes it, and produces a fully structured Analysis Report Excel file.

Usage:
    python prompt_analysis.py                  # picks first .xlsx in input folder
    python prompt_analysis.py myfile.xlsx      # specific file from input folder

Output:
    prompt_analysis_output/Analysis_Report_<filename>.xlsx
"""

import argparse
import os
import sys
from datetime import datetime

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Folder setup
# ---------------------------------------------------------------------------

SCRIPT_DIR   = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR    = os.path.join(SCRIPT_DIR, "prompt_analysis_input")
OUTPUT_DIR   = os.path.join(SCRIPT_DIR, "prompt_analysis_output")

os.makedirs(INPUT_DIR,  exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Colours
# ---------------------------------------------------------------------------

C_SEC_HDR    = "2E75B6"   # section header – blue
C_SUB_HDR    = "BDD7EE"   # sub-section header – light blue
C_COL_HDR    = "D9E1F2"   # column header row
C_TOTAL      = "F2F2F2"   # total / grand-total rows
C_GREEN      = "C6EFCE"   # revenue high
C_YELLOW     = "FFEB9C"   # revenue medium
C_RED        = "FFC7CE"   # revenue low / leakage
C_LEAK_HDR   = "C00000"   # leakage section header – dark red
C_WHITE      = "FFFFFF"
C_BLACK      = "000000"

# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _border(style: str = "thin") -> Border:
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)


def _font(bold: bool = False, size: int = 11, color: str = C_BLACK,
          italic: bool = False) -> Font:
    return Font(name="Calibri", bold=bold, size=size, color=color, italic=italic)


def _align(h: str = "left", v: str = "center", wrap: bool = False) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _sec_header(ws, row: int, text: str, ncols: int = 3) -> int:
    """Write a bold-blue full-width section header. Returns next row."""
    end_col = get_column_letter(ncols)
    ws.merge_cells(f"A{row}:{end_col}{row}")
    c = ws.cell(row=row, column=1, value=text)
    c.font    = _font(bold=True, size=13, color=C_WHITE)
    c.fill    = _fill(C_SEC_HDR)
    c.alignment = _align("left", "center")
    c.border  = _border()
    ws.row_dimensions[row].height = 22
    return row + 1


def _sub_header(ws, row: int, text: str, ncols: int = 3) -> int:
    """Write a light-blue sub-section header. Returns next row."""
    end_col = get_column_letter(ncols)
    ws.merge_cells(f"A{row}:{end_col}{row}")
    c = ws.cell(row=row, column=1, value=text)
    c.font    = _font(bold=True, size=11, color=C_BLACK)
    c.fill    = _fill(C_SUB_HDR)
    c.alignment = _align("left", "center")
    c.border  = _border()
    ws.row_dimensions[row].height = 18
    return row + 1


def _col_hdr(ws, row: int, labels: list) -> int:
    """Write a column-header row. Returns next row."""
    for col, lbl in enumerate(labels, 1):
        c = ws.cell(row=row, column=col, value=lbl)
        c.font    = _font(bold=True, size=11)
        c.fill    = _fill(C_COL_HDR)
        c.alignment = _align("center", "center", wrap=True)
        c.border  = _border()
    ws.row_dimensions[row].height = 18
    return row + 1


def _data_row(ws, row: int, values: list,
              fill_hex: str | None = None,
              bold: bool = False,
              wrap: bool = False) -> int:
    """Write a data row. Returns next row."""
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.font    = _font(bold=bold, size=10)
        if fill_hex:
            c.fill = _fill(fill_hex)
        c.alignment = _align("center" if col > 1 else "left", "center", wrap=wrap)
        c.border  = _border()
    ws.row_dimensions[row].height = 16
    return row + 1


def _blank(ws, row: int) -> int:
    ws.row_dimensions[row].height = 8
    return row + 1


def _pct(count: int, total: int) -> str:
    if total == 0:
        return "0.0%"
    return f"{count / total * 100:.1f}%"


def _avg(lst: list) -> float:
    lst = [x for x in lst if x is not None]
    return round(sum(lst) / len(lst), 2) if lst else 0.0

# ---------------------------------------------------------------------------
# Load & parse Patient Summary
# ---------------------------------------------------------------------------

EXPECTED_COLS = [
    "UHID", "Patient Name", "Age", "Gender", "Phone",
    "Consultation Date", "Doctor", "Department",
    "Symptoms / Complaints", "Diagnoses", "Procedures Planned",
    "Lab Tests", "Radiology Tests", "Referrals", "Recommendations",
    "Follow Up", "Clinical Notes", "Medical History",
    "IP Recommendations", "Admission Intent", "Admission Timeline (Days)",
    "Admission Pathway", "Clearance Required", "Clearance Departments",
    "Clearance Status", "Admission Likelihood", "Admission Readiness",
    "Task Priority", "SLA", "Revenue Opportunity Tier",
    "Procedure Nature", "Clinical Urgency", "Next Best Action",
    "Dependency Status", "Confidence Score",
    "Admission Setup", "Primary Procedure Department",
    "Clearance Required Flag", "Deferred Timeline (Days)",
    "Dependencies Count", "Procedures Count", "Medications Count",
]


def load_patient_summary(filepath: str) -> tuple[list[dict], list[str]]:
    """
    Returns (rows, headers).  Each row is a dict keyed by header name.
    Tries the sheet named 'Patient Summary' first, falls back to sheet index 0.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)

    ws = None
    for name in wb.sheetnames:
        if "patient summary" in name.lower():
            ws = wb[name]
            break
    if ws is None:
        ws = wb.worksheets[0]

    rows_iter = ws.iter_rows(values_only=True)
    header_row = next(rows_iter, None)
    if header_row is None:
        raise ValueError("Input sheet is empty.")

    headers = [str(h).strip() if h is not None else "" for h in header_row]

    rows = []
    for raw in rows_iter:
        if all(v is None for v in raw):
            continue
        row = {headers[i]: raw[i] for i in range(len(headers))}
        rows.append(row)

    return rows, headers


def _get(row: dict, col: str) -> str:
    """Return stripped string value or empty string."""
    v = row.get(col)
    if v is None:
        return ""
    return str(v).strip()


def _get_num(row: dict, col: str) -> float | None:
    v = row.get(col)
    if v is None or str(v).strip() == "":
        return None
    try:
        return float(v)
    except (ValueError, TypeError):
        return None

# ---------------------------------------------------------------------------
# Aggregation helpers
# ---------------------------------------------------------------------------

def count_val(rows: list[dict], col: str, val: str) -> int:
    return sum(1 for r in rows if _get(r, col).lower() == val.lower())


def count_blank(rows: list[dict], col: str) -> int:
    return sum(1 for r in rows if _get(r, col) == "")


def count_age_band(rows: list[dict], lo: int | None, hi: int | None) -> int:
    total = 0
    for r in rows:
        age = _get_num(r, "Age")
        if age is None:
            continue
        if lo is not None and age < lo:
            continue
        if hi is not None and age > hi:
            continue
        total += 1
    return total


def countifs(rows: list[dict], **kv) -> int:
    """
    Count rows where every col matches its value (case-insensitive).
    Pass col=val pairs. Use col="" to count blanks.
    Special sentinel value "__blank__" counts empty strings.
    """
    total = 0
    for r in rows:
        match = True
        for col, val in kv.items():
            cell_val = _get(r, col)
            if val == "__blank__":
                if cell_val != "":
                    match = False
                    break
            else:
                if cell_val.lower() != str(val).lower():
                    match = False
                    break
        if match:
            total += 1
    return total

# ---------------------------------------------------------------------------
# Build Analysis Report
# ---------------------------------------------------------------------------

def build_report(rows: list[dict], input_filename: str) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Analysis Report"

    # Column widths
    ws.column_dimensions["A"].width = 35   # ~280pt / 8 ≈ 35 chars
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14

    total = len(rows)
    row = 1  # current write row

    # -----------------------------------------------------------------------
    # Section 1 — Executive Summary
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "1. Executive Summary", ncols=3)
    row = _col_hdr(ws, row, ["Metric", "Value", "Notes"])

    confirmed_adm  = count_val(rows, "Admission Intent", "Confirmed Admission")
    surgical_path  = count_val(rows, "Admission Pathway", "Surgical")
    high_readiness = count_val(rows, "Admission Readiness", "High")
    high_revenue   = count_val(rows, "Revenue Opportunity Tier", "High")
    ages           = [_get_num(r, "Age") for r in rows]
    conf_scores    = [_get_num(r, "Confidence Score") for r in rows]
    avg_age        = round(_avg([a for a in ages if a]), 0)
    avg_conf       = _avg([c for c in conf_scores if c])

    exec_rows = [
        ("Total Patients",          total,         ""),
        ("Confirmed Admissions",    confirmed_adm, f"{_pct(confirmed_adm, total)} of total"),
        ("Surgical Pathway",        surgical_path, f"{_pct(surgical_path, total)} of total"),
        ("High Admission Readiness",high_readiness,f"{_pct(high_readiness, total)} of total"),
        ("High Revenue Tier",       high_revenue,  f"{_pct(high_revenue, total)} of total"),
        ("Avg Age",                 int(avg_age),  "years"),
        ("Avg Confidence Score",    avg_conf,      "out of 10"),
    ]
    for lbl, val, note in exec_rows:
        row = _data_row(ws, row, [lbl, val, note])
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 2 — Department Breakdown
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "2. Department Breakdown", ncols=3)
    row = _col_hdr(ws, row, ["Department", "Patients", "% of Total"])

    dept_counts: dict[str, int] = {}
    for r in rows:
        d = _get(r, "Department") or "Not Specified"
        dept_counts[d] = dept_counts.get(d, 0) + 1

    for dept, cnt in sorted(dept_counts.items()):
        row = _data_row(ws, row, [dept, cnt, _pct(cnt, total)])

    # Total row
    row = _data_row(ws, row, ["TOTAL", total, "100.0%"], fill_hex=C_TOTAL, bold=True)
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 3 — Demographics
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "3. Demographics", ncols=3)
    row = _col_hdr(ws, row, ["Category", "Count", "% of Total"])

    male   = count_val(rows, "Gender", "MALE")
    female = count_val(rows, "Gender", "FEMALE")
    a_u30  = count_age_band(rows, None, 29)
    a_3050 = count_age_band(rows, 30, 50)
    a_5170 = count_age_band(rows, 51, 70)
    a_o70  = count_age_band(rows, 71, None)

    demog_rows = [
        ("Male",      male,   _pct(male,   total)),
        ("Female",    female, _pct(female, total)),
        ("Age < 30",  a_u30,  _pct(a_u30,  total)),
        ("Age 30–50", a_3050, _pct(a_3050, total)),
        ("Age 51–70", a_5170, _pct(a_5170, total)),
        ("Age > 70",  a_o70,  _pct(a_o70,  total)),
    ]
    for lbl, cnt, pct in demog_rows:
        row = _data_row(ws, row, [lbl, cnt, pct])
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 4 — Admission Pipeline
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "4. Admission Pipeline", ncols=3)

    # 4a — Admission Intent
    row = _sub_header(ws, row, "Admission Intent", ncols=3)
    row = _col_hdr(ws, row, ["Intent", "Count", "% of Total"])
    intent_vals = ["Confirmed Admission", "Conditional Admission", "No Admission"]
    for iv in intent_vals:
        c = count_val(rows, "Admission Intent", iv)
        row = _data_row(ws, row, [iv, c, _pct(c, total)])
    not_spec = count_blank(rows, "Admission Intent")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])

    # 4b — Admission Pathway
    row = _sub_header(ws, row, "Admission Pathway", ncols=3)
    row = _col_hdr(ws, row, ["Pathway", "Count", "% of Total"])
    for pv in ["Surgical", "Medical"]:
        c = count_val(rows, "Admission Pathway", pv)
        row = _data_row(ws, row, [pv, c, _pct(c, total)])
    not_spec = count_blank(rows, "Admission Pathway")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])

    # 4c — Admission Setup
    row = _sub_header(ws, row, "Admission Setup", ncols=3)
    row = _col_hdr(ws, row, ["Setup", "Count", "% of Total"])
    for sv in ["Inpatient", "Daycare"]:
        c = count_val(rows, "Admission Setup", sv)
        row = _data_row(ws, row, [sv, c, _pct(c, total)])
    not_spec = count_blank(rows, "Admission Setup")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 5 — Operational Priority
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "5. Operational Priority", ncols=3)

    # 5a — Clinical Urgency
    row = _sub_header(ws, row, "Clinical Urgency", ncols=3)
    row = _col_hdr(ws, row, ["Urgency", "Count", "% of Total"])
    for uv in ["Emergency", "Urgent", "Routine"]:
        c = count_val(rows, "Clinical Urgency", uv)
        row = _data_row(ws, row, [uv, c, _pct(c, total)])
    not_spec = count_blank(rows, "Clinical Urgency")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])

    # 5b — Admission Readiness
    row = _sub_header(ws, row, "Admission Readiness", ncols=3)
    row = _col_hdr(ws, row, ["Readiness", "Count", "% of Total"])
    readiness_labels = [
        ("High",   "High (Ready to admit)"),
        ("Medium", "Medium"),
        ("Low",    "Low (Blocked)"),
    ]
    for rv, label in readiness_labels:
        c = count_val(rows, "Admission Readiness", rv)
        row = _data_row(ws, row, [label, c, _pct(c, total)])
    not_spec = count_blank(rows, "Admission Readiness")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])

    # 5c — SLA
    row = _sub_header(ws, row, "SLA", ncols=3)
    row = _col_hdr(ws, row, ["SLA", "Count", "% of Total"])
    for sv in ["Immediate", "Same Day", "24 Hours", "7 Days"]:
        c = count_val(rows, "SLA", sv)
        row = _data_row(ws, row, [sv, c, _pct(c, total)])
    not_spec = count_blank(rows, "SLA")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 6 — Clearance & Dependencies
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "6. Clearance & Dependencies", ncols=3)

    # 6a — Clearance Status
    row = _sub_header(ws, row, "Clearance Status", ncols=3)
    row = _col_hdr(ws, row, ["Status", "Count", "% of Total"])
    for cv in ["Pending", "Done"]:
        c = count_val(rows, "Clearance Status", cv)
        row = _data_row(ws, row, [cv, c, _pct(c, total)])
    not_spec = count_blank(rows, "Clearance Status")
    row = _data_row(ws, row, ["Not Required / Not Specified", not_spec, _pct(not_spec, total)])

    # 6b — Clearance Required Flag
    row = _sub_header(ws, row, "Clearance Required Flag", ncols=3)
    row = _col_hdr(ws, row, ["Flag", "Count", "% of Total"])
    for fv in ["Yes", "No"]:
        c = count_val(rows, "Clearance Required Flag", fv)
        row = _data_row(ws, row, [fv, c, _pct(c, total)])
    not_spec = count_blank(rows, "Clearance Required Flag")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])

    # 6c — Deferred Timeline
    row = _sub_header(ws, row, "Deferred Procedure Timeline", ncols=3)
    row = _col_hdr(ws, row, ["Timeline", "Count", "% of Total"])
    for tv in ["1-3", "7-14", "30-45"]:
        c = count_val(rows, "Deferred Timeline (Days)", tv)
        row = _data_row(ws, row, [tv + " days", c, _pct(c, total)])
    not_spec = count_blank(rows, "Deferred Timeline (Days)")
    row = _data_row(ws, row, ["Not Specified", not_spec, _pct(not_spec, total)])
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 7 — Clinical Workload (per patient)
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "7. Clinical Workload (per patient)", ncols=3)
    row = _col_hdr(ws, row, ["Metric", "Avg", "Max / Total"])

    proc_nums  = [_get_num(r, "Procedures Count")  or 0 for r in rows]
    med_nums   = [_get_num(r, "Medications Count")  or 0 for r in rows]
    dep_nums   = [_get_num(r, "Dependencies Count") or 0 for r in rows]

    avg_proc  = round(sum(proc_nums) / len(proc_nums), 2) if proc_nums else 0
    avg_med   = round(sum(med_nums)  / len(med_nums),  2) if med_nums  else 0
    avg_dep   = round(sum(dep_nums)  / len(dep_nums),  2) if dep_nums  else 0
    max_proc  = max(proc_nums) if proc_nums else 0
    max_med   = max(med_nums)  if med_nums  else 0
    max_dep   = max(dep_nums)  if dep_nums  else 0
    tot_proc  = sum(proc_nums)
    tot_med   = sum(med_nums)

    p3_plus   = sum(1 for v in proc_nums if v >= 3)
    d3_plus   = sum(1 for v in dep_nums  if v >= 3)
    p0        = sum(1 for v in proc_nums if v == 0)

    row = _data_row(ws, row, ["Procedures per patient",    f"{avg_proc:.2f}", f"Max {max_proc} | Total {tot_proc}"])
    row = _data_row(ws, row, ["Medications per patient",   f"{avg_med:.2f}",  f"Max {max_med}  | Total {tot_med}"])
    row = _data_row(ws, row, ["Dependencies per patient",  f"{avg_dep:.2f}",  f"Max {max_dep}"])
    row = _data_row(ws, row, ["Patients with 3+ procedures",   p3_plus,  _pct(p3_plus, total)])
    row = _data_row(ws, row, ["Patients with 3+ dependencies (heavy admin)", d3_plus, _pct(d3_plus, total)])
    row = _data_row(ws, row, ["Patients with 0 procedures (Medical pathway)", p0, _pct(p0, total)])
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 8 — Revenue Opportunity
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "8. Revenue Opportunity", ncols=3)
    row = _col_hdr(ws, row, ["Revenue Tier", "Count", "% of Total"])

    rev_high   = count_val(rows, "Revenue Opportunity Tier", "High")
    rev_med    = count_val(rows, "Revenue Opportunity Tier", "Medium")
    rev_low    = count_val(rows, "Revenue Opportunity Tier", "Low")
    rev_blank  = count_blank(rows, "Revenue Opportunity Tier")

    row = _data_row(ws, row, ["High",          rev_high,  _pct(rev_high,  total)], fill_hex=C_GREEN)
    row = _data_row(ws, row, ["Medium",        rev_med,   _pct(rev_med,   total)], fill_hex=C_YELLOW)
    row = _data_row(ws, row, ["Low",           rev_low,   _pct(rev_low,   total)], fill_hex=C_RED)
    row = _data_row(ws, row, ["Not Specified", rev_blank, _pct(rev_blank, total)])
    row = _data_row(ws, row, ["TOTAL", total, "100.0%"], fill_hex=C_TOTAL, bold=True)
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 9 — Revenue Tier × Department Matrix
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "9. Revenue Tier × Department Matrix", ncols=5)
    row = _col_hdr(ws, row, ["Department", "High", "Medium", "Low", "Total"])

    # colour the tier-name header cells manually
    ws.cell(row=row - 1, column=2).fill = _fill(C_GREEN)
    ws.cell(row=row - 1, column=3).fill = _fill(C_YELLOW)
    ws.cell(row=row - 1, column=4).fill = _fill(C_RED)

    depts = sorted(dept_counts.keys())
    mat_totals = {"High": 0, "Medium": 0, "Low": 0, "Total": 0}

    for dept in depts:
        h = countifs(rows, Department=dept, **{"Revenue Opportunity Tier": "High"})
        m = countifs(rows, Department=dept, **{"Revenue Opportunity Tier": "Medium"})
        l = countifs(rows, Department=dept, **{"Revenue Opportunity Tier": "Low"})
        t = dept_counts[dept]
        row = _data_row(ws, row, [dept, h, m, l, t])
        mat_totals["High"]   += h
        mat_totals["Medium"] += m
        mat_totals["Low"]    += l
        mat_totals["Total"]  += t

    row = _data_row(ws, row,
                    ["TOTAL", mat_totals["High"], mat_totals["Medium"],
                     mat_totals["Low"], mat_totals["Total"]],
                    fill_hex=C_TOTAL, bold=True)
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 10 — Revenue Leakage Risk Matrix
    # -----------------------------------------------------------------------
    # Section header in dark red
    end_col = get_column_letter(5)
    ws.merge_cells(f"A{row}:{end_col}{row}")
    c = ws.cell(row=row, column=1, value="10. Revenue Leakage Risk Matrix")
    c.font      = _font(bold=True, size=13, color=C_WHITE)
    c.fill      = _fill(C_LEAK_HDR)
    c.alignment = _align("left", "center")
    c.border    = _border()
    ws.row_dimensions[row].height = 22
    row += 1

    row = _col_hdr(ws, row, [
        "Revenue Tier",
        "Readiness: High",
        "Readiness: Low",
        "Not Specified",
        "Total",
    ])

    rev_tiers = ["High", "Medium", "Low"]
    leak_totals = {"Readiness: High": 0, "Readiness: Low": 0, "Not Specified": 0, "Total": 0}

    for rt in rev_tiers:
        rh_cnt  = countifs(rows, **{"Revenue Opportunity Tier": rt, "Admission Readiness": "High"})
        rl_cnt  = countifs(rows, **{"Revenue Opportunity Tier": rt, "Admission Readiness": "Low"})
        rns_cnt = countifs(rows, **{"Revenue Opportunity Tier": rt, "Admission Readiness": "__blank__"})
        rt_tot  = rh_cnt + rl_cnt + rns_cnt + countifs(
            rows, **{"Revenue Opportunity Tier": rt, "Admission Readiness": "Medium"}
        )

        # Write row
        _cur_row = row
        row = _data_row(ws, row, [rt, rh_cnt, rl_cnt, rns_cnt, rt_tot])

        # Highlight High Revenue × Low Readiness cell in red
        if rt == "High":
            leak_cell = ws.cell(row=_cur_row, column=3)
            leak_cell.fill = _fill(C_RED)
            leak_cell.font = _font(bold=True, size=10)

        leak_totals["Readiness: High"] += rh_cnt
        leak_totals["Readiness: Low"]  += rl_cnt
        leak_totals["Not Specified"]   += rns_cnt
        leak_totals["Total"]           += rt_tot

    row = _data_row(ws, row,
                    ["TOTAL",
                     leak_totals["Readiness: High"],
                     leak_totals["Readiness: Low"],
                     leak_totals["Not Specified"],
                     leak_totals["Total"]],
                    fill_hex=C_TOTAL, bold=True)
    row = _blank(ws, row)

    # -----------------------------------------------------------------------
    # Section 11 — Key Insights & Recommended Actions
    # -----------------------------------------------------------------------
    row = _sec_header(ws, row, "11. Key Insights & Recommended Actions", ncols=3)
    row = _col_hdr(ws, row, ["#", "Finding", "Recommended Action"])
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 45

    # Derive insight numbers from already-computed metrics
    high_rev_low_ready = countifs(rows, **{"Revenue Opportunity Tier": "High", "Admission Readiness": "Low"})
    top_dept           = max(dept_counts, key=lambda d: dept_counts[d])
    top_dept_cnt       = dept_counts[top_dept]
    inpatient_cnt      = count_val(rows, "Admission Setup", "Inpatient")
    daycare_cnt        = count_val(rows, "Admission Setup", "Daycare")
    immediate_sla      = count_val(rows, "SLA", "Immediate")
    same_day_sla       = count_val(rows, "SLA", "Same Day")
    pending_clear      = count_val(rows, "Clearance Status", "Pending")
    high_prio_patients = count_val(rows, "Task Priority", "High")

    insights = [
        (
            f"{high_rev_low_ready} patients are High-revenue but Low-readiness (primary leakage cluster).",
            "Assign dedicated care-coordinators to clear dependencies for these patients immediately; escalate to dept HOD."
        ),
        (
            f"{top_dept} dominates the caseload with {top_dept_cnt} patients ({_pct(top_dept_cnt, total)}).",
            f"Ensure {top_dept} has adequate bed allocation and surgical team bandwidth; review scheduling weekly."
        ),
        (
            f"{inpatient_cnt} Inpatient vs {daycare_cnt} Daycare admissions planned.",
            "Pre-allocate ward beds for inpatients and ensure daycare slots are booked at least 48 hrs in advance."
        ),
        (
            f"{immediate_sla + same_day_sla} patients have Immediate or Same-Day SLA ({_pct(immediate_sla + same_day_sla, total)}).",
            "Create a fast-track admission queue for SLA-critical patients; notify admission desk by 8 AM each day."
        ),
        (
            f"{pending_clear} patients have pending clearance, blocking admission.",
            "Run daily clearance follow-up calls; flag any clearance pending > 24 hrs to the HOD for escalation."
        ),
        (
            f"{d3_plus} patients carry 3+ open dependencies — heavy admin load.",
            "Assign a single point-of-contact coordinator per patient to resolve dependencies in parallel."
        ),
        (
            f"{p0} patients on inpatient list have 0 procedures recorded (Medical pathway gap).",
            "Audit these records for missing procedure data; confirm with treating doctor before scheduling admission."
        ),
        (
            f"Avg Confidence Score is {avg_conf:.2f}/10; {high_prio_patients} patients are High priority.",
            "Prioritise outreach for High-priority, lower-confidence patients to validate admission intent before slot booking."
        ),
    ]

    for i, (finding, action) in enumerate(insights, 1):
        for col, val in enumerate([str(i), finding, action], 1):
            c = ws.cell(row=row, column=col, value=val)
            c.font      = _font(size=10)
            c.alignment = _align(
                "center" if col == 1 else "left", "center", wrap=True
            )
            c.border    = _border()
        ws.row_dimensions[row].height = 45
        row += 1

    # -----------------------------------------------------------------------
    # Freeze top 2 rows
    # -----------------------------------------------------------------------
    ws.freeze_panes = "A3"

    return wb

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def pick_input_file(arg_file: str | None) -> str:
    if arg_file:
        path = os.path.join(INPUT_DIR, arg_file)
        if not os.path.isfile(path):
            path = arg_file  # allow absolute path
        if not os.path.isfile(path):
            print(f"ERROR: File not found: {arg_file}")
            sys.exit(1)
        return path

    # Auto-pick first xlsx in input folder
    files = [f for f in os.listdir(INPUT_DIR) if f.lower().endswith(".xlsx")]
    if not files:
        print(f"ERROR: No .xlsx files found in {INPUT_DIR}")
        print(f"       Drop your Patient Summary sheet there and re-run.")
        sys.exit(1)
    files.sort()
    return os.path.join(INPUT_DIR, files[0])


def main():
    parser = argparse.ArgumentParser(
        description="Hospital IP Admission Pipeline Analyser"
    )
    parser.add_argument(
        "file",
        nargs="?",
        default=None,
        help="Input .xlsx filename (from prompt_analysis_input/ folder)",
    )
    args = parser.parse_args()

    input_path = pick_input_file(args.file)
    input_filename = os.path.basename(input_path)
    print(f"Input  : {input_path}")

    rows, headers = load_patient_summary(input_path)
    if not rows:
        print("ERROR: No data rows found in the input sheet.")
        sys.exit(1)
    print(f"Rows loaded : {len(rows)}")

    wb = build_report(rows, input_filename)

    stem = os.path.splitext(input_filename)[0]
    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(OUTPUT_DIR, f"Analysis_Report_{stem}_{ts}.xlsx")

    wb.save(out_path)
    print(f"Output : {out_path}")
    print("Done.")


if __name__ == "__main__":
    main()
