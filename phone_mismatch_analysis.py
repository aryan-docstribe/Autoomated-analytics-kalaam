"""
Phone Number Mismatch Analysis
Daily Data 02-06-2026 vs DB (patients table)

Analysis:
1. Patients whose phone in DB doesn't match phone in the sheet
2. Patients who have a phone in the sheet but NO phone in DB
"""

import os
import re
import psycopg2
import pandas as pd
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def clean_phone(raw) -> str:
    """Normalise to last 10 digits (India). Returns '' if unparseable."""
    if raw is None:
        return ""
    s = str(raw).strip()
    digits = re.sub(r"\D", "", s)
    if len(digits) >= 10:
        return digits[-10:]
    return digits if digits else ""


def get_conn():
    return psycopg2.connect(
        host=os.environ["DB_HOST"],
        port=int(os.environ["DB_PORT"]),
        database=os.environ["DB_NAME"],
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
    )


# ---------------------------------------------------------------------------
# Load sheet data
# ---------------------------------------------------------------------------

def load_sheet_data(path: str) -> pd.DataFrame:
    """
    Combine 'New Registartion' and 'Billed Services' sheets.
    Keep one row per PATCODE — prefer New Registration if duplicate.
    """
    xl = pd.read_excel(path, sheet_name=None)

    # New Registration sheet
    reg = xl["New Registartion"].copy()
    reg.columns = [c.strip() for c in reg.columns]
    reg = reg.rename(columns={
        "PatientCode": "PATCODE",
        "PatientName": "PATIENT_NAME",
        "PHOCELL": "SHEET_PHONE",
        "Department": "DEPT",
        "Doctor": "DOCTOR",
    })
    reg["PATCODE"] = reg["PATCODE"].astype(str).str.strip()
    reg["SHEET_PHONE_CLEAN"] = reg["SHEET_PHONE"].apply(clean_phone)
    reg["SOURCE"] = "New Registration"
    reg = reg[["PATCODE", "PATIENT_NAME", "SHEET_PHONE", "SHEET_PHONE_CLEAN", "DEPT", "DOCTOR", "SOURCE"]]

    # Billed Services sheet
    billed = xl["Billed Services"].copy()
    billed.columns = [c.strip() for c in billed.columns]
    billed = billed.rename(columns={
        "PATCODE": "PATCODE",
        "PHOCELL": "SHEET_PHONE",
        "DEPTNAME": "DEPT",
    })
    billed["PATCODE"] = billed["PATCODE"].astype(str).str.strip()
    billed["SHEET_PHONE_CLEAN"] = billed["SHEET_PHONE"].apply(clean_phone)
    billed["PATIENT_NAME"] = ""
    billed["DOCTOR"] = ""
    billed["SOURCE"] = "Billed Services"
    billed = billed[["PATCODE", "PATIENT_NAME", "SHEET_PHONE", "SHEET_PHONE_CLEAN", "DEPT", "DOCTOR", "SOURCE"]]

    # New Admission sheet (skip header row which is duplicate)
    adm = xl["New Admission"].copy()
    adm.columns = [c.strip() for c in adm.columns]
    adm = adm[adm["PATCODE"] != "PATCODE"]  # drop repeated header row
    adm = adm.rename(columns={
        "PATCODE": "PATCODE",
        "DISNAME": "PATIENT_NAME",
        "PHOCELL": "SHEET_PHONE",
        "DEPTNAME": "DEPT",
        "ADMPRVNAME": "DOCTOR",
    })
    adm["PATCODE"] = adm["PATCODE"].astype(str).str.strip()
    adm["SHEET_PHONE_CLEAN"] = adm["SHEET_PHONE"].apply(clean_phone)
    adm["SOURCE"] = "New Admission"
    adm = adm[["PATCODE", "PATIENT_NAME", "SHEET_PHONE", "SHEET_PHONE_CLEAN", "DEPT", "DOCTOR", "SOURCE"]]

    combined = pd.concat([reg, billed, adm], ignore_index=True)
    combined = combined[combined["PATCODE"].notna() & (combined["PATCODE"] != "") & (combined["PATCODE"] != "nan")]

    # One row per PATCODE (prefer New Registration > Billed > Admission)
    source_priority = {"New Registration": 0, "Billed Services": 1, "New Admission": 2}
    combined["_pri"] = combined["SOURCE"].map(source_priority)
    combined = (
        combined.sort_values("_pri")
        .drop_duplicates(subset="PATCODE", keep="first")
        .drop(columns="_pri")
        .reset_index(drop=True)
    )

    return combined


# ---------------------------------------------------------------------------
# Fetch DB records for those PATCODEs
# ---------------------------------------------------------------------------

def fetch_db_phones(patcodes: list) -> pd.DataFrame:
    conn = get_conn()
    query = """
        SELECT
            p.client_uhid                                  AS patcode,
            p.name                                         AS db_name,
            COALESCE(p.phone, '')                          AS db_phone,
            COALESCE(p.secondary_phone, '')                AS db_secondary_phone
        FROM public.patients p
        WHERE p.client_uhid = ANY(%(codes)s)
    """
    df = pd.read_sql(query, conn, params={"codes": patcodes})
    conn.close()

    df["DB_PHONE_CLEAN"] = df["db_phone"].apply(clean_phone)
    df["DB_SEC_PHONE_CLEAN"] = df["db_secondary_phone"].apply(clean_phone)
    return df


# ---------------------------------------------------------------------------
# Core analysis
# ---------------------------------------------------------------------------

def analyse(sheet_df: pd.DataFrame, db_df: pd.DataFrame):
    merged = sheet_df.merge(db_df, left_on="PATCODE", right_on="patcode", how="left")

    in_db_mask = merged["patcode"].notna()

    results = []
    for _, row in merged.iterrows():
        sheet_phone = row["SHEET_PHONE_CLEAN"]
        db_phone = row["DB_PHONE_CLEAN"] if pd.notna(row.get("DB_PHONE_CLEAN")) else ""
        db_sec = row["DB_SEC_PHONE_CLEAN"] if pd.notna(row.get("DB_SEC_PHONE_CLEAN")) else ""
        in_db = pd.notna(row.get("patcode"))

        if not in_db:
            status = "PATCODE NOT IN DB"
        elif not sheet_phone:
            status = "NO PHONE IN SHEET"
        elif not db_phone and not db_sec:
            status = "NO PHONE IN DB"
        elif sheet_phone == db_phone or sheet_phone == db_sec:
            status = "MATCH"
        else:
            status = "PHONE MISMATCH"

        results.append({
            "PATCODE (Client UHID)": row["PATCODE"],
            "Patient Name (Sheet)": str(row.get("PATIENT_NAME", "") or "").strip(),
            "Patient Name (DB)": str(row.get("db_name", "") or "").strip(),
            "Department": str(row.get("DEPT", "") or "").strip(),
            "Doctor": str(row.get("DOCTOR", "") or "").strip(),
            "Source Sheet": row.get("SOURCE", ""),
            "Phone in Sheet (raw)": str(row.get("SHEET_PHONE", "") or "").strip(),
            "Phone in Sheet (10-digit)": sheet_phone,
            "Phone in DB (primary)": str(row.get("db_phone", "") or "").strip(),
            "Phone in DB (secondary)": str(row.get("db_secondary_phone", "") or "").strip(),
            "Status": status,
        })

    return pd.DataFrame(results)


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

COLORS = {
    "header": "1F4E78",
    "mismatch": "FFD7D7",      # light red
    "no_phone_db": "FFF2CC",   # light yellow
    "no_phone_sheet": "E2EFDA", # light green
    "not_in_db": "D9D9D9",     # grey
    "match": "FFFFFF",
    "summary_header": "2F75B6",
    "summary_value": "DEEAF1",
}


def _thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _style(cell, bg=None, bold=False, color="000000", center=False, wrap=True):
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=wrap,
    )
    cell.border = _thin_border()


def write_excel(result_df: pd.DataFrame, out_path: str):
    wb = Workbook()

    # ---- Summary sheet ----
    ws_sum = wb.active
    ws_sum.title = "Summary"

    counts = result_df["Status"].value_counts()
    total = len(result_df)

    summary_data = [
        ("Total unique PATCODEs in sheet", total),
        ("MATCH — phone same in sheet & DB", int(counts.get("MATCH", 0))),
        ("PHONE MISMATCH — wrong number in DB", int(counts.get("PHONE MISMATCH", 0))),
        ("NO PHONE IN DB — number in sheet but blank in DB", int(counts.get("NO PHONE IN DB", 0))),
        ("NO PHONE IN SHEET — sheet has no phone", int(counts.get("NO PHONE IN SHEET", 0))),
        ("PATCODE NOT IN DB — UHID not found in DB", int(counts.get("PATCODE NOT IN DB", 0))),
    ]

    ws_sum.merge_cells("A1:C1")
    ws_sum["A1"] = "Phone Number Mismatch Analysis — Daily Data 02-Jun-2026"
    _style(ws_sum["A1"], bg=COLORS["header"], bold=True, color="FFFFFF", center=True)
    ws_sum.row_dimensions[1].height = 28

    ws_sum["A3"] = "Category"
    ws_sum["B3"] = "Count"
    ws_sum["C3"] = "% of Total"
    for col in ["A3", "B3", "C3"]:
        _style(ws_sum[col], bg=COLORS["summary_header"], bold=True, color="FFFFFF", center=True)

    row_colors = {
        "MATCH — phone same in sheet & DB": COLORS["match"],
        "PHONE MISMATCH — wrong number in DB": COLORS["mismatch"],
        "NO PHONE IN DB — number in sheet but blank in DB": COLORS["no_phone_db"],
        "NO PHONE IN SHEET — sheet has no phone": COLORS["no_phone_sheet"],
        "PATCODE NOT IN DB — UHID not found in DB": COLORS["not_in_db"],
    }

    for ri, (label, cnt) in enumerate(summary_data, start=4):
        pct = f"{cnt/total*100:.1f}%" if total else "0%"
        ws_sum[f"A{ri}"] = label
        ws_sum[f"B{ri}"] = cnt
        ws_sum[f"C{ri}"] = pct
        bg = row_colors.get(label, COLORS["summary_value"])
        _style(ws_sum[f"A{ri}"], bg=bg)
        _style(ws_sum[f"B{ri}"], bg=bg, center=True)
        _style(ws_sum[f"C{ri}"], bg=bg, center=True)

    ws_sum.column_dimensions["A"].width = 55
    ws_sum.column_dimensions["B"].width = 12
    ws_sum.column_dimensions["C"].width = 14

    # ---- Detail sheets ----
    status_sheets = [
        ("PHONE MISMATCH", "Phone Mismatch", COLORS["mismatch"]),
        ("NO PHONE IN DB", "No Phone in DB", COLORS["no_phone_db"]),
        ("NO PHONE IN SHEET", "No Phone in Sheet", COLORS["no_phone_sheet"]),
        ("PATCODE NOT IN DB", "PATCODE Not in DB", COLORS["not_in_db"]),
        ("MATCH", "Match", COLORS["match"]),
    ]

    headers = list(result_df.columns)

    for status_val, sheet_name, row_bg in status_sheets:
        subset = result_df[result_df["Status"] == status_val].reset_index(drop=True)
        ws = wb.create_sheet(sheet_name)

        # Header row
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=ci, value=h)
            _style(c, bg=COLORS["header"], bold=True, color="FFFFFF", center=True)
        ws.row_dimensions[1].height = 22

        # Data rows
        for ri, (_, drow) in enumerate(subset.iterrows(), start=2):
            for ci, col in enumerate(headers, 1):
                c = ws.cell(row=ri, column=ci, value=drow[col])
                _style(c, bg=row_bg, center=(ci not in (1, 2, 3, 4, 5, 7, 9, 10)))
            ws.row_dimensions[ri].height = 16

        # Column widths
        col_widths = [18, 26, 26, 30, 32, 18, 20, 18, 20, 20, 20]
        for ci, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w

        ws.freeze_panes = "A2"

    wb.save(out_path)
    print(f"\nSaved: {out_path}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    sheet_path = "Daily Data_02-06-2026.xlsx"
    out_path = "Phone_Mismatch_Analysis_02-Jun-2026.xlsx"

    print("Loading sheet data...")
    sheet_df = load_sheet_data(sheet_path)
    print(f"  Unique PATCODEs in sheet: {len(sheet_df)}")

    patcodes = sheet_df["PATCODE"].tolist()

    print("Fetching DB records...")
    db_df = fetch_db_phones(patcodes)
    print(f"  PATCODEs found in DB: {len(db_df)}")

    print("Running analysis...")
    result_df = analyse(sheet_df, db_df)

    # Print summary to console
    print("\n===== SUMMARY =====")
    vc = result_df["Status"].value_counts()
    total = len(result_df)
    for status, cnt in vc.items():
        print(f"  {status:<45} {cnt:>4}  ({cnt/total*100:.1f}%)")
    print(f"  {'TOTAL':<45} {total:>4}")

    print("\nWriting Excel report...")
    write_excel(result_df, out_path)
    print("Done.")


if __name__ == "__main__":
    main()
