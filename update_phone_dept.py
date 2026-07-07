"""
Step 1 — Preview Excel:
    Shows all 38 patients where client_uhid is IN DB, phone in sheet exists,
    but phone in DB is blank. Columns: PATCODE, DB Name, Sheet Name, Sheet Dept,
    Sheet Doctor, Sheet Phone, DB Phone (blank), DB Dept (from last_visit),
    Action (what will be updated).

Step 2 — DB Update (after confirmation):
    Sets patients.phone = sheet_phone (10-digit)
    Also updates the department on their most-recent patient_visit row.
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

# ── helpers ──────────────────────────────────────────────────────────────────

def clean_phone(raw) -> str:
    if raw is None:
        return ""
    digits = re.sub(r"\D", "", str(raw).strip())
    return digits[-10:] if len(digits) >= 10 else digits


def get_conn():
    return psycopg2.connect(
        host=os.environ["DB_HOST"],
        port=int(os.environ["DB_PORT"]),
        database=os.environ["DB_NAME"],
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
    )


# ── load sheet ───────────────────────────────────────────────────────────────

def load_sheet(path: str) -> pd.DataFrame:
    xl = pd.read_excel(path, sheet_name=None)

    reg = xl["New Registartion"].copy()
    reg.columns = [c.strip() for c in reg.columns]
    reg = reg.rename(columns={
        "PatientCode": "PATCODE", "PatientName": "PATIENT_NAME",
        "PHOCELL": "SHEET_PHONE", "Department": "SHEET_DEPT", "Doctor": "SHEET_DOCTOR",
    })
    reg["SOURCE"] = "New Registration"

    billed = xl["Billed Services"].copy()
    billed.columns = [c.strip() for c in billed.columns]
    billed = billed.rename(columns={"PHOCELL": "SHEET_PHONE", "DEPTNAME": "SHEET_DEPT"})
    billed["PATIENT_NAME"] = ""
    billed["SHEET_DOCTOR"] = ""
    billed["SOURCE"] = "Billed Services"

    adm = xl["New Admission"].copy()
    adm.columns = [c.strip() for c in adm.columns]
    adm = adm[adm["PATCODE"] != "PATCODE"]
    adm = adm.rename(columns={
        "DISNAME": "PATIENT_NAME", "PHOCELL": "SHEET_PHONE",
        "DEPTNAME": "SHEET_DEPT", "ADMPRVNAME": "SHEET_DOCTOR",
    })
    adm["SOURCE"] = "New Admission"

    cols = ["PATCODE", "PATIENT_NAME", "SHEET_PHONE", "SHEET_DEPT", "SHEET_DOCTOR", "SOURCE"]
    combined = pd.concat(
        [reg[cols], billed[cols], adm[cols]], ignore_index=True
    )
    combined["PATCODE"] = combined["PATCODE"].astype(str).str.strip()
    combined = combined[
        combined["PATCODE"].notna()
        & (combined["PATCODE"] != "")
        & (combined["PATCODE"] != "nan")
    ]
    combined["SHEET_PHONE_CLEAN"] = combined["SHEET_PHONE"].apply(clean_phone)

    priority = {"New Registration": 0, "Billed Services": 1, "New Admission": 2}
    combined["_p"] = combined["SOURCE"].map(priority)
    combined = (
        combined.sort_values("_p")
        .drop_duplicates("PATCODE", keep="first")
        .drop(columns="_p")
        .reset_index(drop=True)
    )
    return combined


# ── fetch DB records ──────────────────────────────────────────────────────────

def fetch_db(patcodes: list) -> pd.DataFrame:
    conn = get_conn()
    query = """
        SELECT
            p.id::text                              AS patient_id,
            p.client_uhid                           AS patcode,
            p.name                                  AS db_name,
            COALESCE(p.phone, '')                   AS db_phone,
            COALESCE(p.secondary_phone, '')         AS db_secondary_phone,
            COALESCE(lv.department, '')             AS db_last_visit_dept,
            lv.visit_id                             AS last_visit_id
        FROM public.patients p
        LEFT JOIN LATERAL (
            SELECT pv.id AS visit_id, COALESCE(pv.department,'') AS department
            FROM public.patient_visits pv
            WHERE pv.patient_id = p.id
            ORDER BY pv.visit_date DESC NULLS LAST, pv.id DESC
            LIMIT 1
        ) lv ON true
        WHERE p.client_uhid = ANY(%(codes)s)
    """
    df = pd.read_sql(query, conn, params={"codes": patcodes})
    conn.close()
    df["DB_PHONE_CLEAN"] = df["db_phone"].apply(clean_phone)
    df["DB_SEC_CLEAN"] = df["db_secondary_phone"].apply(clean_phone)
    return df


# ── build target list ─────────────────────────────────────────────────────────

def build_targets(sheet_df: pd.DataFrame, db_df: pd.DataFrame) -> pd.DataFrame:
    merged = sheet_df.merge(db_df, left_on="PATCODE", right_on="patcode", how="inner")

    # Keep only: in DB, has phone in sheet, NO phone in DB (primary & secondary both blank)
    target = merged[
        (merged["SHEET_PHONE_CLEAN"] != "")
        & (merged["DB_PHONE_CLEAN"] == "")
        & (merged["DB_SEC_CLEAN"] == "")
    ].copy()

    target = target.reset_index(drop=True)
    return target


# ── Excel preview ─────────────────────────────────────────────────────────────

HEADER_BG   = "1F4E78"
SUBHDR_BG   = "2F75B6"
UPDATE_BG   = "E2EFDA"   # light green — will be updated
NOCHANGE_BG = "FFFFFF"
WARN_BG     = "FFF2CC"   # light yellow — dept will change


def _border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _cell(ws, row, col, value="", bg=None, bold=False, color="000000", center=False):
    c = ws.cell(row=row, column=col, value=value)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.font = Font(name="Calibri", size=10, bold=bold, color=color)
    c.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center", wrap_text=True
    )
    c.border = _border()
    return c


def write_preview_excel(target: pd.DataFrame, out_path: str):
    wb = Workbook()

    # ── Summary tab ──────────────────────────────────────────────────────────
    ws_s = wb.active
    ws_s.title = "Summary"

    dept_changes = target[
        target["SHEET_DEPT"].str.strip().str.lower()
        != target["db_last_visit_dept"].str.strip().str.lower()
    ]
    phone_only = len(target) - len(dept_changes)

    ws_s.merge_cells("A1:D1")
    _cell(ws_s, 1, 1,
          "Phone & Department Update Preview — Daily Data 02-Jun-2026",
          bg=HEADER_BG, bold=True, color="FFFFFF", center=True)
    ws_s.row_dimensions[1].height = 28

    summary_rows = [
        ("Total patients to update", len(target)),
        ("Phone update only (dept already matches)", phone_only),
        ("Phone + Department update", len(dept_changes)),
    ]
    _cell(ws_s, 3, 1, "Description", bg=SUBHDR_BG, bold=True, color="FFFFFF", center=True)
    _cell(ws_s, 3, 2, "Count",       bg=SUBHDR_BG, bold=True, color="FFFFFF", center=True)

    for ri, (label, cnt) in enumerate(summary_rows, start=4):
        _cell(ws_s, ri, 1, label, bg=UPDATE_BG if ri == 4 else NOCHANGE_BG)
        _cell(ws_s, ri, 2, cnt, bg=UPDATE_BG if ri == 4 else NOCHANGE_BG, center=True)

    _cell(ws_s, 7, 1, "Green rows = phone will be updated",  bg=UPDATE_BG)
    _cell(ws_s, 8, 1, "Yellow rows = phone + dept both will be updated", bg=WARN_BG)

    ws_s.column_dimensions["A"].width = 50
    ws_s.column_dimensions["B"].width = 12

    # ── Detail tab ───────────────────────────────────────────────────────────
    ws_d = wb.create_sheet("Update Preview")

    headers = [
        "Client UHID (PATCODE)",
        "Name in DB",
        "Name in Sheet",
        "Source Sheet",
        "Sheet Department",
        "DB Last Visit Dept",
        "Dept Will Change?",
        "Sheet Doctor",
        "Sheet Phone (raw)",
        "Sheet Phone (10-digit) → will update DB",
        "DB Phone (current — blank)",
        "DB Secondary Phone (current)",
        "Patient ID (DB)",
    ]

    for ci, h in enumerate(headers, 1):
        _cell(ws_d, 1, ci, h, bg=HEADER_BG, bold=True, color="FFFFFF", center=True)
    ws_d.row_dimensions[1].height = 36

    for ri, (_, row) in enumerate(target.iterrows(), start=2):
        sheet_dept = str(row.get("SHEET_DEPT", "") or "").strip()
        db_dept    = str(row.get("db_last_visit_dept", "") or "").strip()
        dept_changed = sheet_dept.lower() != db_dept.lower()
        row_bg = WARN_BG if dept_changed else UPDATE_BG

        values = [
            str(row["PATCODE"]),
            str(row.get("db_name", "") or "").strip(),
            str(row.get("PATIENT_NAME", "") or "").strip(),
            str(row.get("SOURCE", "")),
            sheet_dept,
            db_dept,
            "YES" if dept_changed else "No",
            str(row.get("SHEET_DOCTOR", "") or "").strip(),
            str(row.get("SHEET_PHONE", "") or "").strip(),
            str(row["SHEET_PHONE_CLEAN"]),
            str(row.get("db_phone", "") or "").strip(),
            str(row.get("db_secondary_phone", "") or "").strip(),
            str(row.get("patient_id", "")),
        ]

        for ci, val in enumerate(values, 1):
            center_cols = {1, 4, 6, 7, 10, 11, 12}
            _cell(ws_d, ri, ci, val, bg=row_bg,
                  center=(ci in center_cols))

        ws_d.row_dimensions[ri].height = 18

    col_widths = [18, 26, 26, 18, 28, 28, 16, 34, 18, 30, 20, 22, 38]
    for ci, w in enumerate(col_widths, 1):
        ws_d.column_dimensions[get_column_letter(ci)].width = w

    ws_d.freeze_panes = "A2"

    wb.save(out_path)
    print(f"Preview saved → {out_path}")
    print(f"  Total to update : {len(target)}")
    print(f"  Dept will change: {len(dept_changes)}")


# ── DB update ─────────────────────────────────────────────────────────────────

def run_db_update(target: pd.DataFrame, dry_run: bool = False):
    conn = get_conn()
    cur = conn.cursor()

    phone_updated = 0
    dept_updated  = 0
    errors        = []

    for _, row in target.iterrows():
        patcode   = row["PATCODE"]
        new_phone = row["SHEET_PHONE_CLEAN"]
        patient_id = row["patient_id"]
        sheet_dept = str(row.get("SHEET_DEPT", "") or "").strip()
        db_dept    = str(row.get("db_last_visit_dept", "") or "").strip()
        last_visit_id = row.get("last_visit_id")

        try:
            # Update phone on patients table
            if not dry_run:
                cur.execute(
                    "UPDATE public.patients SET phone = %s, updated_at = NOW() WHERE id = %s",
                    (new_phone, patient_id),
                )
            phone_updated += 1

            # Update department on last patient_visit if different
            if (
                sheet_dept
                and last_visit_id
                and sheet_dept.lower() != db_dept.lower()
            ):
                if not dry_run:
                    cur.execute(
                        "UPDATE public.patient_visits SET department = %s WHERE id = %s",
                        (sheet_dept, last_visit_id),
                    )
                dept_updated += 1

        except Exception as e:
            errors.append((patcode, str(e)))
            print(f"  ERROR for {patcode}: {e}")

    if not dry_run:
        conn.commit()
        print("DB committed.")
    else:
        print("[DRY RUN — no changes written to DB]")

    conn.close()

    print(f"\n  Phone updates : {phone_updated}")
    print(f"  Dept  updates : {dept_updated}")
    if errors:
        print(f"  Errors        : {len(errors)}")
        for e in errors:
            print(f"    {e}")


# ── main ──────────────────────────────────────────────────────────────────────

def main():
    sheet_path   = "Daily Data_02-06-2026.xlsx"
    preview_path = "Phone_Update_Preview_02-Jun-2026.xlsx"

    print("Loading sheet...")
    sheet_df = load_sheet(sheet_path)

    print("Fetching DB records...")
    db_df = fetch_db(sheet_df["PATCODE"].tolist())

    print("Building target list...")
    target = build_targets(sheet_df, db_df)
    print(f"  Patients to update: {len(target)}")

    print("\nWriting preview Excel...")
    write_preview_excel(target, preview_path)

    print("\n" + "="*60)
    ans = input("Proceed with DB update? (yes/no): ").strip().lower()
    if ans == "yes":
        print("Running DB update...")
        run_db_update(target, dry_run=False)
        print("\nDone.")
    else:
        print("Aborted — no changes made to DB.")


if __name__ == "__main__":
    main()
