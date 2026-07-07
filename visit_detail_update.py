"""
Daily Visit Detail — Phone & Department Review + DB Update

Step 1: Generate review Excel showing all changes that will happen
Step 2: On confirmation, update DB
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


def cp(raw):
    if raw is None:
        return ""
    d = re.sub(r"\D", "", str(raw).strip())
    return d[-10:] if len(d) >= 10 else d


def get_conn():
    return psycopg2.connect(
        host=os.environ["DB_HOST"], port=int(os.environ["DB_PORT"]),
        database=os.environ["DB_NAME"], user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
    )


# ── load sheet ────────────────────────────────────────────────────────────────

def load_sheet(path="Daily Visit Detail.xlsx") -> pd.DataFrame:
    df = pd.read_excel(path)
    df.columns = [c.strip() for c in df.columns]
    df["PATCODE"]           = df["PatientCode"].astype(str).str.strip()
    df["SHEET_PHONE_CLEAN"] = df["PHOCELL"].apply(cp)
    df["SHEET_DEPT"]        = df["Department"].astype(str).str.strip()
    df["SHEET_DOCTOR"]      = df["Doctor"].astype(str).str.strip()
    df["SHEET_NAME"]        = df["PatientName"].astype(str).str.strip()
    df = df[df["PATCODE"].notna() & (df["PATCODE"] != "") & (df["PATCODE"] != "nan")]
    # one row per PATCODE — keep latest date
    df = (df.sort_values("Date")
            .drop_duplicates("PATCODE", keep="last")
            .reset_index(drop=True))
    return df


# ── fetch DB ──────────────────────────────────────────────────────────────────

def fetch_db(patcodes: list) -> pd.DataFrame:
    conn = get_conn()
    df = pd.read_sql("""
        SELECT p.id::text                     AS patient_id,
               p.client_uhid                  AS patcode,
               p.name                         AS db_name,
               coalesce(p.phone,'')           AS db_phone,
               coalesce(p.secondary_phone,'') AS db_secondary_phone,
               coalesce(lv.department,'')     AS db_last_visit_dept,
               lv.visit_id                    AS last_visit_id
        FROM public.patients p
        LEFT JOIN LATERAL (
            SELECT pv.id AS visit_id,
                   coalesce(pv.department,'') AS department
            FROM public.patient_visits pv
            WHERE pv.patient_id = p.id
            ORDER BY pv.visit_date DESC NULLS LAST, pv.id DESC
            LIMIT 1
        ) lv ON true
        WHERE p.client_uhid = ANY(%(c)s)
    """, conn, params={"c": patcodes})
    conn.close()
    df["DB_PHONE_CLEAN"] = df["db_phone"].apply(cp)
    df["DB_SEC_CLEAN"]   = df["db_secondary_phone"].apply(cp)
    return df


# ── classify each patient ─────────────────────────────────────────────────────

def classify(row):
    in_db = pd.notna(row.get("patcode"))
    sp = row["SHEET_PHONE_CLEAN"]
    dp = row.get("DB_PHONE_CLEAN", "") or ""
    ds = row.get("DB_SEC_CLEAN",   "") or ""
    if not in_db:           return "PATCODE NOT IN DB"
    if not sp:              return "NO PHONE IN SHEET"
    if not dp and not ds:   return "NO PHONE IN DB"
    if sp == dp or sp == ds: return "MATCH"
    return "PHONE MISMATCH"


# ── Excel helpers ─────────────────────────────────────────────────────────────

def bdr():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def cell(ws, r, c, v="", bg=None, bold=False, clr="000000", center=False):
    cl = ws.cell(row=r, column=c, value=v)
    if bg:
        cl.fill = PatternFill("solid", fgColor=bg)
    cl.font = Font(name="Calibri", size=10, bold=bold, color=clr)
    cl.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center", wrap_text=True,
    )
    cl.border = bdr()
    return cl


COLORS = {
    "header":    "1F4E78",
    "subhdr":    "2F75B6",
    "green":     "E2EFDA",   # phone update only
    "yellow":    "FFF2CC",   # phone + dept update
    "orange":    "FCE4D6",   # phone mismatch (will NOT auto-update)
    "grey":      "D9D9D9",   # skipped / not in DB
    "white":     "FFFFFF",
    "match_bg":  "F2F2F2",
}


# ── Build review Excel ────────────────────────────────────────────────────────

def write_review_excel(merged: pd.DataFrame, out_path: str):
    wb = Workbook()

    # ── tab 1: Summary ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Summary"

    ws.merge_cells("A1:E1")
    cell(ws, 1, 1,
         "Daily Visit Detail — Phone & Dept Review (01-Jun-2026)",
         bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    ws.row_dimensions[1].height = 28

    no_phone_all = merged[merged["Status"] == "NO PHONE IN DB"]
    no_phone_valid   = no_phone_all[no_phone_all["SHEET_PHONE_CLEAN"].str.len() == 10]
    no_phone_short   = no_phone_all[no_phone_all["SHEET_PHONE_CLEAN"].str.len() < 10]
    no_phone_dept_chg = no_phone_valid[
        no_phone_valid["SHEET_DEPT"].str.lower() != no_phone_valid["db_last_visit_dept"].str.lower()
    ]
    mismatches = merged[merged["Status"] == "PHONE MISMATCH"]

    total = len(merged)
    summary = [
        ("Total unique PATCODEs in sheet",                     total,                       COLORS["white"]),
        ("MATCH — phone same in sheet & DB",                   int((merged["Status"]=="MATCH").sum()),  COLORS["match_bg"]),
        ("PHONE MISMATCH — wrong number in DB",                len(mismatches),             COLORS["orange"]),
        ("NO PHONE IN DB — will update (10-digit)",            len(no_phone_valid),         COLORS["green"]),
        ("  of which dept also changes",                       len(no_phone_dept_chg),      COLORS["yellow"]),
        ("NO PHONE IN DB — skipped (short/landline number)",   len(no_phone_short),         COLORS["grey"]),
        ("NO PHONE IN SHEET",                                  int((merged["Status"]=="NO PHONE IN SHEET").sum()), COLORS["grey"]),
        ("PATCODE NOT IN DB",                                  int((merged["Status"]=="PATCODE NOT IN DB").sum()), COLORS["grey"]),
    ]

    for ci, h in enumerate(["Description", "", "", "", "Count"], 1):
        cell(ws, 3, ci, h, bg=COLORS["subhdr"], bold=True, clr="FFFFFF", center=(ci == 5))
    ws.merge_cells("A3:D3")

    for ri, (lbl, cnt, bg) in enumerate(summary, start=4):
        ws.merge_cells(f"A{ri}:D{ri}")
        cell(ws, ri, 1, lbl, bg=bg)
        cell(ws, ri, 5, cnt, bg=bg, center=True)

    legend_start = 4 + len(summary) + 1
    ws.merge_cells(f"A{legend_start}:E{legend_start}")
    cell(ws, legend_start, 1, "Legend:", bold=True)
    legends = [
        ("Green  = phone will be set in DB (was blank)",        COLORS["green"]),
        ("Yellow = phone + department both will be updated",     COLORS["yellow"]),
        ("Orange = phone mismatch — shown for review, NOT auto-updated", COLORS["orange"]),
        ("Grey   = skipped / not in DB",                        COLORS["grey"]),
    ]
    for i, (lbl, bg) in enumerate(legends, start=legend_start + 1):
        ws.merge_cells(f"A{i}:E{i}")
        cell(ws, i, 1, lbl, bg=bg)

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["E"].width = 10

    # ── tab 2: Will Update (NO PHONE IN DB, valid 10-digit) ─────────────────
    ws_u = wb.create_sheet("Will Update")
    hdrs = [
        "PATCODE", "DB Name", "Sheet Name", "Sheet Dept",
        "DB Last Visit Dept", "Dept Will Change?", "Sheet Doctor",
        "Sheet Phone (raw)", "Phone to Set in DB (10-digit)",
        "DB Phone (current blank)", "Patient ID",
    ]
    for ci, h in enumerate(hdrs, 1):
        cell(ws_u, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    ws_u.row_dimensions[1].height = 36

    for ri, (_, row) in enumerate(no_phone_valid.iterrows(), start=2):
        sd = str(row.get("SHEET_DEPT", "") or "").strip()
        dd = str(row.get("db_last_visit_dept", "") or "").strip()
        dc = sd.lower() != dd.lower()
        rbg = COLORS["yellow"] if dc else COLORS["green"]
        vals = [
            row["PATCODE"], str(row.get("db_name","") or "").strip(),
            str(row.get("SHEET_NAME","") or "").strip(), sd, dd,
            "YES" if dc else "No",
            str(row.get("SHEET_DOCTOR","") or "").strip(),
            str(row.get("PHOCELL","") or "").strip(),
            row["SHEET_PHONE_CLEAN"],
            str(row.get("db_phone","") or "").strip(),
            str(row.get("patient_id","") or ""),
        ]
        for ci, v in enumerate(vals, 1):
            cell(ws_u, ri, ci, v, bg=rbg, center=(ci in {1, 6, 9, 10}))
        ws_u.row_dimensions[ri].height = 18

    for ci, w in enumerate([16, 26, 26, 26, 26, 14, 34, 18, 26, 20, 38], 1):
        ws_u.column_dimensions[get_column_letter(ci)].width = w
    ws_u.freeze_panes = "A2"

    # ── tab 3: Phone Mismatch (info only) ────────────────────────────────────
    ws_m = wb.create_sheet("Phone Mismatch (Review)")
    m_hdrs = [
        "PATCODE", "DB Name", "Sheet Name", "Sheet Dept",
        "DB Last Visit Dept", "Sheet Doctor",
        "Sheet Phone (10-digit)", "DB Phone (current)",
        "DB Secondary Phone", "Note", "Patient ID",
    ]
    for ci, h in enumerate(m_hdrs, 1):
        cell(ws_m, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    ws_m.row_dimensions[1].height = 30

    for ri, (_, row) in enumerate(mismatches.iterrows(), start=2):
        vals = [
            row["PATCODE"],
            str(row.get("db_name","") or "").strip(),
            str(row.get("SHEET_NAME","") or "").strip(),
            str(row.get("SHEET_DEPT","") or "").strip(),
            str(row.get("db_last_visit_dept","") or "").strip(),
            str(row.get("SHEET_DOCTOR","") or "").strip(),
            row["SHEET_PHONE_CLEAN"],
            str(row.get("db_phone","") or "").strip(),
            str(row.get("db_secondary_phone","") or "").strip(),
            "Manual review needed",
            str(row.get("patient_id","") or ""),
        ]
        for ci, v in enumerate(vals, 1):
            cell(ws_m, ri, ci, v, bg=COLORS["orange"], center=(ci in {1, 7, 8, 9}))
        ws_m.row_dimensions[ri].height = 18

    for ci, w in enumerate([16, 26, 26, 26, 26, 34, 22, 20, 20, 22, 38], 1):
        ws_m.column_dimensions[get_column_letter(ci)].width = w
    ws_m.freeze_panes = "A2"

    # ── tab 4: Skipped ────────────────────────────────────────────────────────
    ws_sk = wb.create_sheet("Skipped (Short Number)")
    sk_hdrs = ["PATCODE", "DB Name", "Sheet Name", "Sheet Phone (raw)", "Digits", "Reason"]
    for ci, h in enumerate(sk_hdrs, 1):
        cell(ws_sk, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    for ri, (_, row) in enumerate(no_phone_short.iterrows(), start=2):
        vals = [
            row["PATCODE"], str(row.get("db_name","") or "").strip(),
            str(row.get("SHEET_NAME","") or "").strip(),
            str(row.get("PHOCELL","") or "").strip(),
            row["SHEET_PHONE_CLEAN"], "Phone < 10 digits — skipped",
        ]
        for ci, v in enumerate(vals, 1):
            cell(ws_sk, ri, ci, v, bg=COLORS["grey"], center=(ci in {1, 5}))
    for ci, w in enumerate([16, 26, 26, 18, 10, 30], 1):
        ws_sk.column_dimensions[get_column_letter(ci)].width = w
    ws_sk.freeze_panes = "A2"

    wb.save(out_path)
    print(f"Review Excel saved → {out_path}")
    print(f"  Will update (phone)    : {len(no_phone_valid)}")
    print(f"  Will update (dept too) : {len(no_phone_dept_chg)}")
    print(f"  Mismatch (review only) : {len(mismatches)}")
    print(f"  Skipped (short number) : {len(no_phone_short)}")


# ── DB update ─────────────────────────────────────────────────────────────────

def run_db_update(merged: pd.DataFrame):
    no_phone_valid = merged[
        (merged["Status"] == "NO PHONE IN DB") &
        (merged["SHEET_PHONE_CLEAN"].str.len() == 10)
    ].copy()

    conn = get_conn()
    cur  = conn.cursor()
    phone_updated = 0
    dept_updated  = 0
    errors        = []
    change_log    = []

    for _, row in no_phone_valid.iterrows():
        new_phone = row["SHEET_PHONE_CLEAN"]
        pid       = row["patient_id"]
        sd        = str(row.get("SHEET_DEPT", "") or "").strip()
        dd        = str(row.get("db_last_visit_dept", "") or "").strip()
        vid       = row.get("last_visit_id")
        dept_changed = bool(sd and vid and sd.lower() != dd.lower())

        try:
            cur.execute(
                "UPDATE public.patients SET phone = %s, updated_at = NOW() WHERE id = %s",
                (new_phone, pid),
            )
            phone_updated += 1

            if dept_changed:
                cur.execute(
                    "UPDATE public.patient_visits SET department = %s WHERE id = %s",
                    (sd, vid),
                )
                dept_updated += 1

            change_log.append({
                "PATCODE":          row["PATCODE"],
                "DB Name":          str(row.get("db_name", "") or "").strip(),
                "Sheet Name":       str(row.get("SHEET_NAME", "") or "").strip(),
                "Phone Set in DB":  new_phone,
                "Dept Changed?":    "YES" if dept_changed else "No",
                "Old Dept (DB)":    dd,
                "New Dept (Sheet)": sd if dept_changed else dd,
                "Patient ID":       pid,
            })

        except Exception as e:
            errors.append((row["PATCODE"], str(e)))
            print(f"ERROR {row['PATCODE']}: {e}")

    conn.commit()
    conn.close()

    print(f"\nPhone updates committed : {phone_updated}")
    print(f"Dept  updates committed : {dept_updated}")
    if errors:
        print("Errors:", errors)

    return change_log


def write_done_excel(change_log: list, skipped_df: pd.DataFrame, out_path: str):
    wb = Workbook()

    def bdr_():
        s = Side(style="thin", color="BFBFBF")
        return Border(left=s, right=s, top=s, bottom=s)

    def cell_(ws, r, c, v="", bg=None, bold=False, clr="000000", center=False):
        cl = ws.cell(row=r, column=c, value=v)
        if bg:
            cl.fill = PatternFill("solid", fgColor=bg)
        cl.font = Font(name="Calibri", size=10, bold=bold, color=clr)
        cl.alignment = Alignment(
            horizontal="center" if center else "left",
            vertical="center", wrap_text=True,
        )
        cl.border = bdr_()
        return cl

    # Summary
    ws_s = wb.active
    ws_s.title = "Summary"
    ws_s.merge_cells("A1:E1")
    cell_(ws_s, 1, 1, "DB Update Done — Daily Visit Detail (01-Jun-2026)",
          bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    ws_s.row_dimensions[1].height = 28

    dept_cnt = sum(1 for r in change_log if r["Dept Changed?"] == "YES")
    for ci, h in enumerate(["Description", "", "", "", "Count"], 1):
        cell_(ws_s, 3, ci, h, bg=COLORS["subhdr"], bold=True, clr="FFFFFF", center=(ci == 5))
    ws_s.merge_cells("A3:D3")

    srows = [
        ("Patients updated — phone set in DB",             len(change_log),     COLORS["green"]),
        ("Patients where dept also updated (last visit)",  dept_cnt,            COLORS["yellow"]),
        ("Patients skipped — phone < 10 digits",           len(skipped_df),     COLORS["grey"]),
    ]
    for ri, (lbl, cnt, bg) in enumerate(srows, start=4):
        ws_s.merge_cells(f"A{ri}:D{ri}")
        cell_(ws_s, ri, 1, lbl, bg=bg)
        cell_(ws_s, ri, 5, cnt, bg=bg, center=True)

    ws_s.column_dimensions["A"].width = 52
    ws_s.column_dimensions["E"].width = 10

    # Updated records
    ws_u = wb.create_sheet("Updated Records")
    hdrs = ["PATCODE", "DB Name", "Sheet Name", "Phone Set in DB",
            "Dept Changed?", "Old Dept (DB)", "New Dept (Sheet)", "Patient ID"]
    for ci, h in enumerate(hdrs, 1):
        cell_(ws_u, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    ws_u.row_dimensions[1].height = 28
    for ri, row in enumerate(change_log, start=2):
        dc  = row["Dept Changed?"] == "YES"
        rbg = COLORS["yellow"] if dc else COLORS["green"]
        vals = [row["PATCODE"], row["DB Name"], row["Sheet Name"], row["Phone Set in DB"],
                row["Dept Changed?"], row["Old Dept (DB)"], row["New Dept (Sheet)"], row["Patient ID"]]
        for ci, v in enumerate(vals, 1):
            cell_(ws_u, ri, ci, v, bg=rbg, center=(ci in {1, 4, 5}))
        ws_u.row_dimensions[ri].height = 18
    for ci, w in enumerate([16, 26, 26, 20, 14, 28, 28, 38], 1):
        ws_u.column_dimensions[get_column_letter(ci)].width = w
    ws_u.freeze_panes = "A2"

    # Skipped
    ws_sk = wb.create_sheet("Skipped (Short Number)")
    sk_h = ["PATCODE", "DB Name", "Sheet Name", "Sheet Phone (raw)", "Digits", "Reason"]
    for ci, h in enumerate(sk_h, 1):
        cell_(ws_sk, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
    for ri, (_, row) in enumerate(skipped_df.iterrows(), start=2):
        vals = [row["PATCODE"], str(row.get("db_name","") or "").strip(),
                str(row.get("SHEET_NAME","") or "").strip(),
                str(row.get("PHOCELL","") or "").strip(),
                row["SHEET_PHONE_CLEAN"], "Phone < 10 digits — skipped"]
        for ci, v in enumerate(vals, 1):
            cell_(ws_sk, ri, ci, v, bg=COLORS["grey"], center=(ci in {1, 5}))
    for ci, w in enumerate([16, 26, 26, 18, 10, 30], 1):
        ws_sk.column_dimensions[get_column_letter(ci)].width = w

    wb.save(out_path)
    print(f"Done Excel saved → {out_path}")


# ── main ──────────────────────────────────────────────────────────────────────

def main():
    print("Loading Daily Visit Detail sheet...")
    sheet_df = load_sheet("Daily Visit Detail.xlsx")
    print(f"  Unique PATCODEs: {len(sheet_df)}")

    print("Fetching DB records...")
    db_df = fetch_db(sheet_df["PATCODE"].tolist())
    print(f"  Found in DB: {len(db_df)}")

    merged = sheet_df.merge(db_df, left_on="PATCODE", right_on="patcode", how="left")
    merged["Status"] = merged.apply(classify, axis=1)

    vc = merged["Status"].value_counts()
    print("\n=== STATUS BREAKDOWN ===")
    for s, c in vc.items():
        print(f"  {s:<45} {c:>4}  ({c/len(merged)*100:.1f}%)")

    print("\nWriting review Excel...")
    write_review_excel(merged, "Visit_Detail_Review_01-Jun-2026.xlsx")

    print("\n" + "=" * 60)
    ans = input("Proceed with DB update? (yes/no): ").strip().lower()
    if ans != "yes":
        print("Aborted — no changes made.")
        return

    print("\nRunning DB update...")
    skipped = merged[
        (merged["Status"] == "NO PHONE IN DB") &
        (merged["SHEET_PHONE_CLEAN"].str.len() < 10)
    ].copy()
    change_log = run_db_update(merged)
    write_done_excel(change_log, skipped, "Visit_Detail_Update_Done_01-Jun-2026.xlsx")
    print("\nAll done.")


if __name__ == "__main__":
    main()
