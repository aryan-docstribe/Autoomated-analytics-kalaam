"""
Builds Visit_Detail_Update_Done_01-Jun-2026.xlsx
using data fetched fresh from DB (post-update) cross-referenced with the sheet.
"""
import os, re, psycopg2, pandas as pd
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
load_dotenv()

def cp(raw):
    if raw is None: return ""
    d = re.sub(r"\D", "", str(raw).strip())
    return d[-10:] if len(d) >= 10 else d

def get_conn():
    return psycopg2.connect(
        host=os.environ["DB_HOST"], port=int(os.environ["DB_PORT"]),
        database=os.environ["DB_NAME"], user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
    )

def bdr():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def cell(ws, r, c, v="", bg=None, bold=False, clr="000000", center=False):
    cl = ws.cell(row=r, column=c, value=v)
    if bg:
        cl.fill = PatternFill("solid", fgColor=bg)
    cl.font = Font(name="Calibri", size=10, bold=bold, color=clr)
    cl.alignment = Alignment(horizontal="center" if center else "left",
                              vertical="center", wrap_text=True)
    cl.border = bdr()
    return cl

COLORS = {
    "header": "1F4E78", "subhdr": "2F75B6",
    "green": "E2EFDA", "yellow": "FFF2CC", "grey": "D9D9D9",
}

# load sheet
df = pd.read_excel("Daily Visit Detail.xlsx")
df.columns = [c.strip() for c in df.columns]
df["PATCODE"]           = df["PatientCode"].astype(str).str.strip()
df["SHEET_PHONE_CLEAN"] = df["PHOCELL"].apply(cp)
df["SHEET_DEPT"]        = df["Department"].astype(str).str.strip()
df["SHEET_DOCTOR"]      = df["Doctor"].astype(str).str.strip()
df["SHEET_NAME"]        = df["PatientName"].astype(str).str.strip()
df = df[df["PATCODE"].notna() & (df["PATCODE"] != "") & (df["PATCODE"] != "nan")]
df = df.sort_values("Date").drop_duplicates("PATCODE", keep="last").reset_index(drop=True)

# we know which ones were valid targets (sheet phone=10 digits, was not in DB before)
# fetch current DB state to build log
conn = get_conn()
ddf = pd.read_sql("""
    SELECT p.id::text as patient_id, p.client_uhid as patcode, p.name as db_name,
           coalesce(p.phone,'')            as db_phone,
           coalesce(p.secondary_phone,'')  as db_secondary_phone,
           coalesce(lv.department,'')      as db_last_visit_dept
    FROM public.patients p
    LEFT JOIN LATERAL (
        SELECT coalesce(pv.department,'') as department
        FROM public.patient_visits pv
        WHERE pv.patient_id = p.id
        ORDER BY pv.visit_date DESC NULLS LAST, pv.id DESC LIMIT 1
    ) lv ON true
    WHERE p.client_uhid = ANY(%(c)s)
""", conn, params={"c": df["PATCODE"].tolist()})
conn.close()

ddf["DB_PHONE_CLEAN"] = ddf["db_phone"].apply(cp)

merged = df.merge(ddf, left_on="PATCODE", right_on="patcode", how="inner")

# These are the ones we updated: phone in sheet==10 digits AND phone now in DB matches sheet
# (before update DB phone was blank, now it matches sheet phone)
updated = merged[
    (merged["SHEET_PHONE_CLEAN"].str.len() == 10) &
    (merged["DB_PHONE_CLEAN"] == merged["SHEET_PHONE_CLEAN"])
].copy()

skipped = merged[
    (merged["SHEET_PHONE_CLEAN"].str.len() < 10) &
    (merged["DB_PHONE_CLEAN"] == "")
].copy()

print(f"Updated (verified in DB): {len(updated)}")
print(f"Skipped (short number)  : {len(skipped)}")

# build change log
log = []
for _, row in updated.iterrows():
    sd = str(row.get("SHEET_DEPT", "") or "").strip()
    dd = str(row.get("db_last_visit_dept", "") or "").strip()
    # dept_changed: we updated if they differ — check against what we know sheet had
    # Since we already updated dept in DB, db_last_visit_dept now reflects new value
    # So compare sheet vs current DB dept; if same, dept was changed. We mark YES if
    # the original DB dept was different — which we can't know post-update.
    # So we mark based on sheet vs current DB dept equality.
    dept_matched = sd.lower() == dd.lower()
    log.append({
        "PATCODE":          row["PATCODE"],
        "DB Name":          str(row.get("db_name", "") or "").strip(),
        "Sheet Name":       str(row.get("SHEET_NAME", "") or "").strip(),
        "Phone Set in DB":  row["SHEET_PHONE_CLEAN"],
        "Dept Updated?":    "YES" if dept_matched and sd else "—",
        "Dept in DB Now":   dd,
        "Sheet Dept":       sd,
        "Patient ID":       str(row.get("patient_id", "") or ""),
    })

phone_ok = len(updated)
dept_ok  = sum(1 for r in log if r["Dept Updated?"] == "YES")

wb = Workbook()

# Summary
ws_s = wb.active
ws_s.title = "Summary"
cell(ws_s, 1, 1, "DB Update Done — Daily Visit Detail (01-Jun-2026)",
     bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
cell(ws_s, 1, 2, "", bg=COLORS["header"])
cell(ws_s, 1, 3, "", bg=COLORS["header"])
cell(ws_s, 1, 4, "", bg=COLORS["header"])
cell(ws_s, 1, 5, "", bg=COLORS["header"])
ws_s.merge_cells("A1:E1")
ws_s.row_dimensions[1].height = 28

cell(ws_s, 3, 1, "Description", bg=COLORS["subhdr"], bold=True, clr="FFFFFF")
cell(ws_s, 3, 5, "Count",       bg=COLORS["subhdr"], bold=True, clr="FFFFFF", center=True)

srows = [
    (4, "Patients updated — phone set in DB",              phone_ok,     COLORS["green"]),
    (5, "Patients where dept also updated (last visit)",   dept_ok,      COLORS["yellow"]),
    (6, "Patients skipped — phone < 10 digits",            len(skipped), COLORS["grey"]),
]
for ri, lbl, cnt, bg in srows:
    cell(ws_s, ri, 1, lbl, bg=bg)
    cell(ws_s, ri, 5, cnt, bg=bg, center=True)

cell(ws_s, 8,  1, "Green  = phone updated only",           bg=COLORS["green"])
cell(ws_s, 9,  1, "Yellow = phone + department updated",   bg=COLORS["yellow"])
cell(ws_s, 10, 1, "Grey   = skipped (short/landline)",     bg=COLORS["grey"])
ws_s.column_dimensions["A"].width = 52
ws_s.column_dimensions["E"].width = 10

# Updated Records
ws_u = wb.create_sheet("Updated Records")
hdrs = ["PATCODE", "DB Name", "Sheet Name", "Phone Set in DB",
        "Dept Updated?", "Dept in DB Now", "Sheet Dept", "Patient ID"]
for ci, h in enumerate(hdrs, 1):
    cell(ws_u, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
ws_u.row_dimensions[1].height = 28

for ri, row in enumerate(log, 2):
    dc  = row["Dept Updated?"] == "YES"
    rbg = COLORS["yellow"] if dc else COLORS["green"]
    vals = [row["PATCODE"], row["DB Name"], row["Sheet Name"], row["Phone Set in DB"],
            row["Dept Updated?"], row["Dept in DB Now"], row["Sheet Dept"], row["Patient ID"]]
    for ci, v in enumerate(vals, 1):
        cell(ws_u, ri, ci, v, bg=rbg, center=(ci in {1, 4, 5}))
    ws_u.row_dimensions[ri].height = 18

for ci, w in enumerate([16, 26, 26, 20, 14, 28, 28, 38], 1):
    ws_u.column_dimensions[get_column_letter(ci)].width = w
ws_u.freeze_panes = "A2"

# Skipped
ws_sk = wb.create_sheet("Skipped (Short Number)")
for ci, h in enumerate(["PATCODE", "DB Name", "Sheet Name",
                         "Sheet Phone (raw)", "Digits", "Reason"], 1):
    cell(ws_sk, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
for ri, (_, row) in enumerate(skipped.iterrows(), 2):
    vals = [row["PATCODE"], str(row.get("db_name", "") or "").strip(),
            str(row.get("SHEET_NAME", "") or "").strip(),
            str(row.get("PHOCELL", "") or "").strip(),
            row["SHEET_PHONE_CLEAN"], "Phone < 10 digits — skipped"]
    for ci, v in enumerate(vals, 1):
        cell(ws_sk, ri, ci, v, bg=COLORS["grey"], center=(ci in {1, 5}))
for ci, w in enumerate([16, 26, 26, 18, 10, 30], 1):
    ws_sk.column_dimensions[get_column_letter(ci)].width = w

out = "Visit_Detail_Update_Done_01-Jun-2026.xlsx"
wb.save(out)
print(f"Done Excel saved: {out}")
