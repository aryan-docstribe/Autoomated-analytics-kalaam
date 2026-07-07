"""
Runs DB update for Daily Visit Detail:
  - Sets phone on patients where DB phone is blank and sheet has valid 10-digit number
  - Updates department on last visit row where it differs
  - Generates Visit_Detail_Update_Done_01-Jun-2026.xlsx with full change log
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
    "green": "E2EFDA", "yellow": "FFF2CC",
    "grey": "D9D9D9",
}

# ── load sheet ────────────────────────────────────────────────────────────────
df = pd.read_excel("Daily Visit Detail.xlsx")
df.columns = [c.strip() for c in df.columns]
df["PATCODE"]           = df["PatientCode"].astype(str).str.strip()
df["SHEET_PHONE_CLEAN"] = df["PHOCELL"].apply(cp)
df["SHEET_DEPT"]        = df["Department"].astype(str).str.strip()
df["SHEET_DOCTOR"]      = df["Doctor"].astype(str).str.strip()
df["SHEET_NAME"]        = df["PatientName"].astype(str).str.strip()
df = df[df["PATCODE"].notna() & (df["PATCODE"] != "") & (df["PATCODE"] != "nan")]
df = df.sort_values("Date").drop_duplicates("PATCODE", keep="last").reset_index(drop=True)

# ── fetch DB ──────────────────────────────────────────────────────────────────
conn = get_conn()
ddf = pd.read_sql("""
    SELECT p.id::text as patient_id, p.client_uhid as patcode, p.name as db_name,
           coalesce(p.phone,'')            as db_phone,
           coalesce(p.secondary_phone,'')  as db_secondary_phone,
           coalesce(lv.department,'')      as db_last_visit_dept,
           lv.visit_id                     as last_visit_id
    FROM public.patients p
    LEFT JOIN LATERAL (
        SELECT pv.id as visit_id, coalesce(pv.department,'') as department
        FROM public.patient_visits pv
        WHERE pv.patient_id = p.id
        ORDER BY pv.visit_date DESC NULLS LAST, pv.id DESC LIMIT 1
    ) lv ON true
    WHERE p.client_uhid = ANY(%(c)s)
""", conn, params={"c": df["PATCODE"].tolist()})
conn.close()

ddf["DB_PHONE_CLEAN"] = ddf["db_phone"].apply(cp)
ddf["DB_SEC_CLEAN"]   = ddf["db_secondary_phone"].apply(cp)

merged = df.merge(ddf, left_on="PATCODE", right_on="patcode", how="left")

def classify(row):
    in_db = pd.notna(row.get("patcode"))
    sp = row["SHEET_PHONE_CLEAN"]
    dp = row.get("DB_PHONE_CLEAN", "") or ""
    ds = row.get("DB_SEC_CLEAN",   "") or ""
    if not in_db:            return "PATCODE NOT IN DB"
    if not sp:               return "NO PHONE IN SHEET"
    if not dp and not ds:    return "NO PHONE IN DB"
    if sp == dp or sp == ds: return "MATCH"
    return "PHONE MISMATCH"

merged["Status"] = merged.apply(classify, axis=1)

no_phone_all = merged[merged["Status"] == "NO PHONE IN DB"]
valid   = no_phone_all[no_phone_all["SHEET_PHONE_CLEAN"].str.len() == 10].copy()
skipped = no_phone_all[no_phone_all["SHEET_PHONE_CLEAN"].str.len() < 10].copy()

print(f"Will update : {len(valid)}")
print(f"Will skip   : {len(skipped)}")

# ── RUN DB UPDATE ─────────────────────────────────────────────────────────────
conn2    = get_conn()
cur      = conn2.cursor()
phone_ok = 0
dept_ok  = 0
errors   = []
log      = []

for _, row in valid.iterrows():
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
        phone_ok += 1

        if dept_changed:
            cur.execute(
                "UPDATE public.patient_visits SET department = %s WHERE id = %s",
                (sd, vid),
            )
            dept_ok += 1

        log.append({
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

conn2.commit()
conn2.close()

print(f"Phone updates committed : {phone_ok}")
print(f"Dept  updates committed : {dept_ok}")
if errors:
    print("Errors:", errors)

# ── DONE EXCEL ────────────────────────────────────────────────────────────────
wb = Workbook()

# Summary
ws_s = wb.active
ws_s.title = "Summary"
ws_s.merge_cells("A1:E1")
cell(ws_s, 1, 1, "DB Update Done — Daily Visit Detail (01-Jun-2026)",
     bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
ws_s.row_dimensions[1].height = 28

ws_s.merge_cells("A3:D3")
for ci, h in enumerate(["Description", "", "", "", "Count"], 1):
    cell(ws_s, 3, ci, h, bg=COLORS["subhdr"], bold=True, clr="FFFFFF", center=(ci == 5))

for ri, (lbl, cnt, bg) in enumerate([
    ("Patients updated — phone set in DB",             phone_ok,       COLORS["green"]),
    ("Patients where dept also updated (last visit)",  dept_ok,        COLORS["yellow"]),
    ("Patients skipped — phone < 10 digits",           len(skipped),   COLORS["grey"]),
], 4):
    ws_s.merge_cells(f"A{ri}:D{ri}")
    cell(ws_s, ri, 1, lbl, bg=bg)
    cell(ws_s, ri, 5, cnt, bg=bg, center=True)

ws_s.merge_cells("A8:E8"); cell(ws_s, 8, 1, "Green  = phone updated only",           bg=COLORS["green"])
ws_s.merge_cells("A9:E9"); cell(ws_s, 9, 1, "Yellow = phone + department updated",    bg=COLORS["yellow"])
ws_s.merge_cells("A10:E10"); cell(ws_s,10, 1, "Grey  = skipped (short/landline)",     bg=COLORS["grey"])
ws_s.column_dimensions["A"].width = 52
ws_s.column_dimensions["E"].width = 10

# Updated Records
ws_u = wb.create_sheet("Updated Records")
hdrs = ["PATCODE", "DB Name", "Sheet Name", "Phone Set in DB",
        "Dept Changed?", "Old Dept (DB)", "New Dept (Sheet)", "Patient ID"]
for ci, h in enumerate(hdrs, 1):
    cell(ws_u, 1, ci, h, bg=COLORS["header"], bold=True, clr="FFFFFF", center=True)
ws_u.row_dimensions[1].height = 28

for ri, row in enumerate(log, 2):
    dc  = row["Dept Changed?"] == "YES"
    rbg = COLORS["yellow"] if dc else COLORS["green"]
    vals = [row["PATCODE"], row["DB Name"], row["Sheet Name"], row["Phone Set in DB"],
            row["Dept Changed?"], row["Old Dept (DB)"], row["New Dept (Sheet)"], row["Patient ID"]]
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
print(f"\nDone Excel saved: {out}")
