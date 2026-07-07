"""
Run DB update: set phone from sheet for 35 patients (skip <10 digit numbers).
Also update department on last visit row where it differs.
Generates DB_Update_Review_02-Jun-2026.xlsx with full change log.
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
xl = pd.read_excel("Daily Data_02-06-2026.xlsx", sheet_name=None)

reg = xl["New Registartion"].copy()
reg.columns = [c.strip() for c in reg.columns]
reg = reg.rename(columns={
    "PatientCode": "PATCODE", "PatientName": "PN",
    "PHOCELL": "SP", "Department": "SD", "Doctor": "SDOC",
})
reg["SRC"] = "REG"

billed = xl["Billed Services"].copy()
billed.columns = [c.strip() for c in billed.columns]
billed = billed.rename(columns={"PHOCELL": "SP", "DEPTNAME": "SD"})
billed["PN"] = ""; billed["SDOC"] = ""; billed["SRC"] = "BILL"

adm = xl["New Admission"].copy()
adm.columns = [c.strip() for c in adm.columns]
adm = adm[adm["PATCODE"] != "PATCODE"]
adm = adm.rename(columns={
    "DISNAME": "PN", "PHOCELL": "SP", "DEPTNAME": "SD", "ADMPRVNAME": "SDOC",
})
adm["SRC"] = "ADM"

cols = ["PATCODE", "PN", "SP", "SD", "SDOC", "SRC"]
comb = pd.concat([reg[cols], billed[cols], adm[cols]], ignore_index=True)
comb["PATCODE"] = comb["PATCODE"].astype(str).str.strip()
comb = comb[comb["PATCODE"].notna() & (comb["PATCODE"] != "") & (comb["PATCODE"] != "nan")]
comb["SPC"] = comb["SP"].apply(cp)
comb["_p"] = comb["SRC"].map({"REG": 0, "BILL": 1, "ADM": 2})
sdf = (comb.sort_values("_p")
          .drop_duplicates("PATCODE", keep="first")
          .drop(columns="_p")
          .reset_index(drop=True))

# ── fetch DB ──────────────────────────────────────────────────────────────────
conn = get_conn()
ddf = pd.read_sql("""
    SELECT p.id::text as pid, p.client_uhid as pc, p.name as dn,
           coalesce(p.phone,'')            as dp,
           coalesce(p.secondary_phone,'')  as ds,
           coalesce(lv.department,'')      as dd,
           lv.vid
    FROM public.patients p
    LEFT JOIN LATERAL (
        SELECT pv.id as vid, coalesce(pv.department,'') as department
        FROM public.patient_visits pv
        WHERE pv.patient_id = p.id
        ORDER BY pv.visit_date DESC NULLS LAST, pv.id DESC
        LIMIT 1
    ) lv ON true
    WHERE p.client_uhid = ANY(%(c)s)
""", conn, params={"c": sdf["PATCODE"].tolist()})
conn.close()

ddf["dpc"] = ddf["dp"].apply(cp)
ddf["dsc"] = ddf["ds"].apply(cp)

mg = sdf.merge(ddf, left_on="PATCODE", right_on="pc", how="inner")
all_no_phone = mg[(mg["SPC"] != "") & (mg["dpc"] == "") & (mg["dsc"] == "")].copy()

valid   = all_no_phone[all_no_phone["SPC"].str.len() == 10].copy().reset_index(drop=True)
skipped = all_no_phone[all_no_phone["SPC"].str.len() < 10].copy().reset_index(drop=True)

print(f"Will update : {len(valid)}")
print(f"Will skip   : {len(skipped)}")

# ── RUN UPDATE ────────────────────────────────────────────────────────────────
conn2 = get_conn()
cur = conn2.cursor()
phone_updated = 0
dept_updated  = 0
errors        = []
change_log    = []

for _, row in valid.iterrows():
    new_phone = row["SPC"]
    pid       = row["pid"]
    sd        = str(row.get("SD", "") or "").strip()
    dd        = str(row.get("dd", "") or "").strip()
    vid       = row.get("vid")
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
            "DB Name":          str(row["dn"]).strip(),
            "Sheet Name":       str(row["PN"]).strip(),
            "Phone Updated To": new_phone,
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
print(f"Phone updates committed : {phone_updated}")
print(f"Dept  updates committed : {dept_updated}")
if errors:
    print("Errors:", errors)

# ── REVIEW EXCEL ─────────────────────────────────────────────────────────────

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


wb = Workbook()

# — Summary —
ws_sum = wb.active
ws_sum.title = "Summary"
ws_sum.merge_cells("A1:E1")
cell(ws_sum, 1, 1, "DB Update Review — Daily Data 02-Jun-2026",
     bg="1F4E78", bold=True, clr="FFFFFF", center=True)
ws_sum.row_dimensions[1].height = 28

for ci, h in enumerate(["Description", "", "", "", "Count"], 1):
    cell(ws_sum, 3, ci, h, bg="2F75B6", bold=True, clr="FFFFFF", center=(ci == 5))
ws_sum.merge_cells("A3:D3")

summary_rows = [
    ("Patients updated — phone set in DB",              phone_updated),
    ("Patients where dept also updated (last visit)",   dept_updated),
    ("Patients skipped — phone < 10 digits",            len(skipped)),
]
for ri, (lbl, cnt) in enumerate(summary_rows, start=4):
    ws_sum.merge_cells(f"A{ri}:D{ri}")
    cell(ws_sum, ri, 1, lbl, bg="E2EFDA")
    cell(ws_sum, ri, 5, cnt, bg="E2EFDA", center=True)

ws_sum.merge_cells("A8:E8")
ws_sum.merge_cells("A9:E9")
ws_sum.merge_cells("A10:E10")
cell(ws_sum, 8, 1, "Green  = phone updated only",            bg="E2EFDA")
cell(ws_sum, 9, 1, "Yellow = phone + department updated",     bg="FFF2CC")
cell(ws_sum, 10, 1, "Grey  = skipped (short/landline number)", bg="D9D9D9")
ws_sum.column_dimensions["A"].width = 52
ws_sum.column_dimensions["E"].width = 12

# — Updated Records —
ws_u = wb.create_sheet("Updated Records")
hdrs = [
    "PATCODE (Client UHID)", "DB Name", "Sheet Name",
    "Phone Updated To (10-digit)", "Dept Changed?",
    "Old Dept (DB)", "New Dept (Sheet)", "Patient ID (DB)",
]
for ci, h in enumerate(hdrs, 1):
    cell(ws_u, 1, ci, h, bg="1F4E78", bold=True, clr="FFFFFF", center=True)
ws_u.row_dimensions[1].height = 28

for ri, row in enumerate(change_log, start=2):
    dc = row["Dept Changed?"] == "YES"
    rbg = "FFF2CC" if dc else "E2EFDA"
    vals = [
        row["PATCODE"], row["DB Name"], row["Sheet Name"],
        row["Phone Updated To"], row["Dept Changed?"],
        row["Old Dept (DB)"], row["New Dept (Sheet)"], row["Patient ID"],
    ]
    for ci, v in enumerate(vals, 1):
        cell(ws_u, ri, ci, v, bg=rbg, center=(ci in {1, 4, 5}))
    ws_u.row_dimensions[ri].height = 18

for ci, w in enumerate([18, 26, 26, 22, 14, 28, 28, 38], 1):
    ws_u.column_dimensions[get_column_letter(ci)].width = w
ws_u.freeze_panes = "A2"

# — Skipped —
ws_sk = wb.create_sheet("Skipped (Short Number)")
sk_hdrs = ["PATCODE", "DB Name", "Sheet Name", "Sheet Phone (raw)", "Digits Extracted", "Reason"]
for ci, h in enumerate(sk_hdrs, 1):
    cell(ws_sk, 1, ci, h, bg="1F4E78", bold=True, clr="FFFFFF", center=True)
ws_sk.row_dimensions[1].height = 22
for ri, (_, row) in enumerate(skipped.iterrows(), start=2):
    vals = [
        row["PATCODE"], str(row["dn"]).strip(), str(row["PN"]).strip(),
        str(row["SP"]).strip(), row["SPC"], "Phone < 10 digits — skipped",
    ]
    for ci, v in enumerate(vals, 1):
        cell(ws_sk, ri, ci, v, bg="D9D9D9", center=(ci in {1, 4, 5}))
for ci, w in enumerate([14, 26, 26, 18, 16, 28], 1):
    ws_sk.column_dimensions[get_column_letter(ci)].width = w
ws_sk.freeze_panes = "A2"

out = "DB_Update_Review_02-Jun-2026.xlsx"
wb.save(out)
print(f"\nReview Excel saved: {out}")
