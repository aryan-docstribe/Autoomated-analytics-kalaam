import psycopg2
import pandas as pd
from datetime import datetime, timezone, timedelta
import os

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

IST = timezone(timedelta(hours=5, minutes=30))

conn = psycopg2.connect(
    host="34.93.65.151",
    port=5432,
    dbname="yashoda-pilot",
    user="postgres",
    password=")IKS]x2fkTk7Uj6i"
)

# ── User inputs both start and end dates ────────────────────────────────────
def parse_date(prompt, default_date=None):
    raw = input(prompt).strip()
    if not raw and default_date is not None:
        return default_date
    raw = raw.replace("/", "-")
    try:
        return datetime.strptime(raw, "%d-%m-%Y").date()
    except ValueError:
        print(f"Invalid date format. Using {default_date} as fallback.")
        return default_date

today_default = datetime.now(IST).date()

start_date_obj = parse_date(
    "Enter start date (DD-MM-YYYY or DD/MM/YYYY): ",
    default_date=today_default,
)
end_date_obj = parse_date(
    "Enter end date (DD-MM-YYYY or DD/MM/YYYY) or press Enter for today: ",
    default_date=today_default,
)

today_ist = end_date_obj  # used for Future vs Pending booking split

START_DATE = start_date_obj.strftime("%Y-%m-%d 00:00:00")
end_date = end_date_obj.strftime("%Y-%m-%d 23:59:59")

# Wide window for call_history lookup so Level-1/Level-2 marker resolution
# never misses older 'visited' records (matches yashoda_performance behavior).
CALL_HISTORY_START = "2026-01-20"

print(f"Fetching prescriptions from {START_DATE} to {end_date} (IST)")
print(f"Fetching call_history from {CALL_HISTORY_START} to {end_date[:10]} (IST)")

# ── Prescription query (same as yashoda_performance.py) ────────────────────
query = """
SELECT
    p.id AS prescription_id,
    pv.id AS visit_id,
    pv.patient_id AS visit_patient_id,

    pt.is_active,

    p.center_id,
    c.name AS center_name,
    c.hospital_id,
    h.name AS hospital_name,

    p.uploaded_by,
    u.first_name AS uploader_name,
    p.status,

    p.form_data->>'workflow_code' AS workflow_code,

    CASE
        WHEN p.form_data->>'workflow_code' = 'upload_prescription_workflow'
            THEN 'Other OPD'
        WHEN p.form_data->>'workflow_code' = 'upload_gynae_obs_workflow'
            THEN 'Gynaecology OPD'
        ELSE 'Unknown'
    END AS workflow_name,

    pv.department,

    (p.created_at AT TIME ZONE 'Asia/Kolkata') AS created_at_ist,
    p.created_at AS created_at_utc

FROM public.prescriptions p
LEFT JOIN public.patient_visits pv
    ON p.id = pv.prescription_id

LEFT JOIN public.patients pt
    ON pv.patient_id = pt.id

LEFT JOIN public.users u
    ON p.uploaded_by = u.id
LEFT JOIN public.centers c
    ON p.center_id = c.id
LEFT JOIN public.hospitals h
    ON c.hospital_id = h.id

WHERE (p.created_at AT TIME ZONE 'Asia/Kolkata') >= %(start_date)s::timestamp
AND (p.created_at AT TIME ZONE 'Asia/Kolkata') < %(end_date)s::timestamp

ORDER BY p.created_at ASC;
"""

df = pd.read_sql_query(query, conn, params={"start_date": START_DATE, "end_date": end_date})

df["created_at_ist"] = pd.to_datetime(df["created_at_ist"])
df["created_at_utc"] = pd.to_datetime(df["created_at_utc"])
df = df.sort_values("created_at_ist").reset_index(drop=True)
df["visit_date"] = df["created_at_ist"].dt.date

df = df[(df["is_active"] == True) & (df["status"] == "COMPLETED")].reset_index(drop=True)

doctor_mapping = {
    "Priyanka": "Dr. Somnath Gupta",
    "Suganthi": "Dr. Dilip Nandamuri",
    "Phani":    "Dr. Dilip Singaraju",
    "Pooja":    "Dr. Sudarshan Reddy",
}
df["doctor_name"] = df["uploader_name"].map(doctor_mapping)
df = df[df["uploader_name"] != "Bhusha"].reset_index(drop=True)

df = df.drop_duplicates(subset=["visit_date", "visit_patient_id"], keep="last").reset_index(drop=True)

print("Prescriptions:", df.shape)

# ── Actions query (same as yashoda_performance.py) ─────────────────────────
visit_ids = df["visit_id"].dropna().tolist()

actions_query = """
SELECT *
FROM visits_actions
WHERE action_type IN ('radiology_test', 'lab_test')
AND visit_id = ANY(%(visit_ids)s::uuid[])
"""

df_actions = pd.read_sql_query(actions_query, conn, params={"visit_ids": visit_ids})
df_actions = df_actions[df_actions["workflow_status"] != "not_advised"].reset_index(drop=True)

df["has_actions"] = df["visit_id"].isin(df_actions["visit_id"])
df_actions["doctor_name"] = df_actions["visit_id"].map(df.set_index("visit_id")["doctor_name"])

print("Actions:", df_actions.shape)

# ── Call history query (same as yashoda_performance.py) ────────────────────
call_history_query = """
SELECT
    ch.id,
    ch.patient_id,
    ch.created_by_id,
    ch.call_status,
    ch.call_reason,
    ch.call_sub_reason,
    ch.remarks,

    ch.follow_up_date AT TIME ZONE 'Asia/Kolkata' AS follow_up_date,
    ch.created_at AT TIME ZONE 'Asia/Kolkata' AS created_at,
    ch.updated_at AT TIME ZONE 'Asia/Kolkata' AS updated_at,

    ch.workflow_id,
    ch.entity_type,

    COALESCE(u.first_name, 'Unknown') AS first_name,
    COALESCE(ct.name, 'Unknown') AS center_name,

    actions.selected_action,
    va.task_type_id,
    va.action_type,

    va.created_at AT TIME ZONE 'Asia/Kolkata' AS task_created_date,

    CASE
        WHEN (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
             = (va.created_at AT TIME ZONE 'Asia/Kolkata')::date
        THEN 'created_today_and_worked'
        ELSE 'created_earlier_but_worked_today'
    END AS outreach_type

FROM call_history ch

LEFT JOIN users u
    ON ch.created_by_id = u.id

LEFT JOIN patients p
    ON ch.patient_id = p.id

LEFT JOIN centers ct
    ON p.center_id = ct.id

LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(
        CASE
            WHEN jsonb_typeof(ch.meta_data->'selected_actions') = 'array'
            THEN ch.meta_data->'selected_actions'
            WHEN ch.meta_data->'selected_actions' IS NOT NULL
            THEN jsonb_build_array(ch.meta_data->'selected_actions')
            ELSE '[]'::jsonb
        END
    ) AS selected_action
) actions ON true

LEFT JOIN visits_actions va
    ON va.id::text = actions.selected_action

WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
BETWEEN %(start_date)s AND %(end_date)s;
"""

df_call_history = pd.read_sql_query(
    call_history_query,
    conn,
    params={"start_date": CALL_HISTORY_START, "end_date": end_date[:10]},
)
conn.close()

df_call_history["created_at"] = pd.to_datetime(df_call_history["created_at"])
df_call_history = df_call_history.sort_values("created_at").reset_index(drop=True)

print("Call history:", df_call_history.shape)

# ── final_status mapping (same as yashoda_performance.py) ──────────────────
df_actions["final_status"] = df_actions["workflow_status"]

visited_mask = df_actions["workflow_status"] == "visited"
ch_visited = df_call_history[df_call_history["call_reason"] == "visited"]

ch_by_action = (
    ch_visited[ch_visited["selected_action"].notna()]
    .sort_values("created_at")
    .groupby("selected_action")["first_name"]
    .last()
)
df_actions["_marker_name"] = df_actions["id"].map(ch_by_action)

visit_to_patient = df.set_index("visit_id")["visit_patient_id"]
df_actions["_patient_id"] = df_actions["visit_id"].map(visit_to_patient)

ch_by_patient = (
    ch_visited[ch_visited["patient_id"].notna()]
    .sort_values("created_at")
    .groupby("patient_id")["first_name"]
    .last()
)

missing_mask = visited_mask & df_actions["_marker_name"].isna()
df_actions.loc[missing_mask, "_marker_name"] = df_actions.loc[missing_mask, "_patient_id"].map(ch_by_patient)

level2_names = {"Sravan", "Poornima", "Mounica", "Chary"}
df_actions.loc[visited_mask & df_actions["_marker_name"].isin(level2_names), "final_status"] = "Level-2 Billed"
df_actions.loc[visited_mask & ~df_actions["_marker_name"].isin(level2_names), "final_status"] = "Level-1 Billed"

booking_mask = df_actions["workflow_status"].isin(["follow_up", "booking"])
df_actions["follow_up_date"] = pd.to_datetime(df_actions["follow_up_date"], errors="coerce").dt.date
df_actions.loc[booking_mask & (df_actions["follow_up_date"] > today_ist), "final_status"] = "Future Bookings and Follow Ups"
df_actions.loc[booking_mask & (df_actions["follow_up_date"] <= today_ist), "final_status"] = "Pending Bookings and Follow Ups"
df_actions.loc[booking_mask & df_actions["follow_up_date"].isna(), "final_status"] = "Pending Bookings and Follow Ups"
df_actions["final_status"] = df_actions["final_status"].replace(
    {"not_interested": "Not Interested", "new": "Not Worked"}
)

df_actions.drop(columns=["_marker_name", "_patient_id"], inplace=True)

# ── Add month columns ──────────────────────────────────────────────────────
df["visit_date_dt"] = pd.to_datetime(df["visit_date"])
df["month_key"] = df["visit_date_dt"].dt.strftime("%Y-%m")
df["month_num"] = df["visit_date_dt"].dt.month
df["month_label"] = df["visit_date_dt"].dt.strftime("%b")

# Map prescription month onto each action via its visit_id
visit_to_month_key = df.set_index("visit_id")["month_key"]
visit_to_month_num = df.set_index("visit_id")["month_num"]
visit_to_month_label = df.set_index("visit_id")["month_label"]
df_actions["month_key"] = df_actions["visit_id"].map(visit_to_month_key)
df_actions["month_num"] = df_actions["visit_id"].map(visit_to_month_num)
df_actions["month_label"] = df_actions["visit_id"].map(visit_to_month_label)

# Drop actions whose visit isn't in df (shouldn't happen but safety)
df_actions = df_actions.dropna(subset=["month_key"]).reset_index(drop=True)

# ── Aggregation ────────────────────────────────────────────────────────────
DOCTOR_ORDER = [
    "Dr. Somnath Gupta",
    "Dr. Dilip Nandamuri",
    "Dr. Dilip Singaraju",
    "Dr. Sudarshan Reddy",
]

DETAIL_STATUS_COLS = [
    "Level-1 Billed", "Level-2 Billed",
    "Future Bookings and Follow Ups", "Pending Bookings and Follow Ups",
    "Not Interested", "Not Worked",
]
BASE_COLS = ["Prescriptions Count", "Total Investigations Advised"]
TAIL_COLS = ["Prescriptions w/o Investigations"]

def aggregate(rx_df, actions_df, group_keys):
    if rx_df.empty:
        return pd.DataFrame()
    rx_counts = rx_df.groupby(group_keys)["prescription_id"].count().rename("Prescriptions Count")
    if not actions_df.empty:
        inv_counts = actions_df.groupby(group_keys).size().rename("Total Investigations Advised")
        status_pvt = actions_df.groupby(group_keys + ["final_status"]).size().unstack(fill_value=0)
    else:
        inv_counts = pd.Series(dtype=int, name="Total Investigations Advised")
        status_pvt = pd.DataFrame()
    no_inv = (
        rx_df[rx_df["has_actions"] == False]
        .groupby(group_keys)["prescription_id"].count()
        .rename("Prescriptions w/o Investigations")
    )
    report = rx_counts.to_frame().join(inv_counts, how="left")
    if not status_pvt.empty:
        report = report.join(status_pvt, how="left")
    report = report.join(no_inv, how="left")
    return report.fillna(0).astype(int).reset_index()

# Sheet 1: per Doctor × Month
doctor_month = aggregate(df, df_actions, ["doctor_name", "month_key", "month_num", "month_label"])
for c in DETAIL_STATUS_COLS:
    if c not in doctor_month.columns:
        doctor_month[c] = 0
doctor_month["doctor_name"] = pd.Categorical(doctor_month["doctor_name"], categories=DOCTOR_ORDER, ordered=True)
doctor_month = doctor_month.sort_values(["month_key", "doctor_name"]).reset_index(drop=True)

# Sheet 2: per Month
month_only = aggregate(df, df_actions, ["month_key", "month_num", "month_label"])
for c in DETAIL_STATUS_COLS:
    if c not in month_only.columns:
        month_only[c] = 0
month_only = month_only.sort_values("month_key").reset_index(drop=True)
month_only["Future Bookings and Follow Ups (Combined)"] = (
    month_only["Future Bookings and Follow Ups"] + month_only["Pending Bookings and Follow Ups"]
)

# ── Excel styling ──────────────────────────────────────────────────────────
TEAL        = PatternFill("solid", fgColor="1B6B8A")
LIGHT_BLUE  = PatternFill("solid", fgColor="D9E8F5")
ORANGE      = PatternFill("solid", fgColor="FFC000")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_CENTER = Alignment(horizontal="left", vertical="center", wrap_text=True)

TITLE_FONT_SIZE  = 16
HEADER_FONT_SIZE = 11
DATA_FONT_SIZE   = 11

def style_title(cell):
    cell.fill = TEAL
    cell.font = Font(bold=True, color="FFFFFF", size=TITLE_FONT_SIZE, name="Aptos Narrow")
    cell.alignment = CENTER

def style_header(cell):
    cell.fill = TEAL
    cell.font = Font(bold=True, color="FFFFFF", size=HEADER_FONT_SIZE, name="Aptos Narrow")
    cell.alignment = CENTER
    cell.border = THIN_BORDER

def style_data_cell(cell, is_total=False, is_month_col=False, align_left=False):
    cell.border = THIN_BORDER
    cell.alignment = LEFT_CENTER if align_left else CENTER
    if is_total:
        cell.fill = LIGHT_BLUE
        cell.font = Font(bold=True, size=DATA_FONT_SIZE, name="Aptos Narrow")
    elif is_month_col:
        cell.fill = ORANGE
        cell.font = Font(bold=True, size=DATA_FONT_SIZE, name="Aptos Narrow", color="FFFFFF")
    else:
        cell.font = Font(size=DATA_FONT_SIZE, name="Aptos Narrow")

# ── Sheet 1: Doctor × Month ────────────────────────────────────────────────
def write_doctor_month_sheet(ws, df_dm, title):
    cols = ["Doctor Name", "Month"] + BASE_COLS + DETAIL_STATUS_COLS + TAIL_COLS
    num_cols = len(cols)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    style_title(ws.cell(row=1, column=1, value=title))
    ws.row_dimensions[1].height = 32

    for ci, col in enumerate(cols, 1):
        style_header(ws.cell(row=2, column=ci, value=col))
    ws.row_dimensions[2].height = 45

    excel_row = 3
    for month_key, grp in df_dm.groupby("month_key", sort=True):
        month_label = grp["month_label"].iloc[0]
        # Doctor rows
        for _, r in grp.iterrows():
            values = [str(r["doctor_name"]), month_label] + [int(r[c]) for c in BASE_COLS + DETAIL_STATUS_COLS + TAIL_COLS]
            for ci, val in enumerate(values, 1):
                cell = ws.cell(row=excel_row, column=ci, value=val)
                style_data_cell(
                    cell,
                    is_total=False,
                    is_month_col=(cols[ci - 1] == "Month"),
                    align_left=(cols[ci - 1] == "Doctor Name"),
                )
            excel_row += 1
        # Grand Total row for this month
        totals = [int(grp[c].sum()) for c in BASE_COLS + DETAIL_STATUS_COLS + TAIL_COLS]
        values = ["Grand Total", month_label] + totals
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=excel_row, column=ci, value=val)
            style_data_cell(cell, is_total=True, align_left=(cols[ci - 1] == "Doctor Name"))
        excel_row += 1

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 9
    for ci in range(3, num_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 18

# ── Sheet 2: Month-only summary (Future + Pending merged) ──────────────────
def write_month_only_sheet(ws, df_mo, title):
    sheet_status_cols = [
        "Level-1 Billed", "Level-2 Billed",
        "Future Bookings and Follow Ups",  # combined display label
        "Not Interested", "Not Worked",
    ]
    cols = ["Month"] + BASE_COLS + sheet_status_cols + TAIL_COLS
    num_cols = len(cols)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    style_title(ws.cell(row=1, column=1, value=title))
    ws.row_dimensions[1].height = 32

    for ci, col in enumerate(cols, 1):
        style_header(ws.cell(row=2, column=ci, value=col))
    ws.row_dimensions[2].height = 45

    excel_row = 3
    for _, r in df_mo.iterrows():
        future_combined = int(r["Future Bookings and Follow Ups (Combined)"])
        values = [r["month_label"]]
        values += [int(r[c]) for c in BASE_COLS]
        values += [
            int(r["Level-1 Billed"]),
            int(r["Level-2 Billed"]),
            future_combined,
            int(r["Not Interested"]),
            int(r["Not Worked"]),
        ]
        values += [int(r[c]) for c in TAIL_COLS]
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=excel_row, column=ci, value=val)
            style_data_cell(
                cell,
                is_total=False,
                is_month_col=(cols[ci - 1] == "Month"),
            )
        excel_row += 1

    # Grand Total
    totals_values = ["Grand Total"]
    totals_values += [int(df_mo[c].sum()) for c in BASE_COLS]
    totals_values += [
        int(df_mo["Level-1 Billed"].sum()),
        int(df_mo["Level-2 Billed"].sum()),
        int(df_mo["Future Bookings and Follow Ups (Combined)"].sum()),
        int(df_mo["Not Interested"].sum()),
        int(df_mo["Not Worked"].sum()),
    ]
    totals_values += [int(df_mo[c].sum()) for c in TAIL_COLS]
    for ci, val in enumerate(totals_values, 1):
        cell = ws.cell(row=excel_row, column=ci, value=val)
        style_data_cell(cell, is_total=True)

    ws.column_dimensions["A"].width = 12
    for ci in range(2, num_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 18

# ── Build workbook ─────────────────────────────────────────────────────────
def fmt_month(d):
    return d.strftime("%b")

title_text = f"Diagnostic Report - Month on Month ({fmt_month(start_date_obj)} to {fmt_month(end_date_obj)})"

output_dir = r"C:\Docstribe AI\Yashoda\Scripts"
if not os.path.isdir(output_dir):
    output_dir = os.getcwd()
output_path = os.path.join(
    output_dir,
    f"Diagnostic_Report_MoM_{start_date_obj.strftime('%Y_%m_%d')}_to_{end_date_obj.strftime('%Y_%m_%d')}.xlsx",
)

wb = openpyxl.Workbook()
wb.remove(wb.active)

ws1 = wb.create_sheet("Doctor x Month")
write_doctor_month_sheet(ws1, doctor_month, title_text)

ws2 = wb.create_sheet("Month Summary")
write_month_only_sheet(ws2, month_only, title_text)

wb.save(output_path)
print(f"\nSaved: {output_path}")
