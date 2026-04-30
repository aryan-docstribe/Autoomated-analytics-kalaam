import psycopg2
import pandas as pd
from datetime import datetime, timezone, timedelta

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

today_ist = end_date_obj  # keep variable name compatible with rest of script

START_DATE = start_date_obj.strftime("%Y-%m-%d 00:00:00")
end_date = end_date_obj.strftime("%Y-%m-%d 23:59:59")
print(f"Fetching data from {START_DATE} to {end_date} (IST)")

query = """
SELECT
    p.id AS prescription_id,
    pv.id AS visit_id,
    pv.patient_id AS visit_patient_id,

    -- patient info
    pt.is_active,

    -- center & hospital info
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

    -- Convert UTC → IST for display
    (p.created_at AT TIME ZONE 'Asia/Kolkata')
        AS created_at_ist,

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

# 1. Convert timestamps to datetime
df["created_at_ist"] = pd.to_datetime(df["created_at_ist"])
df["created_at_utc"] = pd.to_datetime(df["created_at_utc"])

# 2. Sort by IST timestamp ascending
df = df.sort_values("created_at_ist").reset_index(drop=True)

# 3. Extract visit date from IST timestamp
df["visit_date"] = df["created_at_ist"].dt.date

# 4. Keep only rows where is_active is not False AND status is 'COMPLETED'
df = df[(df["is_active"] == True) & (df["status"] == "COMPLETED")].reset_index(drop=True)

# 6. Map uploader_name to doctor_name
doctor_mapping = {
    "Priyanka": "Dr. Somnath Gupta",
    "Suganthi": "Dr. Dilip Nandamuri",
    "Phani":    "Dr. Dilip Singaraju",
    "Pooja":    "Dr. Sudarshan Reddy",
}
df["doctor_name"] = df["uploader_name"].map(doctor_mapping)
df = df[df["uploader_name"] != "Bhusha"].reset_index(drop=True)

# 5. Keep only the latest occurrence of each patient per day
df = df.drop_duplicates(subset=["visit_date", "visit_patient_id"], keep="last").reset_index(drop=True)

print(df.shape)

# Fetch visits_actions for the visit_ids in df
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

print(df_actions.shape)
print(df_actions.head())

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
    params={
        "start_date": START_DATE[:10],
        "end_date": end_date[:10],
    }
)

conn.close()

df_call_history["created_at"] = pd.to_datetime(df_call_history["created_at"])
df_call_history = df_call_history.sort_values("created_at").reset_index(drop=True)

print(df_call_history.shape)
print(df_call_history.head())

# --- final_status mapping for df_actions ---

# Step 1: Copy workflow_status to final_status as default
df_actions["final_status"] = df_actions["workflow_status"]

visited_mask = df_actions["workflow_status"] == "visited"

# Filter call_history to only 'visited' call_reason entries
ch_visited = df_call_history[df_call_history["call_reason"] == "visited"]

# Step 3: Map action id -> latest first_name via selected_action in call_history
ch_by_action = (
    ch_visited[ch_visited["selected_action"].notna()]
    .sort_values("created_at")
    .groupby("selected_action")["first_name"]
    .last()
)
df_actions["_marker_name"] = df_actions["id"].map(ch_by_action)

# Step 4: Fallback — map via patient_id for actions with no call_history match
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

# Step 5: Assign Level-1 / Level-2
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

print(df_actions["final_status"].value_counts())

# ── Convert df_actions created_at to IST date ──────────────────────────────
df_actions["created_at_ist_date"] = (
    pd.to_datetime(df_actions["created_at"], utc=True)
    .dt.tz_convert("Asia/Kolkata")
    .dt.date
)

# ── Follow Ups Billed Today ─────────────────────────────────────────────────
# Call history entries marked visited TODAY, but the action was NOT created today
ch_visited_today = df_call_history[
    (df_call_history["call_reason"] == "visited") &
    (df_call_history["created_at"].dt.date == today_ist) &
    (df_call_history["selected_action"].notna())
]

ch_visited_today_latest = (
    ch_visited_today
    .sort_values("created_at")
    .groupby("selected_action")
    .last()
    .reset_index()[["selected_action"]]
)

actions_not_today = df_actions[df_actions["created_at_ist_date"] != today_ist][["id", "doctor_name"]]

follow_ups_today = (
    ch_visited_today_latest[ch_visited_today_latest["selected_action"].isin(actions_not_today["id"])]
    .merge(actions_not_today, left_on="selected_action", right_on="id", how="left")
)

follow_ups_billed_today = follow_ups_today.groupby("doctor_name").size().rename("Follow Ups Billed Today")

# ── Helper: build status pivot per doctor ───────────────────────────────────
def status_counts(actions_df):
    return (
        actions_df.groupby(["doctor_name", "final_status"])
        .size()
        .unstack(fill_value=0)
    )

def build_report(rx_df, actions_df, extra_series=None):
    doctors = rx_df["doctor_name"].dropna().unique()
    base = pd.DataFrame({"doctor_name": doctors})

    rx_counts   = rx_df.groupby("doctor_name")["prescription_id"].count().rename("Prescriptions Count")
    inv_counts  = actions_df.groupby("doctor_name").size().rename("Total Investigations Advised")
    status_pvt  = (
        actions_df.groupby(["doctor_name", "final_status"]).size().unstack(fill_value=0)
        if not actions_df.empty else pd.DataFrame()
    )
    no_inv      = rx_df[rx_df["has_actions"] == False].groupby("doctor_name")["prescription_id"].count().rename("Prescriptions w/o investigations")

    report = base.set_index("doctor_name")
    for s in [rx_counts, inv_counts, no_inv]:
        report = report.join(s, how="left")
    if not status_pvt.empty:
        report = report.join(status_pvt, how="left")
    if extra_series is not None:
        report = report.join(extra_series, how="left")

    return report.fillna(0).astype(int).reset_index()

# ── Doctor sort order ───────────────────────────────────────────────────────
DOCTOR_ORDER = [
    "Dr. Somnath Gupta",
    "Dr. Dilip Nandamuri",
    "Dr. Dilip Singaraju",
    "Dr. Sudarshan Reddy",
]

def sort_doctors(report_df):
    report_df = report_df.copy()
    report_df["doctor_name"] = pd.Categorical(
        report_df["doctor_name"], categories=DOCTOR_ORDER, ordered=True
    )
    return report_df.sort_values("doctor_name").reset_index(drop=True)

# ── Overall Report ──────────────────────────────────────────────────────────
overall_report = build_report(df, df_actions)
overall_report = sort_doctors(overall_report)
col_order_overall = [
    "doctor_name", "Prescriptions Count", "Total Investigations Advised",
    "Level-1 Billed", "Level-2 Billed",
    "Future Bookings and Follow Ups", "Pending Bookings and Follow Ups",
    "Not Interested", "Not Worked", "Prescriptions w/o investigations"
]
overall_report = overall_report.reindex(columns=[c for c in col_order_overall if c in overall_report.columns], fill_value=0)

# ── Month on Month Reports (per calendar month, same shape as Overall) ─────
df["month_period"] = pd.to_datetime(df["visit_date"]).dt.to_period("M")
visit_to_month = df.set_index("visit_id")["month_period"]
df_actions["month_period"] = df_actions["visit_id"].map(visit_to_month)

month_periods = sorted([m for m in df["month_period"].dropna().unique()])

mom_reports = []
for mp in month_periods:
    df_m = df[df["month_period"] == mp]
    df_actions_m = df_actions[df_actions["month_period"] == mp]
    rep_m = build_report(df_m, df_actions_m)
    rep_m = sort_doctors(rep_m)
    rep_m = rep_m.reindex(columns=[c for c in col_order_overall if c in rep_m.columns], fill_value=0)
    mom_reports.append((mp, rep_m))

# ── Daily Report ────────────────────────────────────────────────────────────
df_today         = df[df["visit_date"] == today_ist]
df_actions_today = df_actions[df_actions["visit_id"].isin(df_today["visit_id"].dropna())]

daily_report = build_report(df_today, df_actions_today, extra_series=follow_ups_billed_today)
daily_report = sort_doctors(daily_report)
col_order_daily = [
    "doctor_name", "Prescriptions Count", "Total Investigations Advised",
    "Level-1 Billed", "Level-2 Billed",
    "Future Bookings and Follow Ups",
    "Not Interested", "Not Worked",
    "Follow Ups Billed Today", "Prescriptions w/o investigations"
]
daily_report = daily_report.reindex(columns=[c for c in col_order_daily if c in daily_report.columns], fill_value=0)

print("\n=== Daily Report ===")
print(daily_report.to_string(index=False))
print("\n=== Overall Report ===")
print(overall_report.to_string(index=False))

# ── Excel Export ────────────────────────────────────────────────────────────
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Configurable settings
TITLE_FONT_SIZE   = 18   # font size for the teal table title row
HEADER_FONT_SIZE  = 11   # font size for column header row
DATA_FONT_SIZE    = 11   # font size for data rows and grand total row
OTHER_COL_WIDTH   = 16   # equal width for all non-Doctor Name columns

def ordinal(n):
    return f"{n}{'th' if 11 <= n % 100 <= 13 else {1:'st',2:'nd',3:'rd'}.get(n % 10, 'th')}"

def fmt_date(d):
    return f"{ordinal(d.day)} {d.strftime('%b')}"

daily_title   = f"Diagnostic Report - {fmt_date(today_ist)}"
overall_title = f"Diagnostic Report - {fmt_date(start_date_obj)} to {fmt_date(today_ist)}"

TEAL       = PatternFill("solid", fgColor="1B6B8A")
LIGHT_BLUE = PatternFill("solid", fgColor="D9E8F5")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)
CENTER     = Alignment(horizontal="center", vertical="center", wrap_text=True)

def write_sheet(ws, report_df, title):
    # Rename doctor_name -> Doctor Name
    report_df = report_df.rename(columns={"doctor_name": "Doctor Name"})

    # Grand total row
    total = {c: int(report_df[c].sum()) if pd.api.types.is_numeric_dtype(report_df[c]) else "Grand Total"
             for c in report_df.columns}
    data = pd.concat([report_df, pd.DataFrame([total])], ignore_index=True)

    num_cols = len(data.columns)

    # Title (row 1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    tc = ws.cell(row=1, column=1, value=title)
    tc.fill      = TEAL
    tc.font      = Font(bold=True, color="FFFFFF", size=TITLE_FONT_SIZE, name="Aptos Narrow")
    tc.alignment = CENTER
    ws.row_dimensions[1].height = 32

    # Header (row 2)
    for ci, col in enumerate(data.columns, 1):
        hc = ws.cell(row=2, column=ci, value=col)
        hc.font      = Font(bold=True, size=HEADER_FONT_SIZE, color="000000", name="Aptos Narrow")
        hc.alignment = CENTER
        hc.border    = THIN_BORDER
    ws.row_dimensions[2].height = 45

    # Data rows
    for ri, row in data.iterrows():
        excel_row = ri + 3
        is_total  = ri == len(data) - 1
        for ci, val in enumerate(row, 1):
            cell           = ws.cell(row=excel_row, column=ci, value=val)
            cell.alignment = CENTER
            cell.border    = THIN_BORDER
            cell.font      = Font(size=DATA_FONT_SIZE, name="Aptos Narrow")
            if is_total:
                cell.fill = LIGHT_BLUE
                cell.font = Font(bold=True, size=DATA_FONT_SIZE, name="Aptos Narrow")

    # Column widths: Doctor Name auto-fit, all others equal
    doctor_col_width = max(
        len("Doctor Name"),
        data["Doctor Name"].astype(str).map(len).max()
    ) + 4

    for ci, col in enumerate(data.columns, 1):
        if col == "Doctor Name":
            ws.column_dimensions[get_column_letter(ci)].width = doctor_col_width
        else:
            ws.column_dimensions[get_column_letter(ci)].width = OTHER_COL_WIDTH

def write_mom_sheet(ws, mom_reports, main_title):
    """Stack per-month blocks (each in Overall Report format) on one sheet."""
    if not mom_reports:
        return

    num_cols = len(col_order_overall)

    # Main title (row 1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    tc = ws.cell(row=1, column=1, value=main_title)
    tc.fill      = TEAL
    tc.font      = Font(bold=True, color="FFFFFF", size=TITLE_FONT_SIZE, name="Aptos Narrow")
    tc.alignment = CENTER
    ws.row_dimensions[1].height = 32

    current_row = 2
    max_doctor_name_len = len("Doctor Name")

    for mp, rep_df in mom_reports:
        rep_df = rep_df.rename(columns={"doctor_name": "Doctor Name"})

        # Grand total row for this month
        total = {c: int(rep_df[c].sum()) if pd.api.types.is_numeric_dtype(rep_df[c]) else "Grand Total"
                 for c in rep_df.columns}
        data = pd.concat([rep_df, pd.DataFrame([total])], ignore_index=True)

        max_doctor_name_len = max(
            max_doctor_name_len,
            int(data["Doctor Name"].astype(str).map(len).max()),
        )

        # Section sub-title
        section_title = f"Diagnostic Report - {mp.strftime('%b %Y')}"
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=num_cols)
        sc = ws.cell(row=current_row, column=1, value=section_title)
        sc.fill      = TEAL
        sc.font      = Font(bold=True, color="FFFFFF", size=TITLE_FONT_SIZE, name="Aptos Narrow")
        sc.alignment = CENTER
        ws.row_dimensions[current_row].height = 30
        current_row += 1

        # Column headers
        for ci, col in enumerate(data.columns, 1):
            hc = ws.cell(row=current_row, column=ci, value=col)
            hc.font      = Font(bold=True, size=HEADER_FONT_SIZE, color="000000", name="Aptos Narrow")
            hc.alignment = CENTER
            hc.border    = THIN_BORDER
        ws.row_dimensions[current_row].height = 45
        current_row += 1

        # Data rows
        for ri, row in data.iterrows():
            is_total = ri == len(data) - 1
            for ci, val in enumerate(row, 1):
                cell           = ws.cell(row=current_row, column=ci, value=val)
                cell.alignment = CENTER
                cell.border    = THIN_BORDER
                cell.font      = Font(size=DATA_FONT_SIZE, name="Aptos Narrow")
                if is_total:
                    cell.fill = LIGHT_BLUE
                    cell.font = Font(bold=True, size=DATA_FONT_SIZE, name="Aptos Narrow")
            current_row += 1

        # Spacer row between months
        current_row += 1

    # Column widths
    doctor_col_width = max_doctor_name_len + 4
    for ci, col in enumerate(col_order_overall, 1):
        if col == "doctor_name":
            ws.column_dimensions[get_column_letter(ci)].width = doctor_col_width
        else:
            ws.column_dimensions[get_column_letter(ci)].width = OTHER_COL_WIDTH

mom_title = f"Month on Month Report - {fmt_date(start_date_obj)} to {fmt_date(today_ist)}"

import os
output_dir = r"C:\Docstribe AI\Yashoda\Scripts"
if not os.path.isdir(output_dir):
    output_dir = os.getcwd()
output_path = os.path.join(
    output_dir,
    f"Diagnostic_Report_{start_date_obj.strftime('%Y_%m_%d')}_to_{today_ist.strftime('%Y_%m_%d')}.xlsx"
)

with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    pd.DataFrame().to_excel(writer, sheet_name="Daily Report",   index=False)
    pd.DataFrame().to_excel(writer, sheet_name="Overall Report", index=False)
    pd.DataFrame().to_excel(writer, sheet_name="Month on Month", index=False)
    write_sheet(writer.sheets["Daily Report"],   daily_report,   daily_title)
    write_sheet(writer.sheets["Overall Report"], overall_report, overall_title)
    write_mom_sheet(writer.sheets["Month on Month"], mom_reports, mom_title)

print(f"\nSaved: {output_path}")
