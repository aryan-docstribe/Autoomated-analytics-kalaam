import os
from collections import Counter, defaultdict
from datetime import datetime, timedelta

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

load_dotenv()

DB_NAME = "ahh-pilot"

COLORS = {
    "dark_blue": "1F4E78",
    "header_blue": "9DC3E6",
    "section_blue": "B4C7E7",
    "light_blue": "D6E4F5",
    "light_blue_2": "D9E2F3",
    "peach": "FCE4D6",
    "green": "70AD47",
    "light_green": "C6E0B4",
    "red": "C00000",
    "white": "FFFFFF",
    "black": "000000",
}


def get_db_connection():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        database=DB_NAME,
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        port=os.getenv("DB_PORT", 5432),
    )


def parse_date(value):
    return datetime.strptime(value, "%d-%m-%Y").date()


def ask_inputs():
    while True:
        try:
            start_date = parse_date(input("Enter START date (DD-MM-YYYY): ").strip())
            end_date = parse_date(input("Enter END date (DD-MM-YYYY): ").strip())
            if end_date < start_date:
                print("End date must be on or after start date.")
                continue
            return start_date, end_date
        except ValueError:
            print("Invalid date format. Use DD-MM-YYYY.")


def style_cell(cell, fill=None, bold=False, font_color="000000", align="center"):
    if fill:
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    cell.font = Font(name="Calibri", size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    thin = Side(style="thin", color="000000")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def pct_int(num, den):
    if not den:
        return 0
    return int(((num / den) * 100) + 0.5)


def normalize_trimester(value):
    v = str(value or "").strip().lower()
    if v in {"t1", "1", "first", "first trimester", "trimester 1"}:
        return "T1"
    if v in {"t2", "2", "second", "second trimester", "trimester 2"}:
        return "T2"
    if v in {"t3", "3", "third", "third trimester", "trimester 3"}:
        return "T3"
    return "Others"


def normalize_admission_kind(admission_type, admission_plan_type):
    text = f"{(admission_type or '').lower()} {(admission_plan_type or '').lower()}"
    if "delivery" in text or "c-section" in text or "caesarean" in text:
        return "Delivery"
    if "surg" in text:
        return "Surgical"
    return "Surgical"


def fetch_daily_prescription_count(conn, start_date, end_date, center_name):
    query = """
    SELECT
        (p.created_at AT TIME ZONE 'Asia/Kolkata')::date AS prescription_date,
        COUNT(DISTINCT p.id) AS unique_count
    FROM public.prescriptions p
    LEFT JOIN public.centers c ON c.id = p.center_id
    WHERE (p.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
      AND c.name = %s
    GROUP BY 1
    ORDER BY 1;
    """
    return pd.read_sql(query, conn, params=(start_date, end_date, center_name))


def fetch_total_prescriptions(conn, start_date, end_date, center_name):
    query = """
    SELECT COUNT(p.id)
    FROM public.prescriptions p
    LEFT JOIN public.centers c ON p.center_id = c.id
    WHERE c.name = %s
      AND (p.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s;
    """
    with conn.cursor() as cur:
        cur.execute(query, (center_name, start_date, end_date))
        return int(cur.fetchone()[0] or 0)


def fetch_uploader_breakup(conn, start_date, end_date, center_name):
    start_ts = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
    end_ts = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"
    query = """
    SELECT
        COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown') AS uploader_name,
        COUNT(DISTINCT p.id) AS prescriptions_count
    FROM public.prescriptions p
    LEFT JOIN public.users u ON p.uploaded_by = u.id
    LEFT JOIN public.centers c ON p.center_id = c.id
    WHERE p.created_at >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
      AND p.created_at <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
      AND c.name = %s
    GROUP BY 1
    ORDER BY 2 DESC, 1 ASC;
    """
    with conn.cursor() as cur:
        cur.execute(query, (start_ts, end_ts, center_name))
        return cur.fetchall()


def fetch_opportunity_rows(conn, start_date, end_date, center_name):
    start_ts = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
    end_exclusive = end_date + timedelta(days=1)
    end_ts = f"{end_exclusive.strftime('%Y-%m-%d')} 00:00:00"
    query = """
    WITH base AS (
        SELECT
            va.visit_id,
            va.patient_id,
            va.agent_id,
            va.action_type AS task_type,
            CASE
                WHEN va.workflow_status = 'visited' THEN 'visited'
                WHEN va.workflow_status = 'booking' THEN 'booking'
                WHEN va.workflow_status = 'cost_help' THEN 'cost_help'
                WHEN va.workflow_status = 'insurance_loan_pending' THEN 'insurance_loan_pending'
                WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 'waiting_for_doctor_reports'
                WHEN va.workflow_status = 'fitness_awaited' THEN 'fitness_awaited'
                WHEN va.workflow_status = 'on_medications' THEN 'on_medications'
                WHEN va.workflow_status = 'second_opinion' THEN 'second_opinion'
                WHEN va.workflow_status = 'follow_up' THEN 'follow_up'
                WHEN va.workflow_status = 'not_interested' THEN 'not_interested'
                WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach' THEN 'not_connected'
                ELSE 'pending'
            END AS status,
            CASE
                WHEN va.workflow_status = 'visited' THEN 1
                WHEN va.workflow_status = 'booking' THEN 2
                WHEN va.workflow_status = 'cost_help' THEN 3
                WHEN va.workflow_status = 'insurance_loan_pending' THEN 4
                WHEN va.workflow_status = 'waiting_for_doctor_reports' THEN 5
                WHEN va.workflow_status = 'fitness_awaited' THEN 6
                WHEN va.workflow_status = 'on_medications' THEN 7
                WHEN va.workflow_status = 'second_opinion' THEN 8
                WHEN va.workflow_status = 'follow_up' THEN 9
                WHEN va.workflow_status = 'not_interested' THEN 10
                WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
                ELSE 12
            END AS priority,
            va.created_at
        FROM public.visits_actions va
        INNER JOIN public.patient_visits pv ON va.visit_id = pv.id
        WHERE va.action_type IN ('ip_admission', 'obstetrics', 'radiology_test', 'lab_test', 'follow_up', 'referral', 'medication')
          AND va.workflow_status <> 'not_advised'
          AND pv.visit_date >= (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
          AND pv.visit_date <  (TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
    ),
    patient_level_tasks AS (
        SELECT DISTINCT ON (b.patient_id, b.task_type)
            b.visit_id, b.patient_id, b.task_type, b.agent_id, b.status, b.created_at
        FROM base b
        WHERE b.task_type IN ('ip_admission', 'obstetrics')
        ORDER BY b.patient_id, b.task_type, b.priority, b.created_at DESC
    ),
    visit_level_tasks AS (
        SELECT DISTINCT ON (b.visit_id, b.task_type)
            b.visit_id, b.patient_id, b.task_type, b.agent_id, b.status, b.created_at
        FROM base b
        WHERE b.task_type IN ('radiology_test', 'lab_test', 'follow_up', 'referral', 'medication')
        ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
    ),
    final_rows AS (
        SELECT
            t.task_type,
            c.name AS center_name,
            CASE
                WHEN t.status IN ('cost_help', 'insurance_loan_pending', 'waiting_for_doctor_reports', 'fitness_awaited', 'on_medications', 'second_opinion')
                THEN 'follow_up'
                ELSE t.status
            END AS final_status,
            CASE WHEN t.task_type = 'ip_admission' THEN p.clinical_summary->'medical_tags'->>'admission_type' ELSE NULL END AS admission_type,
            CASE WHEN t.task_type = 'ip_admission' THEN p.clinical_summary->'medical_tags'->>'admission_plan_type' ELSE NULL END AS admission_plan_type,
            CASE WHEN t.task_type = 'obstetrics' THEN p.clinical_summary->'pregnancy_dating'->>'trimester' ELSE NULL END AS trimester,
            p.first_visit,
            p.is_active
        FROM (
            SELECT * FROM patient_level_tasks
            UNION ALL
            SELECT * FROM visit_level_tasks
        ) t
        LEFT JOIN public.patient_visits pv ON t.visit_id = pv.id
        LEFT JOIN public.prescriptions pr ON pv.prescription_id = pr.id
        LEFT JOIN public.centers c ON pr.center_id = c.id
        LEFT JOIN public.patients p ON t.patient_id = p.id
        WHERE c.name = %s
    )
    SELECT
        fr.task_type,
        fr.trimester,
        fr.admission_type,
        fr.admission_plan_type,
        CASE WHEN fr.task_type = 'obstetrics' AND fr.first_visit = true THEN 'first' ELSE 'multiple' END AS obst_visit_bucket
    FROM final_rows fr
    WHERE fr.is_active = true;
    """
    with conn.cursor() as cur:
        cur.execute(query, (start_ts, end_ts, center_name))
        rows = cur.fetchall()
    return [
        {
            "task_type": r[0],
            "trimester": r[1],
            "admission_type": r[2],
            "admission_plan_type": r[3],
            "obst_visit_bucket": r[4],
        }
        for r in rows
    ]


def _normalize_call_status(value):
    v = str(value or "").strip().lower()
    if v in {"connected", "connect", "connectec"}:
        return "connected"
    return v


def _normalize_call_reason(value):
    return str(value or "").strip().lower().replace("-", "_").replace(" ", "_")


def _resolve_engagement_bucket(call_reason, workflow_status, workflow_secondary_status):
    reason = _normalize_call_reason(call_reason)
    status = _normalize_call_reason(workflow_status)
    secondary = _normalize_call_reason(workflow_secondary_status)
    allowed = {"visited", "booking", "follow_up", "not_interested"}
    if reason in allowed:
        return reason
    if status in allowed:
        return status
    if secondary == "not_interested":
        return "not_interested"
    return "follow_up"


def fetch_patient_engagement_data(conn, start_date, end_date, center_name):
    query = """
    SELECT
        ch.id AS call_history_id,
        ch.patient_id,
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
        ch.call_status,
        ch.call_reason,
        sa.action_id AS selected_action_id,
        va.action_type,
        va.workflow_status,
        va.workflow_secondary_status
    FROM public.call_history ch
    LEFT JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
    LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
    LEFT JOIN public.prescriptions pr ON pr.id = pv.prescription_id
    LEFT JOIN public.centers c ON c.id = pr.center_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
      AND c.name = %s
    ORDER BY ch.patient_id, ch.id, sa.action_id;
    """
    return pd.read_sql(query, conn, params=(start_date, end_date, center_name))


def calculate_patient_engagement_metrics(df):
    preferred_order = [
        ("Admission", "ip_admission"),
        ("Obstetrics", "obstetrics"),
        ("Radiology", "radiology_test"),
        ("Lab Test", "lab_test"),
        ("Follow Up", "follow_up"),
        ("Referral", "referral"),
        ("Medication", "medication"),
        ("Vaccination", "vaccination"),
        ("Procedure", "procedure"),
    ]
    present_keys = [str(x) for x in df["action_type"].dropna().unique().tolist()] if not df.empty else []
    ordered = [(n, k) for n, k in preferred_order if k in present_keys]
    remaining = sorted([k for k in present_keys if k not in {p[1] for p in preferred_order}])
    preferred = ordered + [(k.replace("_", " ").title(), k) for k in remaining]
    if df.empty:
        metrics = {
            "Unique Patient Outreach": 0,
            "Total Patient Educated (Connected)": 0,
            "Not Connected": 0,
        }
        action_metrics = {
            n: {
                "Unique Patients Outreached": 0,
                "Unique Patients Educated (Connected)": 0,
                "Connected %": 0,
                "Not Connected": 0,
                "Not Connected %": 0,
                "Completed": 0,
                "Bookings": 0,
                "Care Impact Rate": 0,
                "Follow Up": 0,
                "Not Interested": 0,
            }
            for n, _ in preferred
        }
        return metrics, action_metrics, 0, 0, [n for n, _ in preferred]

    w = df.copy()
    w["call_status_norm"] = w["call_status"].apply(_normalize_call_status)
    w["resolved_bucket"] = w.apply(
        lambda r: _resolve_engagement_bucket(r.get("call_reason"), r.get("workflow_status"), r.get("workflow_secondary_status")),
        axis=1,
    )
    total_out = int(w["patient_id"].nunique())
    total_conn = int(w[w["call_status_norm"] == "connected"]["patient_id"].nunique())
    total_not = max(0, total_out - total_conn)
    metrics = {
        "Unique Patient Outreach": total_out,
        "Total Patient Educated (Connected)": total_conn,
        "Not Connected": total_not,
    }
    action_metrics = {}
    for name, key in preferred:
        adf = w[w["action_type"] == key].copy()
        out = int(adf["patient_id"].nunique())
        conn_df = adf[adf["call_status_norm"] == "connected"]
        con = int(conn_df["patient_id"].nunique())
        ncon = max(0, out - con)
        comp = int(conn_df[conn_df["resolved_bucket"] == "visited"]["patient_id"].nunique())
        book = int(conn_df[conn_df["resolved_bucket"] == "booking"]["patient_id"].nunique())
        fup = int(conn_df[conn_df["resolved_bucket"] == "follow_up"]["patient_id"].nunique())
        ni = int(conn_df[conn_df["resolved_bucket"] == "not_interested"]["patient_id"].nunique())
        action_metrics[name] = {
            "Unique Patients Outreached": out,
            "Unique Patients Educated (Connected)": con,
            "Connected %": pct_int(con, out),
            "Not Connected": ncon,
            "Not Connected %": pct_int(ncon, out),
            "Completed": comp,
            "Bookings": book,
            "Care Impact Rate": pct_int(comp + book, con),
            "Follow Up": fup,
            "Not Interested": ni,
        }
    return metrics, action_metrics, pct_int(total_conn, total_out), pct_int(total_not, total_out), [n for n, _ in preferred]


def write_opportunities_block(ws, start_row, end_date, total_prescriptions, rows):
    task_counts = Counter(r["task_type"] for r in rows)
    obst_rows = [r for r in rows if r["task_type"] == "obstetrics"]
    obst_trim = Counter(normalize_trimester(r["trimester"]) for r in obst_rows)
    obst_first = Counter(normalize_trimester(r["trimester"]) for r in obst_rows if r["obst_visit_bucket"] == "first")
    obst_mult = Counter(normalize_trimester(r["trimester"]) for r in obst_rows if r["obst_visit_bucket"] == "multiple")
    obst_total = len(obst_rows)

    adm_rows = [r for r in rows if r["task_type"] == "ip_admission"]
    adm_counts = Counter(normalize_admission_kind(r["admission_type"], r["admission_plan_type"]) for r in adm_rows)
    adm_total = len(adm_rows)

    r = start_row
    ws.merge_cells(f"A{r}:F{r}")
    ws[f"A{r}"] = f"Opportunities Captured - {end_date.strftime('%d %b')}"
    style_cell(ws[f"A{r}"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    r += 1
    ws.merge_cells(f"A{r}:C{r}")
    ws[f"A{r}"] = "Total Prescriptions"
    ws.merge_cells(f"D{r}:F{r}")
    ws[f"D{r}"] = int(total_prescriptions)
    for c in ["A", "B", "C", "D", "E", "F"]:
        style_cell(ws[f"{c}{r}"], fill=COLORS["header_blue"], bold=True)
    r += 1

    ws.merge_cells(f"A{r}:A{r+5}")
    ws[f"A{r}"] = "Obstetrics"
    for rr in range(r, r + 6):
        style_cell(ws[f"A{rr}"], bold=True)
    for i, head in enumerate(["Trimester", "First Visit", "Multiple Visit", "Total", "Distribution"], start=2):
        ws.cell(row=r, column=i, value=head)
        style_cell(ws.cell(row=r, column=i), bold=True)
    r += 1
    for tr in ["T1", "T2", "T3", "Others"]:
        ws[f"B{r}"] = tr
        ws[f"C{r}"] = obst_first.get(tr, 0)
        ws[f"D{r}"] = obst_mult.get(tr, 0)
        ws[f"E{r}"] = obst_trim.get(tr, 0)
        ws[f"F{r}"] = f"{pct_int(obst_trim.get(tr, 0), total_prescriptions)}%"
        for c in "BCDEF":
            style_cell(ws[f"{c}{r}"])
        r += 1
    ws[f"B{r}"] = "Total"
    ws[f"C{r}"] = sum(obst_first.values())
    ws[f"D{r}"] = sum(obst_mult.values())
    ws[f"E{r}"] = obst_total
    ws[f"F{r}"] = f"{pct_int(obst_total, total_prescriptions)}%"
    for c in "BCDEF":
        style_cell(ws[f"{c}{r}"], fill=COLORS["section_blue"], bold=True)
    r += 1

    ws.merge_cells(f"A{r}:A{r+2}")
    ws[f"A{r}"] = "Admissions"
    for rr in range(r, r + 3):
        style_cell(ws[f"A{rr}"], bold=True)
    ws[f"B{r}"] = "Surgical"
    ws.merge_cells(f"C{r}:E{r}")
    ws[f"C{r}"] = adm_counts.get("Surgical", 0)
    ws[f"F{r}"] = f"{pct_int(adm_counts.get('Surgical', 0), adm_total)}%"
    ws[f"B{r+1}"] = "Delivery"
    ws.merge_cells(f"C{r+1}:E{r+1}")
    ws[f"C{r+1}"] = adm_counts.get("Delivery", 0)
    ws[f"F{r+1}"] = f"{pct_int(adm_counts.get('Delivery', 0), adm_total)}%"
    for rr in [r, r + 1]:
        for c in "BCDEF":
            style_cell(ws[f"{c}{rr}"])
    ws[f"B{r+2}"] = "Total"
    ws.merge_cells(f"C{r+2}:E{r+2}")
    ws[f"C{r+2}"] = adm_total
    ws[f"F{r+2}"] = "100%" if adm_total else "0%"
    for c in "BCDEF":
        style_cell(ws[f"{c}{r+2}"], fill=COLORS["section_blue"], bold=True)
    r += 3

    tail = [
        ("Radiology", task_counts.get("radiology_test", 0)),
        ("Lab test", task_counts.get("lab_test", 0)),
        ("Follow up", task_counts.get("follow_up", 0)),
        ("Referral", task_counts.get("referral", 0)),
        ("Medication", task_counts.get("medication", 0)),
    ]
    for label, count in tail:
        ws.merge_cells(f"A{r}:B{r}")
        ws[f"A{r}"] = label
        ws.merge_cells(f"C{r}:E{r}")
        ws[f"C{r}"] = count
        ws[f"F{r}"] = f"{pct_int(count, total_prescriptions)}%"
        for c in ["A", "B", "C", "D", "E", "F"]:
            style_cell(ws[f"{c}{r}"], bold=(c == "A"))
        r += 1
    return r + 1


def write_patient_engagement_block(ws, start_row, metrics, action_metrics, connected_pct, not_connected_pct, end_date, title_suffix):
    action_names = list(action_metrics.keys())
    has_actions = len(action_names) > 0
    last_col = max(3, 2 + len(action_names))
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=last_col)
    ws.cell(row=start_row, column=1, value=f"Patient Engagement Performance ({end_date.strftime('%d %b')}) {title_suffix}")
    style_cell(ws.cell(row=start_row, column=1), fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    row = start_row + 1

    rows = [
        ("Unique Patient Outreach", metrics["Unique Patient Outreach"], None),
        ("Total Patient Educated (Connected)", f"{metrics['Total Patient Educated (Connected)']} ({connected_pct}%)", COLORS["light_blue_2"]),
        ("Not Connected", f"{metrics['Not Connected']} ({not_connected_pct}%)", COLORS["peach"]),
    ]
    for label, value, fill in rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=last_col)
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=3, value=value)
        style_cell(ws.cell(row=row, column=1), fill=fill, bold=True)
        style_cell(ws.cell(row=row, column=2), fill=fill)
        if has_actions:
            for c in range(3, last_col + 1):
                style_cell(ws.cell(row=row, column=c), fill=fill, bold=(c == 3))
        else:
            style_cell(ws.cell(row=row, column=3), fill=fill, bold=True)
        row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.cell(row=row, column=1, value="Action Type")
    style_cell(ws.cell(row=row, column=1), fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    style_cell(ws.cell(row=row, column=2), fill=COLORS["dark_blue"])
    if has_actions:
        for i, a in enumerate(action_names, start=3):
            ws.cell(row=row, column=i, value=a)
            style_cell(ws.cell(row=row, column=i), fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    else:
        ws.cell(row=row, column=3, value="No Actionables")
        style_cell(ws.cell(row=row, column=3), fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    row += 1

    for label, key, fill, pct_key in [
        ("Unique Patients Outreached", "Unique Patients Outreached", None, None),
        ("Unique Patients Educated (Connected)", "Unique Patients Educated (Connected)", COLORS["light_blue_2"], "Connected %"),
        ("Not Connected", "Not Connected", COLORS["peach"], "Not Connected %"),
    ]:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value=label)
        style_cell(ws.cell(row=row, column=1), fill=fill)
        style_cell(ws.cell(row=row, column=2), fill=fill)
        if has_actions:
            for i, a in enumerate(action_names, start=3):
                v = action_metrics[a][key]
                out = f"{v} ({action_metrics[a][pct_key]}%)" if pct_key else v
                ws.cell(row=row, column=i, value=out)
                style_cell(ws.cell(row=row, column=i), fill=fill)
        else:
            ws.cell(row=row, column=3, value=0 if not pct_key else "0 (0%)")
            style_cell(ws.cell(row=row, column=3), fill=fill)
        row += 1

    start_conn = row
    for label, key, fill, font_color, is_pct in [
        ("Completed", "Completed", COLORS["light_green"], COLORS["black"], False),
        ("Bookings", "Bookings", COLORS["light_green"], COLORS["black"], False),
        ("Care Impact Rate", "Care Impact Rate", COLORS["green"], COLORS["white"], True),
        ("Follow Up", "Follow Up", COLORS["light_blue_2"], COLORS["black"], False),
        ("Not Interested", "Not Interested", COLORS["red"], COLORS["white"], False),
    ]:
        ws.cell(row=row, column=2, value=label)
        style_cell(ws.cell(row=row, column=2), fill=fill, bold=True, font_color=font_color)
        if has_actions:
            for i, a in enumerate(action_names, start=3):
                v = action_metrics[a][key]
                ws.cell(row=row, column=i, value=f"{v}%" if is_pct else v)
                style_cell(ws.cell(row=row, column=i), fill=fill, bold=is_pct, font_color=font_color)
        else:
            ws.cell(row=row, column=3, value="0%" if is_pct else 0)
            style_cell(ws.cell(row=row, column=3), fill=fill, bold=is_pct, font_color=font_color)
        row += 1
    ws.merge_cells(start_row=start_conn, start_column=1, end_row=row - 1, end_column=1)
    ws.cell(row=start_conn, column=1, value="Connected\nOpportunities")
    style_cell(ws.cell(row=start_conn, column=1), bold=True)
    end_row = row - 1

    # Outer border for the full patient engagement table block.
    thick = Side(style="medium", color="000000")
    for rr in range(start_row, end_row + 1):
        for cc in range(1, last_col + 1):
            cell = ws.cell(row=rr, column=cc)
            b = cell.border
            cell.border = Border(
                left=thick if cc == 1 else b.left,
                right=thick if cc == last_col else b.right,
                top=thick if rr == start_row else b.top,
                bottom=thick if rr == end_row else b.bottom,
            )
    return row + 1


def write_prescription_graph(ws, start_row, daily_df):
    ws.merge_cells(f"A{start_row}:H{start_row}")
    ws[f"A{start_row}"] = "Daily Prescription Upload Trend"
    style_cell(ws[f"A{start_row}"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    helper_date_col = 10
    helper_val_col = 11
    ws.cell(row=start_row + 1, column=helper_date_col, value="Date")
    ws.cell(row=start_row + 1, column=helper_val_col, value="Prescriptions")
    r = start_row + 2
    ws.cell(row=r, column=helper_date_col, value="")
    ws.cell(row=r, column=helper_val_col, value=0)
    style_cell(ws.cell(row=r, column=helper_date_col))
    style_cell(ws.cell(row=r, column=helper_val_col))
    r += 1
    for _, row in daily_df.iterrows():
        ws.cell(row=r, column=helper_date_col, value=pd.to_datetime(row["prescription_date"]).strftime("%d-%b"))
        ws.cell(row=r, column=helper_val_col, value=int(row["unique_count"]))
        style_cell(ws.cell(row=r, column=helper_date_col))
        style_cell(ws.cell(row=r, column=helper_val_col))
        r += 1

    from openpyxl.chart.label import DataLabelList

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Prescription Upload Trend"
    chart.y_axis.title = " Prescriptions "
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.majorTickMark = "out"
    chart.x_axis.minorTickMark = "none"
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.tickMarkSkip = 1
    chart.x_axis.crosses = "min"
    chart.x_axis.delete = False
    chart.y_axis.crosses = "autoZero"
    chart.legend = None
    chart.plot_visible_only = True
    chart.gapWidth = 220
    chart.overlap = 0
    chart.y_axis.majorGridlines = None
    data = Reference(ws, min_col=helper_val_col, min_row=start_row + 1, max_row=r - 1, max_col=helper_val_col)
    cats = Reference(ws, min_col=helper_date_col, min_row=start_row + 2, max_row=r - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = "0B5394"
        s.graphicalProperties.line.solidFill = "000000"
        s.graphicalProperties.line.w = 12700
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.showCatName = False
        s.dLbls.showSerName = False
        s.dLbls.showPercent = False
        s.dLbls.showLegendKey = False
        s.dLbls.position = "outEnd"
    chart.height = 10
    chart.width = 20
    ws.add_chart(chart, f"A{start_row + 1}")
    ws.column_dimensions[get_column_letter(helper_date_col)].width = 12
    ws.column_dimensions[get_column_letter(helper_val_col)].width = 14
    return start_row + 20


def write_userwise_upload_block(ws, start_row, uploader_rows, end_date):
    ws.merge_cells(f"A{start_row}:E{start_row}")
    ws[f"A{start_row}"] = f"User-wise Prescription Upload Trend - {end_date.strftime('%d %b')}"
    style_cell(ws[f"A{start_row}"], fill=COLORS["dark_blue"], bold=True, font_color=COLORS["white"])
    ws[f"A{start_row+1}"] = "Uploader"
    ws[f"B{start_row+1}"] = "Count"
    ws[f"C{start_row+1}"] = "Distribution"
    for c in ["A", "B", "C"]:
        style_cell(ws[f"{c}{start_row+1}"], fill=COLORS["header_blue"], bold=True)
    total = sum(int(r[1]) for r in uploader_rows) if uploader_rows else 0
    row = start_row + 2
    for uploader, count in uploader_rows:
        ws[f"A{row}"] = str(uploader)
        ws[f"B{row}"] = int(count)
        ws[f"C{row}"] = f"{pct_int(int(count), total)}%"
        for c in ["A", "B", "C"]:
            style_cell(ws[f"{c}{row}"])
        row += 1
    ws[f"A{row}"] = "Total"
    ws[f"B{row}"] = int(total)
    ws[f"C{row}"] = "100%" if total else "0%"
    for c in ["A", "B", "C"]:
        style_cell(ws[f"{c}{row}"], fill=COLORS["section_blue"], bold=True)
    return row + 2


def build_sheet(ws, mode, end_date, daily_df, uploader_rows, opp_total, opp_rows, pe_tuple):
    for col, width in {"A": 26, "B": 16, "C": 16, "D": 16, "E": 14, "F": 14}.items():
        ws.column_dimensions[col].width = width
    row = 1
    if mode == "graph":
        row = write_prescription_graph(ws, row, daily_df)
        row += 2
    else:
        row = write_userwise_upload_block(ws, row, uploader_rows, end_date)
    row = write_opportunities_block(ws, row, end_date, opp_total, opp_rows)
    metrics, action_metrics, c_pct, n_pct, _ = pe_tuple
    write_patient_engagement_block(ws, row, metrics, action_metrics, c_pct, n_pct, end_date, "")


def collect_center_data(conn, start_date, end_date, center_name):
    mtd_start = start_date.replace(day=1)
    daily_df = fetch_daily_prescription_count(conn, mtd_start, end_date, center_name)
    uploader_rows = fetch_uploader_breakup(conn, start_date, end_date, center_name)
    opp_total = fetch_total_prescriptions(conn, start_date, end_date, center_name)
    opp_rows = fetch_opportunity_rows(conn, start_date, end_date, center_name)
    pe_df = fetch_patient_engagement_data(conn, start_date, end_date, center_name)
    pe_tuple = calculate_patient_engagement_metrics(pe_df)
    return daily_df, uploader_rows, opp_total, opp_rows, pe_tuple


def main():
    print("\n" + "=" * 90)
    print("MOTHERHOOD REPORT".center(90))
    print("=" * 90 + "\n")
    start_date, end_date = ask_inputs()

    conn = get_db_connection()
    try:
        ggn = collect_center_data(conn, start_date, end_date, "Motherhood_Gurugram")
        blr = collect_center_data(conn, start_date, end_date, "Motherhood_Banglore")
    finally:
        conn.close()

    wb = Workbook()
    wb.remove(wb.active)

    ws1 = wb.create_sheet("ahh-ggn")
    build_sheet(ws1, "graph", end_date, ggn[0], ggn[1], ggn[2], ggn[3], ggn[4])

    ws2 = wb.create_sheet("ahh-blr")
    build_sheet(ws2, "userwise", end_date, blr[0], blr[1], blr[2], blr[3], blr[4])

    reports_dir = "reports"
    if not os.path.exists(reports_dir):
        os.makedirs(reports_dir)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(
        reports_dir,
        f"Motherhood_Report_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx",
    )
    wb.save(filename)
    print(f"Report created: {filename}")
    print(f"Sheets: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()
