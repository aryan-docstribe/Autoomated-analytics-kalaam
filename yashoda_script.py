import os
from datetime import datetime
from datetime import timedelta

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

load_dotenv()

COLORS = {
    "dark_blue": "1F4E78",
    "light_blue": "D6E4F5",
    "light_blue_2": "D9E2F3",
    "peach": "FCE4D6",
    "green": "70AD47",
    "light_green": "C6E0B4",
    "red": "C00000",
    "orange": "FFC000",
    "white": "FFFFFF",
    "black": "000000",
}

L2_USER_IDS = {
    "5oyms7zoVub9ItIp24O02Br3KLk2",
    "DiO4ADDVHQNMvk6J7qBsMbte9293",
    "t9PhlPUuLlP2MlVO0PbH7hKNCQq1",
    "jvx0QCUiE2PEdBCrgspc8ofhim83",
}
ARF_ACTIONS = ["Radiology", "Lab Test"]
ARF_ACTION_KEYS = {"radiology_test", "lab_test"}


def get_db_connection():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        database="yashoda-pilot",
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        port=os.getenv("DB_PORT", 5432),
    )


def validate_date(date_str):
    try:
        return datetime.strptime(date_str, "%d-%m-%Y")
    except ValueError:
        return None


def apply_cell_style(cell, bg_color=None, font_color="000000", bold=False, align_h="left", align_v="center"):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")
    cell.font = Font(name="Calibri", size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    cell.border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )


def _safe_pct(numerator, denominator):
    return int(((numerator / denominator) * 100) + 0.5) if denominator else 0


def _normalize_call_status(value):
    return str(value or "").strip().lower().replace("-", "_").replace(" ", "_")


def _normalize_call_reason(value):
    v = str(value or "").strip().lower().replace("-", "_").replace(" ", "_")
    mapping = {
        "visited": "visited",
        "completed": "visited",
        "booked": "booking",
        "booking_done": "booking",
        "booking": "booking",
        "followup": "follow_up",
        "follow_up": "follow_up",
        "notinterested": "not_interested",
        "not_interested": "not_interested",
        "radiology": "radiology_test",
        "radiology_test": "radiology_test",
        "lab": "lab_test",
        "lab_test": "lab_test",
        "lab_tests": "lab_test",
        "admission": "ip_admission",
        "ip_admission": "ip_admission",
    }
    return mapping.get(v, v)


def _resolve_engagement_bucket(_call_reason, workflow_status, workflow_secondary_status):
    """
    Determine bucket using ONLY visits_actions fields (workflow_status,
    workflow_secondary_status).  call_reason from call_history is ignored
    because it is just what the agent typed — not the source of truth.
    """
    status = _normalize_call_reason(workflow_status)
    secondary = _normalize_call_reason(workflow_secondary_status)
    allowed = {"visited", "booking", "follow_up", "not_interested"}

    if status in allowed:
        return status
    if secondary == "not_interested":
        return "not_interested"
    return "follow_up"


def _normalize_action_name(action_key):
    mapping = {
        "radiology_test": "Radiology",
        "lab_test": "Lab Test",
    }
    return mapping.get(action_key, str(action_key or "").replace("_", " ").title())


def fetch_filtered_engagement_data(start_date, end_date, level):
    conn = get_db_connection()
    try:
        query = """
        WITH filtered_users AS (
            SELECT
                u.id,
                COALESCE(NULLIF(TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))), ''), 'Unknown') AS counsellor_name
            FROM public.users u
            WHERE (
                %s = 'L2' AND u.id = ANY(%s::text[])
            ) OR (
                %s = 'L1' AND u.id <> ALL(%s::text[])
            )
        )
        SELECT
            ch.id AS call_history_id,
            ch.patient_id,
            ch.created_by_id,
            fu.counsellor_name,
            (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date AS call_date,
            ch.call_status,
            ch.call_reason,
            ch.meta_data,
            sa.action_id AS selected_action_id,
            va.action_type,
            va.status AS visit_action_status,
            va.workflow_status,
            va.workflow_secondary_status,
            va.follow_up_date,
            va.created_at AS action_created_at
        FROM public.call_history ch
        INNER JOIN filtered_users fu
            ON fu.id = ch.created_by_id
        LEFT JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa
            ON ch.meta_data ? 'selected_actions'
        LEFT JOIN public.visits_actions va
            ON va.id::text = sa.action_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
        ORDER BY fu.counsellor_name, ch.patient_id, ch.id, sa.action_id
        """

        df = pd.read_sql(
            query,
            conn,
            params=(level, list(L2_USER_IDS), level, list(L2_USER_IDS), start_date, end_date),
        )
        return df
    finally:
        conn.close()


def fetch_pending_counts(cutoff_date, level):
    """Fetch pending counts for radiology/lab as of cutoff_date."""
    conn = get_db_connection()
    try:
        ids = list(L2_USER_IDS)
        if level == "L2":
            agent_clause = "va.agent_id = ANY(%s::text[])"
            agent_params = [ids]
        else:
            agent_clause = "va.agent_id <> ALL(%s::text[])"
            agent_params = [ids]

        base_query = f"""
        SELECT COUNT(DISTINCT va.patient_id) AS pending_count
        FROM public.visits_actions va
        WHERE {agent_clause}
          AND va.action_type = %s
          AND (
                (
                    va.workflow_status = 'new'
                    AND va.workflow_secondary_status = 'new'
                    AND va.created_at::date < %s::date
                )
                OR
                (
                    va.workflow_status IN (
                        'follow_up',
                        'booking',
                        'insurance_loan_pending',
                        'waiting_for_doctor_reports',
                        'second_opinion',
                        'cost_help'
                    )
                    AND va.follow_up_date::date <= %s::date
                )
                OR
                (
                    va.workflow_status = 'new'
                    AND va.workflow_secondary_status IN ('couldnt_reach_patient', 'couldnt_reach')
                    AND va.follow_up_date::date <= %s::date
                )
              )
        """

        result = {"Radiology": 0, "Lab Test": 0}
        for action_key, action_label in [("radiology_test", "Radiology"), ("lab_test", "Lab Test")]:
            params = agent_params + [action_key, cutoff_date, cutoff_date, cutoff_date]
            cur = conn.cursor()
            cur.execute(base_query, params)
            row = cur.fetchone()
            result[action_label] = int(row[0] or 0)
            cur.close()
        return result
    finally:
        conn.close()


def calculate_overall_metrics(df):
    if df.empty:
        metrics = {
            "Unique Patient Outreach": 0,
            "Total Patient Educated (Connected)": 0,
            "Not Connected": 0,
        }
        action_metrics = {
            action: {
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
            for action in ARF_ACTIONS
        }
        return metrics, action_metrics, 0, 0

    # --- Top-level: ALL calls (not just ARF) ---
    all_df = df.copy()
    all_df["call_status_norm"] = all_df["call_status"].apply(_normalize_call_status)
    # Dedup to one row per call_history_id (remove action-expansion duplicates)
    call_level = all_df.sort_values(["call_history_id"]).drop_duplicates(subset=["call_history_id"], keep="first")
    # Latest call per patient per day
    latest_patient_day_df = (
        call_level.sort_values(["patient_id", "call_date", "call_history_id"], ascending=[True, True, False])
        .drop_duplicates(subset=["patient_id", "call_date"], keep="first")
    )

    total_outreach = int(latest_patient_day_df["patient_id"].nunique())
    total_connected = int(
        latest_patient_day_df[latest_patient_day_df["call_status_norm"] == "connected"]["patient_id"].nunique()
    )
    total_not_connected = max(0, total_outreach - total_connected)

    metrics = {
        "Unique Patient Outreach": total_outreach,
        "Total Patient Educated (Connected)": total_connected,
        "Not Connected": total_not_connected,
    }

    # --- Action-level: only rows mapped to visits_actions with ARF action_type ---
    arf_df = df[df["action_type"].isin(ARF_ACTION_KEYS)].copy()
    arf_df["call_status_norm"] = arf_df["call_status"].apply(_normalize_call_status)
    # Use call_reason from call_history (same logic as counsellor_attempts ARF)
    arf_df["resolved_bucket"] = arf_df["call_reason"].apply(_normalize_call_reason)

    action_metrics = {}
    priority_map = {"visited": 1, "booking": 2, "follow_up": 3, "not_interested": 4}
    for action_name in ARF_ACTIONS:
        action_key = {
            "Radiology": "radiology_test",
            "Lab Test": "lab_test",
        }[action_name]
        action_df = arf_df[arf_df["action_type"] == action_key].copy()

        if action_df.empty:
            action_metrics[action_name] = {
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
            continue

        action_df["priority"] = action_df["resolved_bucket"].map(priority_map).fillna(99)
        priority_df = (
            action_df.sort_values(["patient_id", "call_date", "priority", "call_history_id"], ascending=[True, True, True, False])
            .drop_duplicates(subset=["patient_id", "call_date"], keep="first")
        )
        latest_action_df = (
            action_df.sort_values(["patient_id", "call_date", "call_history_id"], ascending=[True, True, False])
            .drop_duplicates(subset=["patient_id", "call_date"], keep="first")
        )

        outreach = int(priority_df["patient_id"].nunique())
        connected = int(latest_action_df[latest_action_df["call_status_norm"] == "connected"]["patient_id"].nunique())
        not_connected = max(0, outreach - connected)

        completed = int(priority_df[priority_df["resolved_bucket"] == "visited"]["patient_id"].nunique())
        bookings = int(priority_df[priority_df["resolved_bucket"] == "booking"]["patient_id"].nunique())
        follow_up = int(priority_df[priority_df["resolved_bucket"] == "follow_up"]["patient_id"].nunique())
        not_interested = int(
            priority_df[priority_df["resolved_bucket"] == "not_interested"]["patient_id"].nunique()
        )

        action_metrics[action_name] = {
            "Unique Patients Outreached": outreach,
            "Unique Patients Educated (Connected)": connected,
            "Connected %": _safe_pct(connected, outreach),
            "Not Connected": not_connected,
            "Not Connected %": _safe_pct(not_connected, outreach),
            "Completed": completed,
            "Bookings": bookings,
            "Care Impact Rate": _safe_pct(completed + bookings, connected),
            "Follow Up": follow_up,
            "Not Interested": not_interested,
        }

    return metrics, action_metrics, _safe_pct(total_connected, total_outreach), _safe_pct(total_not_connected, total_outreach)


def build_counsellor_metrics(df):
    if df.empty:
        return {}

    # Top-level per agent: ALL calls (not just ARF)
    all_df = df.copy()
    all_df["call_status_norm"] = all_df["call_status"].apply(_normalize_call_status)
    # Dedup action-expansion
    all_call_level = all_df.sort_values(["call_history_id"]).drop_duplicates(subset=["call_history_id"], keep="first")

    # ARF rows for action-level metrics
    arf_df = df[df["action_type"].isin(ARF_ACTION_KEYS)].copy()
    if arf_df.empty:
        return {}
    arf_df["call_status_norm"] = arf_df["call_status"].apply(_normalize_call_status)
    arf_df["resolved_bucket"] = arf_df["call_reason"].apply(_normalize_call_reason)
    arf_df["action_name"] = arf_df["action_type"].apply(_normalize_action_name)
    arf_df["priority"] = arf_df["resolved_bucket"].map({"visited": 1, "booking": 2, "follow_up": 3, "not_interested": 4}).fillna(99)

    metrics_by_agent = {}
    for agent in sorted(all_call_level["counsellor_name"].dropna().unique().tolist()):
        # Top-level: from all calls
        agent_all = all_call_level[all_call_level["counsellor_name"] == agent].copy()
        latest_agent = (
            agent_all.sort_values(["patient_id", "call_date", "call_history_id"], ascending=[True, True, False])
            .drop_duplicates(subset=["patient_id", "call_date"], keep="first")
        )
        outreach = int(latest_agent["patient_id"].nunique())
        connected = int(latest_agent[latest_agent["call_status_norm"] == "connected"]["patient_id"].nunique())
        not_connected = max(0, outreach - connected)

        # Action-level: from ARF rows only
        agent_df = arf_df[arf_df["counsellor_name"] == agent].copy()

        action_metrics = {}
        for action_name in ARF_ACTIONS:
            action_df = agent_df[agent_df["action_name"] == action_name].copy()
            if action_df.empty:
                action_metrics[action_name] = {
                    "outreach": 0,
                    "connected": 0,
                    "connected_pct": 0,
                    "not_connected": 0,
                    "not_connected_pct": 0,
                    "completed": 0,
                    "bookings": 0,
                    "care_impact_rate": 0,
                    "follow_up": 0,
                    "not_interested": 0,
                }
                continue

            priority_df = (
                action_df.sort_values(["patient_id", "call_date", "priority", "call_history_id"], ascending=[True, True, True, False])
                .drop_duplicates(subset=["patient_id", "call_date"], keep="first")
            )
            latest_action_df = (
                action_df.sort_values(["patient_id", "call_date", "call_history_id"], ascending=[True, True, False])
                .drop_duplicates(subset=["patient_id", "call_date"], keep="first")
            )
            a_outreach = int(priority_df["patient_id"].nunique())
            a_connected = int(latest_action_df[latest_action_df["call_status_norm"] == "connected"]["patient_id"].nunique())
            a_not_connected = max(0, a_outreach - a_connected)

            completed = int(priority_df[priority_df["resolved_bucket"] == "visited"]["patient_id"].nunique())
            bookings = int(priority_df[priority_df["resolved_bucket"] == "booking"]["patient_id"].nunique())
            follow_up = int(priority_df[priority_df["resolved_bucket"] == "follow_up"]["patient_id"].nunique())
            not_interested = int(
                priority_df[priority_df["resolved_bucket"] == "not_interested"]["patient_id"].nunique()
            )

            action_metrics[action_name] = {
                "outreach": a_outreach,
                "connected": a_connected,
                "connected_pct": _safe_pct(a_connected, a_outreach),
                "not_connected": a_not_connected,
                "not_connected_pct": _safe_pct(a_not_connected, a_outreach),
                "completed": completed,
                "bookings": bookings,
                "care_impact_rate": _safe_pct(completed + bookings, a_connected),
                "follow_up": follow_up,
                "not_interested": not_interested,
            }

        metrics_by_agent[agent] = {
            "outreach": outreach,
            "connected": connected,
            "connected_pct": _safe_pct(connected, outreach),
            "not_connected": not_connected,
            "not_connected_pct": _safe_pct(not_connected, outreach),
            "actions": action_metrics,
        }

    return metrics_by_agent


def create_patient_engagement_sheet(wb, metrics, action_metrics, connected_pct, not_connected_pct, end_date, level):
    ws = wb.create_sheet(f"Patient Engagement {level}")
    last_col = 2 + len(ARF_ACTIONS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = f"Patient Engagement Performance ({end_date.strftime('%d %b')}) - {level}"
    apply_cell_style(ws["A1"], bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")

    rows = [
        ("Unique Patient Outreach", metrics["Unique Patient Outreach"], None),
        ("Total Patient Educated (Connected)", f"{metrics['Total Patient Educated (Connected)']} ({connected_pct}%)", COLORS["light_blue_2"]),
        ("Not Connected", f"{metrics['Not Connected']} ({not_connected_pct}%)", COLORS["peach"]),
    ]

    row = 2
    for label, value, color in rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=last_col)
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=3, value=value)
        apply_cell_style(ws.cell(row=row, column=1), bg_color=color, bold=True, align_h="center")
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color)
        for col in range(3, last_col + 1):
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, bold=(col == 3), align_h="center")
        row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.cell(row=row, column=1, value="Action Type")
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")
    apply_cell_style(ws.cell(row=row, column=2), bg_color=COLORS["dark_blue"])
    for col, action_name in enumerate(ARF_ACTIONS, start=3):
        ws.cell(row=row, column=col, value=action_name)
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")
    row += 1

    metric_rows = [
        ("Unique Patients Outreached", "Unique Patients Outreached", None, False),
        ("Unique Patients Educated (Connected)", "Unique Patients Educated (Connected)", COLORS["light_blue_2"], True),
        ("Not Connected", "Not Connected", COLORS["peach"], True),
    ]
    for label, key, color, with_pct in metric_rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value=label)
        apply_cell_style(ws.cell(row=row, column=1), bg_color=color, align_h="center")
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color)
        for col, action_name in enumerate(ARF_ACTIONS, start=3):
            val = action_metrics[action_name][key]
            if with_pct:
                pct_key = "Connected %" if key == "Unique Patients Educated (Connected)" else "Not Connected %"
                display = f"{val} ({action_metrics[action_name][pct_key]}%)"
            else:
                display = val
            ws.cell(row=row, column=col, value=display)
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, align_h="center")
        row += 1

    start_connected_row = row
    connected_rows = [
        ("Completed", "Completed", COLORS["light_green"], COLORS["black"], False),
        ("Bookings", "Bookings", COLORS["light_green"], COLORS["black"], False),
        ("Care Impact Rate", "Care Impact Rate", COLORS["green"], COLORS["white"], True),
        ("Follow Up", "Follow Up", COLORS["light_blue_2"], COLORS["black"], False),
        ("Not Interested", "Not Interested", COLORS["red"], COLORS["white"], False),
    ]
    for label, key, color, font_color, is_pct in connected_rows:
        ws.cell(row=row, column=2, value=label)
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color, font_color=font_color, bold=True, align_h="center")
        for col, action_name in enumerate(ARF_ACTIONS, start=3):
            val = action_metrics[action_name][key]
            ws.cell(row=row, column=col, value=f"{val}%" if is_pct else val)
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, font_color=font_color, bold=is_pct, align_h="center")
        row += 1

    ws.merge_cells(start_row=start_connected_row, start_column=1, end_row=row - 1, end_column=1)
    ws.cell(row=start_connected_row, column=1, value="Connected\nOpportunities")
    apply_cell_style(ws.cell(row=start_connected_row, column=1), bold=True, align_h="center", align_v="center")

    for col, width in {"A": 22, "B": 28, "C": 16, "D": 16}.items():
        ws.column_dimensions[col].width = width


def _write_patient_engagement_block(
    ws,
    start_row,
    metrics,
    action_metrics,
    connected_pct,
    not_connected_pct,
    end_date,
    level,
    pending_counts,
):
    last_col = 2 + len(ARF_ACTIONS)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=last_col)
    ws.cell(row=start_row, column=1, value=f"Patient Engagement Performance ({end_date.strftime('%d %b')}) - {level}")
    apply_cell_style(ws.cell(row=start_row, column=1), bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")

    rows = [
        ("Unique Patient Outreach", metrics["Unique Patient Outreach"], None),
        ("Total Patient Educated (Connected)", f"{metrics['Total Patient Educated (Connected)']} ({connected_pct}%)", COLORS["light_blue_2"]),
        ("Not Connected", f"{metrics['Not Connected']} ({not_connected_pct}%)", COLORS["peach"]),
    ]

    row = start_row + 1
    for label, value, color in rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=last_col)
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=3, value=value)
        apply_cell_style(ws.cell(row=row, column=1), bg_color=color, bold=True, align_h="center")
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color)
        for col in range(3, last_col + 1):
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, bold=(col == 3), align_h="center")
        row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.cell(row=row, column=1, value="Action Type")
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")
    apply_cell_style(ws.cell(row=row, column=2), bg_color=COLORS["dark_blue"])
    for col, action_name in enumerate(ARF_ACTIONS, start=3):
        ws.cell(row=row, column=col, value=action_name)
        apply_cell_style(ws.cell(row=row, column=col), bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")
    row += 1

    metric_rows = [
        ("Unique Patients Outreached", "Unique Patients Outreached", None, False),
        ("Unique Patients Educated (Connected)", "Unique Patients Educated (Connected)", COLORS["light_blue_2"], True),
        ("Not Connected", "Not Connected", COLORS["peach"], True),
    ]
    for label, key, color, with_pct in metric_rows:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value=label)
        apply_cell_style(ws.cell(row=row, column=1), bg_color=color, align_h="center")
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color)
        for col, action_name in enumerate(ARF_ACTIONS, start=3):
            val = action_metrics[action_name][key]
            if with_pct:
                pct_key = "Connected %" if key == "Unique Patients Educated (Connected)" else "Not Connected %"
                display = f"{val} ({action_metrics[action_name][pct_key]}%)"
            else:
                display = val
            ws.cell(row=row, column=col, value=display)
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, align_h="center")
        row += 1

    start_connected_row = row
    connected_rows = [
        ("Completed", "Completed", COLORS["light_green"], COLORS["black"], False),
        ("Bookings", "Bookings", COLORS["light_green"], COLORS["black"], False),
        ("Care Impact Rate", "Care Impact Rate", COLORS["green"], COLORS["white"], True),
        ("Follow Up", "Follow Up", COLORS["light_blue_2"], COLORS["black"], False),
        ("Not Interested", "Not Interested", COLORS["red"], COLORS["white"], False),
        ("Pending", "Pending", COLORS["orange"], COLORS["black"], False),
    ]
    for label, key, color, font_color, is_pct in connected_rows:
        ws.cell(row=row, column=2, value=label)
        apply_cell_style(ws.cell(row=row, column=2), bg_color=color, font_color=font_color, bold=True, align_h="center")
        for col, action_name in enumerate(ARF_ACTIONS, start=3):
            if key == "Pending":
                val = int(pending_counts.get(action_name, 0))
            else:
                val = action_metrics[action_name][key]
            ws.cell(row=row, column=col, value=f"{val}%" if is_pct else val)
            apply_cell_style(ws.cell(row=row, column=col), bg_color=color, font_color=font_color, bold=is_pct, align_h="center")
        row += 1

    ws.merge_cells(start_row=start_connected_row, start_column=1, end_row=row - 1, end_column=1)
    ws.cell(row=start_connected_row, column=1, value="Connected\nOpportunities")
    apply_cell_style(ws.cell(row=start_connected_row, column=1), bold=True, align_h="center", align_v="center")

    return row + 1


def create_patient_engagement_combined_sheet(
    wb,
    metrics_l2,
    action_metrics_l2,
    connected_pct_l2,
    not_connected_pct_l2,
    pending_l2,
    metrics_l1,
    action_metrics_l1,
    connected_pct_l1,
    not_connected_pct_l1,
    pending_l1,
    end_date,
):
    ws = wb.create_sheet("Patient Engagement L2_L1")
    next_row = _write_patient_engagement_block(
        ws,
        1,
        metrics_l2,
        action_metrics_l2,
        connected_pct_l2,
        not_connected_pct_l2,
        end_date,
        "L2",
        pending_l2,
    )
    _write_patient_engagement_block(
        ws,
        next_row + 1,
        metrics_l1,
        action_metrics_l1,
        connected_pct_l1,
        not_connected_pct_l1,
        end_date,
        "L1",
        pending_l1,
    )

    for col, width in {"A": 22, "B": 28, "C": 16, "D": 16}.items():
        ws.column_dimensions[col].width = width


def build_counsellor_arf_rows(metrics_by_agent):
    rows = []
    for agent in sorted(metrics_by_agent.keys()):
        for action in ARF_ACTIONS:
            action_metrics = metrics_by_agent[agent]["actions"][action]
            if action_metrics["outreach"] <= 0:
                continue
            rows.append(
                {
                    "Counsellor": agent,
                    "Action": action,
                    "Outreach": action_metrics["outreach"],
                    "Connected": action_metrics["connected"],
                    "Connected %": f"{action_metrics['connected_pct']}%",
                    "Not Connected": action_metrics["not_connected"],
                    "Not Connected %": f"{action_metrics['not_connected_pct']}%",
                    "Completed": action_metrics["completed"],
                    "Bookings": action_metrics["bookings"],
                    "Follow Up": action_metrics["follow_up"],
                    "Not Interested": action_metrics["not_interested"],
                    "Care Impact Rate": f"{action_metrics['care_impact_rate']}%",
                }
            )
    return rows


def create_counsellor_wise_sheet(wb, metrics_by_agent, start_date, end_date, level):
    ws = wb.create_sheet(f"Counsellor Wise {level}")
    headers = [
        "Counsellor",
        "Action",
        "Outreach",
        "Connected",
        "Connected %",
        "Not Connected",
        "Not Connected %",
        "Completed",
        "Bookings",
        "Follow Up",
        "Not Interested",
        "Care Impact Rate",
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = (
        f"Patient Engagement Performance (counsellor-wise) "
        f"({start_date.strftime('%d %b')} - {end_date.strftime('%d %b')}) - {level}"
    )
    apply_cell_style(ws["A1"], bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        apply_cell_style(cell, bg_color=COLORS["dark_blue"], font_color=COLORS["white"], bold=True, align_h="center")

    rows = build_counsellor_arf_rows(metrics_by_agent)
    if not rows:
        ws["A3"] = "No counsellor data found for selected filters."
        apply_cell_style(ws["A3"], align_h="left")
    else:
        for row_idx, record in enumerate(rows, start=3):
            for col_idx, header in enumerate(headers, start=1):
                value = record[header]
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                bg_color = None
                font_color = COLORS["black"]
                bold = False

                if header in {"Connected", "Connected %"}:
                    bg_color = COLORS["light_blue_2"]
                elif header in {"Not Connected", "Not Connected %"}:
                    bg_color = COLORS["peach"]
                elif header in {"Completed", "Bookings"}:
                    bg_color = COLORS["light_green"]
                elif header == "Care Impact Rate":
                    bg_color = COLORS["green"]
                    font_color = COLORS["white"]
                    bold = True
                elif header == "Not Interested":
                    bg_color = COLORS["red"]
                    font_color = COLORS["white"]

                apply_cell_style(cell, bg_color=bg_color, font_color=font_color, bold=bold, align_h="center")

    widths = {
        "A": 28,
        "B": 18,
        "C": 12,
        "D": 12,
        "E": 14,
        "F": 15,
        "G": 17,
        "H": 12,
        "I": 12,
        "J": 12,
        "K": 15,
        "L": 16,
    }
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def prompt_inputs():
    while True:
        start_date_str = input("Enter START date (DD-MM-YYYY): ").strip()
        start_date = validate_date(start_date_str)
        if start_date:
            break
        print("Invalid date format. Use DD-MM-YYYY.")

    while True:
        end_date_str = input("Enter END date (DD-MM-YYYY): ").strip()
        end_date = validate_date(end_date_str)
        if end_date and end_date >= start_date:
            break
        print("Invalid end date. Use DD-MM-YYYY and keep it >= start date.")

    return start_date.date(), end_date.date()


def main():
    print("\n" + "=" * 90)
    print("YASHODA PATIENT ENGAGEMENT REPORT".center(90))
    print("=" * 90 + "\n")

    start_date, end_date = prompt_inputs()

    print(f"Fetching data from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}...")
    engagement_df_l2 = fetch_filtered_engagement_data(start_date, end_date, "L2")
    engagement_df_l1 = fetch_filtered_engagement_data(start_date, end_date, "L1")
    print(f"Fetched {len(engagement_df_l2)} mapped engagement rows for L2")
    print(f"Fetched {len(engagement_df_l1)} mapped engagement rows for L1")

    metrics_l2, action_metrics_l2, connected_pct_l2, not_connected_pct_l2 = calculate_overall_metrics(engagement_df_l2)
    metrics_l1, action_metrics_l1, connected_pct_l1, not_connected_pct_l1 = calculate_overall_metrics(engagement_df_l1)

    cutoff_date = end_date - timedelta(days=1)
    pending_l2 = fetch_pending_counts(cutoff_date, "L2")
    pending_l1 = fetch_pending_counts(cutoff_date, "L1")

    wb = Workbook()
    wb.remove(wb.active)
    create_patient_engagement_combined_sheet(
        wb,
        metrics_l2,
        action_metrics_l2,
        connected_pct_l2,
        not_connected_pct_l2,
        pending_l2,
        metrics_l1,
        action_metrics_l1,
        connected_pct_l1,
        not_connected_pct_l1,
        pending_l1,
        end_date,
    )

    reports_dir = "reports"
    if not os.path.exists(reports_dir):
        os.makedirs(reports_dir)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(
        reports_dir,
        f"Yashoda_Patient_Engagement_Combined_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx",
    )
    wb.save(filename)

    print("\nReport generated successfully.")
    print(f"File saved: {filename}")
    print(f"Sheets: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()
