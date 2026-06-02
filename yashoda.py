#!/usr/bin/env python3
"""
Yashoda — Combined Reports
Merged from yashoda_script.py (Patient Engagement) and yashoda_performance.py (Diagnostic Performance).

Usage:
    python yashoda.py
"""

import os
from datetime import datetime, timezone, timedelta

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# ═════════════════════════════════════════════════════════════════════════════
# SHARED CONSTANTS & HELPERS
# ═════════════════════════════════════════════════════════════════════════════

IST = timezone(timedelta(hours=5, minutes=30))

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


def get_db_connection():
    return psycopg2.connect(
        host=os.getenv("DB_HOST", "34.93.65.151"),
        database="yashoda-pilot",
        user=os.getenv("DB_USER", "postgres"),
        password=os.getenv("DB_PASSWORD", ")IKS]x2fkTk7Uj6i"),
        port=int(os.getenv("DB_PORT", 5432)),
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


# ═════════════════════════════════════════════════════════════════════════════
# SECTION 1: PATIENT ENGAGEMENT REPORT (from yashoda_script.py)
# ═════════════════════════════════════════════════════════════════════════════

L2_USER_IDS = {
    "5oyms7zoVub9ItIp24O02Br3KLk2",
    "DiO4ADDVHQNMvk6J7qBsMbte9293",
    "t9PhlPUuLlP2MlVO0PbH7hKNCQq1",
    "jvx0QCUiE2PEdBCrgspc8ofhim83",
}
ARF_ACTIONS = ["Radiology", "Lab Test"]
ARF_ACTION_KEYS = {"radiology_test", "lab_test"}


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


def prompt_engagement_inputs():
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


def run_patient_engagement_report(start_date=None, end_date=None, wb=None, save=True):
    """Add Patient Engagement sheets to `wb` (or a new workbook if None).
    If save=True and wb was created here, save to its own file.
    Returns the workbook."""
    print("\n" + "─" * 90)
    print(">> Patient Engagement section".center(90))
    print("─" * 90)

    if start_date is None or end_date is None:
        start_date, end_date = prompt_engagement_inputs()

    print(f"Fetching engagement data from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}...")
    engagement_df_l2 = fetch_filtered_engagement_data(start_date, end_date, "L2")
    engagement_df_l1 = fetch_filtered_engagement_data(start_date, end_date, "L1")
    print(f"Fetched {len(engagement_df_l2)} mapped engagement rows for L2")
    print(f"Fetched {len(engagement_df_l1)} mapped engagement rows for L1")

    metrics_l2, action_metrics_l2, connected_pct_l2, not_connected_pct_l2 = calculate_overall_metrics(engagement_df_l2)
    metrics_l1, action_metrics_l1, connected_pct_l1, not_connected_pct_l1 = calculate_overall_metrics(engagement_df_l1)

    cutoff_date = end_date - timedelta(days=1)
    pending_l2 = fetch_pending_counts(cutoff_date, "L2")
    pending_l1 = fetch_pending_counts(cutoff_date, "L1")

    created_wb_locally = wb is None
    if created_wb_locally:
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

    if save and created_wb_locally:
        reports_dir = "reports"
        if not os.path.exists(reports_dir):
            os.makedirs(reports_dir)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = os.path.join(
            reports_dir,
            f"Yashoda_Patient_Engagement_Combined_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx",
        )
        wb.save(filename)
        print(f"Patient Engagement file saved: {filename}")

    return wb


# ═════════════════════════════════════════════════════════════════════════════
# SECTION 2: DIAGNOSTIC PERFORMANCE REPORT (from yashoda_performance.py)
# ═════════════════════════════════════════════════════════════════════════════

PERF_START_DATE = "2026-01-20 00:00:00"  # IST, configurable start of overall window

DOCTOR_MAPPING = {
    "Priyanka": "Dr. Somnath Gupta",
    "Suganthi": "Dr. Dilip Nandamuri",
    "Phani":    "Dr. Dilip Singaraju",
    "Pooja":    "Dr. Sudarshan Reddy",
}

DOCTOR_ORDER = [
    "Dr. Somnath Gupta",
    "Dr. Dilip Nandamuri",
    "Dr. Dilip Singaraju",
    "Dr. Sudarshan Reddy",
]

LEVEL2_NAMES = {"Sravan", "Poornima", "Mounica", "Chary"}


def _perf_ordinal(n):
    return f"{n}{'th' if 11 <= n % 100 <= 13 else {1:'st',2:'nd',3:'rd'}.get(n % 10, 'th')}"


def _perf_fmt_date(d):
    return f"{_perf_ordinal(d.day)} {d.strftime('%b')}"


def _perf_status_counts(actions_df):
    return (
        actions_df.groupby(["doctor_name", "final_status"])
        .size()
        .unstack(fill_value=0)
    )


def _perf_build_report(rx_df, actions_df, extra_series=None):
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


def _perf_sort_doctors(report_df):
    report_df = report_df.copy()
    report_df["doctor_name"] = pd.Categorical(
        report_df["doctor_name"], categories=DOCTOR_ORDER, ordered=True
    )
    return report_df.sort_values("doctor_name").reset_index(drop=True)


def _perf_write_sheet(ws, report_df, title):
    # Excel styling constants
    TITLE_FONT_SIZE   = 18
    HEADER_FONT_SIZE  = 11
    DATA_FONT_SIZE    = 11
    OTHER_COL_WIDTH   = 16

    TEAL       = PatternFill("solid", fgColor="1B6B8A")
    LIGHT_BLUE = PatternFill("solid", fgColor="D9E8F5")
    THIN_BORDER = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )
    CENTER     = Alignment(horizontal="center", vertical="center", wrap_text=True)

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


def run_diagnostic_performance_report(start_date=None, end_date=None, wb=None, save=True):
    """Add Diagnostic Performance sheets ('Daily Report', 'Overall Report') to `wb`.
    Uses user-supplied start_date for the overall historical window, and
    end_date as 'today' for the daily report.
    If save=True and wb was created here, save to its own file."""
    print("\n" + "─" * 90)
    print(">> Diagnostic Performance section".center(90))
    print("─" * 90)

    conn = get_db_connection()

    # Resolve dates
    if end_date is None:
        end_input = input("Enter end date (DD-MM-YYYY or DD/MM/YYYY) or press Enter for today: ").strip()
        if end_input:
            end_input = end_input.replace("/", "-")
            try:
                today_ist = datetime.strptime(end_input, "%d-%m-%Y").date()
            except ValueError:
                print("Invalid date format. Using today as end date.")
                today_ist = datetime.now(IST).date()
        else:
            today_ist = datetime.now(IST).date()
    else:
        today_ist = end_date

    # Overall report always spans from PERF_START_DATE → end_date (today_ist),
    # regardless of the user-entered start_date (which is for engagement only).
    perf_start_dt_str = PERF_START_DATE
    perf_start_date_obj = datetime.strptime(PERF_START_DATE, "%Y-%m-%d %H:%M:%S").date()

    end_date_str = today_ist.strftime("%Y-%m-%d 23:59:59")
    print(f"Fetching diagnostic data from {perf_start_dt_str} to {end_date_str} (IST)")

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

    df = pd.read_sql_query(query, conn, params={"start_date": perf_start_dt_str, "end_date": end_date_str})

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
    df["doctor_name"] = df["uploader_name"].map(DOCTOR_MAPPING)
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
            "start_date": perf_start_dt_str[:10],
            "end_date": end_date_str[:10],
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
    df_actions.loc[visited_mask & df_actions["_marker_name"].isin(LEVEL2_NAMES), "final_status"] = "Level-2 Billed"
    df_actions.loc[visited_mask & ~df_actions["_marker_name"].isin(LEVEL2_NAMES), "final_status"] = "Level-1 Billed"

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

    # ── Overall Report ──────────────────────────────────────────────────────────
    overall_report = _perf_build_report(df, df_actions)
    overall_report = _perf_sort_doctors(overall_report)
    col_order_overall = [
        "doctor_name", "Prescriptions Count", "Total Investigations Advised",
        "Level-1 Billed", "Level-2 Billed",
        "Future Bookings and Follow Ups", "Pending Bookings and Follow Ups",
        "Not Interested", "Not Worked", "Prescriptions w/o investigations"
    ]
    overall_report = overall_report.reindex(columns=[c for c in col_order_overall if c in overall_report.columns], fill_value=0)

    # ── Daily Report ────────────────────────────────────────────────────────────
    df_today         = df[df["visit_date"] == today_ist]
    df_actions_today = df_actions[df_actions["visit_id"].isin(df_today["visit_id"].dropna())]

    daily_report = _perf_build_report(df_today, df_actions_today, extra_series=follow_ups_billed_today)
    daily_report = _perf_sort_doctors(daily_report)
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
    daily_title   = f"Diagnostic Report - {_perf_fmt_date(today_ist)}"
    overall_title = (
        f"Diagnostic Report - "
        f"{_perf_fmt_date(perf_start_date_obj)} "
        f"to {_perf_fmt_date(today_ist)}"
    )

    created_wb_locally = wb is None
    if created_wb_locally:
        wb = Workbook()
        wb.remove(wb.active)

    daily_ws   = wb.create_sheet("Daily Report")
    overall_ws = wb.create_sheet("Overall Report")
    _perf_write_sheet(daily_ws,   daily_report,   daily_title)
    _perf_write_sheet(overall_ws, overall_report, overall_title)

    if save and created_wb_locally:
        output_dir = r"C:\Docstribe AI\Yashoda\Scripts"
        if not os.path.isdir(output_dir):
            output_dir = os.getcwd()
        output_path = os.path.join(output_dir, f"Diagnostic_Report_{today_ist.strftime('%Y_%m_%d')}.xlsx")
        wb.save(output_path)
        print(f"Diagnostic file saved: {output_path}")

    return wb


# ═════════════════════════════════════════════════════════════════════════════
# MAIN ENTRY POINT
# ═════════════════════════════════════════════════════════════════════════════

def main():
    print("\n" + "=" * 90)
    print("YASHODA COMBINED REPORT".center(90))
    print("=" * 90 + "\n")

    start_date, end_date = prompt_engagement_inputs()

    wb = Workbook()
    wb.remove(wb.active)

    # Add Patient Engagement sheet(s)
    run_patient_engagement_report(start_date, end_date, wb=wb, save=False)

    # Add Diagnostic Performance sheets (Daily + Overall)
    run_diagnostic_performance_report(start_date, end_date, wb=wb, save=False)

    # Save combined workbook once
    reports_dir = "reports"
    if not os.path.exists(reports_dir):
        os.makedirs(reports_dir)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(
        reports_dir,
        f"Yashoda_Combined_Report_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx",
    )
    wb.save(filename)

    print("\n" + "=" * 90)
    print("Combined report generated successfully.")
    print(f"File saved: {filename}")
    print(f"Sheets:     {', '.join(wb.sheetnames)}")
    print("=" * 90)


if __name__ == "__main__":
    main()
