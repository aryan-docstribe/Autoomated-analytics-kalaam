import os
from datetime import date
from datetime import datetime

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


load_dotenv()


SQL = """
WITH cost_help_actions AS (
    SELECT
        va.*
    FROM public.visits_actions va
    WHERE lower(coalesce(va.workflow_status, '')) = 'cost_help'
),
latest_call AS (
    SELECT DISTINCT ON (cha.id)
        cha.id AS action_id,
        ch.id AS call_history_id,
        ch.call_status,
        ch.call_reason,
        ch.call_sub_reason,
        ch.remarks,
        ch.follow_up_date AS call_follow_up_date,
        ch.created_at AS call_created_at,
        ch.workflow_id AS call_workflow_id,
        ch.created_by_id AS call_created_by_id,
        ch.meta_data AS call_meta_data
    FROM cost_help_actions cha
    LEFT JOIN public.call_history ch
        ON ch.patient_id = cha.patient_id
       AND (
            ch.workflow_id = cha.workflow_id
            OR (
                ch.meta_data ? 'selected_actions'
                AND cha.id::text IN (
                    SELECT jsonb_array_elements_text(
                        CASE
                            WHEN jsonb_typeof(ch.meta_data->'selected_actions') = 'array'
                                THEN ch.meta_data->'selected_actions'
                            WHEN ch.meta_data->'selected_actions' IS NOT NULL
                                THEN jsonb_build_array(ch.meta_data->'selected_actions')
                            ELSE '[]'::jsonb
                        END
                    )
                )
            )
            OR ch.meta_data->>'task_id' = cha.id::text
            OR ch.meta_data->>'action_id' = cha.id::text
       )
    ORDER BY cha.id, ch.created_at DESC NULLS LAST
)
SELECT
    p.id::text AS patient_uuid,
    p.uhid AS patient_id_uhid,
    p.client_uhid,
    p.name AS patient_name,
    p.phone,
    p.phone_captured,
    p.secondary_phone,
    p.email,
    p.age,
    p.gender,
    p.is_active AS patient_is_active,
    p.center_id::text AS center_id,
    c.name AS center_name,
    p.workflow_id::text AS patient_workflow_id,
    pw.workflow_code AS patient_workflow_code,
    pw.workflow_name AS patient_workflow_name,
    p.workflow_type AS patient_workflow_type,
    p.workflow_status AS patient_workflow_status,
    p.workflow_sub_status AS patient_workflow_sub_status,
    p.workflow_secondary_status AS patient_workflow_secondary_status,
    p.workflow_secondary_sub_status AS patient_workflow_secondary_sub_status,
    p.follow_up_date AS patient_follow_up_date,
    p.status_action_date AS patient_status_action_date,
    p.agent_id AS patient_agent_id,
    p.agent_worked_status AS patient_agent_worked_status,
    p.agent_worked_at AS patient_agent_worked_at,
    p.created_at AS patient_created_at,
    p.updated_at AS patient_updated_at,

    cha.id::text AS workflow_action_id,
    cha.workflow_id::text AS action_workflow_id,
    aw.workflow_code AS action_workflow_code,
    aw.workflow_name AS action_workflow_name,
    cha.workflow_type AS action_workflow_type,
    cha.action_type AS task_type,
    tt.task_type_code,
    tt.task_type_name,
    cha.title AS task_title,
    cha.description AS task_description,
    cha.status AS task_status,
    cha.workflow_status AS workflow_status,
    cha.workflow_sub_status AS workflow_sub_status,
    cha.workflow_secondary_status AS workflow_secondary_status,
    cha.workflow_secondary_sub_status AS workflow_secondary_sub_status,
    cha.follow_up_date AS action_follow_up_date,
    cha.status_action_date AS action_status_action_date,
    cha.due_date AS action_due_date,
    cha.urgency,
    cha.revenue_potential,
    cha.source,
    cha.evidence,
    cha.agent_id AS action_agent_id,
    cha.agent_worked_status AS action_agent_worked_status,
    cha.agent_worked_at AS action_agent_worked_at,
    cha.created_by_id AS action_created_by_id,
    cha.acted_by_id AS action_acted_by_id,
    cha.created_at AS action_created_at,
    cha.updated_at AS action_updated_at,

    pv.id::text AS visit_id,
    pv.visit_date,
    pv.department,
    pv.doctor_name,
    pv.status AS visit_status,
    pv.workflow_id::text AS visit_workflow_id,

    lc.call_history_id::text AS call_history_id,
    lc.call_workflow_id::text AS call_workflow_id,
    lc.call_status,
    lc.call_reason,
    lc.call_sub_reason,
    lc.remarks,
    lc.call_follow_up_date,
    lc.call_created_at,
    lc.call_created_by_id,
    COALESCE(NULLIF(TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))), ''), u.email) AS call_created_by_name
FROM cost_help_actions cha
JOIN public.patients p
    ON p.id = cha.patient_id
LEFT JOIN public.patient_visits pv
    ON pv.id = cha.visit_id
LEFT JOIN public.centers c
    ON c.id = p.center_id
LEFT JOIN public.workflows pw
    ON pw.id = p.workflow_id
LEFT JOIN public.workflows aw
    ON aw.id = cha.workflow_id
LEFT JOIN public.task_types tt
    ON tt.id = cha.task_type_id
LEFT JOIN latest_call lc
    ON lc.action_id = cha.id
LEFT JOIN public.users u
    ON u.id = lc.call_created_by_id
ORDER BY
    p.name,
    p.client_uhid,
    cha.status_action_date DESC NULLS LAST,
    cha.updated_at DESC NULLS LAST;
"""


def get_connection():
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=os.getenv("DB_PORT", "5432"),
        dbname=os.getenv("DB_NAME", "ramaiah-pilot"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


def autosize(ws, max_width=55):
    for col_idx, cells in enumerate(ws.columns, start=1):
        width = 10
        for cell in cells:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(max_width, len(value) + 2))
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def style_sheet(ws):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)


def excel_safe(df):
    safe = df.copy()

    def convert_value(value):
        if isinstance(value, datetime):
            return value.replace(tzinfo=None).strftime("%Y-%m-%d %H:%M:%S")
        if isinstance(value, date):
            return value.strftime("%Y-%m-%d")
        return value

    for col in safe.columns:
        if pd.api.types.is_datetime64_any_dtype(safe[col]):
            safe[col] = safe[col].dt.strftime("%Y-%m-%d %H:%M:%S")
        elif safe[col].dtype == "object":
            safe[col] = safe[col].map(convert_value)
    return safe


def main():
    with get_connection() as conn:
        df = pd.read_sql_query(SQL, conn)

    os.makedirs("reports", exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output = os.path.join("reports", f"Cost_Help_Patients_{stamp}.xlsx")

    unique_cols = [
        "patient_uuid",
        "patient_id_uhid",
        "client_uhid",
        "patient_name",
        "phone",
        "phone_captured",
        "secondary_phone",
        "email",
        "age",
        "gender",
        "center_name",
        "patient_workflow_id",
        "patient_workflow_code",
        "patient_workflow_name",
        "patient_workflow_type",
        "patient_workflow_status",
        "patient_workflow_sub_status",
        "patient_workflow_secondary_status",
        "patient_workflow_secondary_sub_status",
        "patient_follow_up_date",
        "patient_agent_id",
        "patient_agent_worked_status",
    ]
    unique_df = (
        df.sort_values(["patient_name", "action_updated_at"], ascending=[True, False])
        .drop_duplicates(subset=["patient_uuid"], keep="first")[unique_cols]
        if not df.empty
        else pd.DataFrame(columns=unique_cols)
    )

    summary_df = pd.DataFrame(
        [
            {"metric": "Cost-help task rows", "value": len(df)},
            {"metric": "Unique patients", "value": df["patient_uuid"].nunique() if not df.empty else 0},
            {"metric": "Unique client UHIDs", "value": df["client_uhid"].nunique() if not df.empty else 0},
            {"metric": "Generated at", "value": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
        ]
    )

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        excel_safe(summary_df).to_excel(writer, sheet_name="Summary", index=False)
        excel_safe(unique_df).to_excel(writer, sheet_name="Unique Patients", index=False)
        excel_safe(df).to_excel(writer, sheet_name="Cost Help Task Rows", index=False)
        for ws in writer.book.worksheets:
            style_sheet(ws)

    print(f"Saved: {output}")
    print(f"Cost-help task rows: {len(df)}")
    print(f"Unique patients: {df['patient_uuid'].nunique() if not df.empty else 0}")
    if not df.empty:
        print("\\nDepartment breakdown:")
        print(df["department"].fillna("Unknown").value_counts().to_string())
        print("\\nTask type breakdown:")
        print(df["task_type"].fillna("Unknown").value_counts().to_string())


if __name__ == "__main__":
    main()
