import psycopg2
import pandas as pd
from datetime import datetime
import os

conn = psycopg2.connect(
    host='34.93.65.151',
    port=5432,
    dbname='batra-pilot',
    user='postgres',
    password=')IKS]x2fkTk7Uj6i'
)

TASK_TYPES = {
    'ip_admission':    'NI - IP Admission',
    'procedure':       'NI - Procedure',
    'follow_up':       'NI - Follow Up',
    'radiology_test':  'NI - Radiology',
}

QUERY = """
    SELECT
        p.id                                            AS "Patient ID",
        p.client_uhid                                   AS "Client UHID",
        p.name                                          AS "Patient Name",
        p.phone                                         AS "Phone",
        pv.department                                   AS "Department",
        pv.doctor_name                                  AS "Doctor",
        CONCAT(u.first_name, ' ', u.last_name)          AS "Agent Name",
        va.title                                        AS "Task Title",
        va.description                                  AS "Task Description",
        ch.remarks                                      AS "Remarks",
        ch.action_type                                  AS "Action Type",
        p.last_visit_date                               AS "Last Visit Date",
        va.follow_up_date                               AS "Follow Up Date",
        va.status_action_date                           AS "Status Action Date"
    FROM visits_actions va
    JOIN task_types tt ON va.task_type_id = tt.id
    JOIN patients p ON va.patient_id = p.id
    LEFT JOIN patient_visits pv ON va.visit_id = pv.id
    LEFT JOIN users u ON va.agent_id = u.id
    LEFT JOIN LATERAL (
        SELECT
            ch.remarks,
            ch.meta_data->>'action'     AS action_type
        FROM call_history ch
        WHERE EXISTS (
            SELECT 1
            FROM jsonb_array_elements_text(ch.meta_data->'selected_actions') sa
            WHERE sa = va.id::text
        )
        ORDER BY ch.created_at DESC
        LIMIT 1
    ) ch ON true
    WHERE va.workflow_status = 'not_interested'
      AND tt.task_type_code = %(task_type_code)s
    ORDER BY va.updated_at DESC
"""

today = datetime.now().strftime('%d-%b-%Y')
output_file = f"Batra_NI_Report_{today}_v3.xlsx"

print(f"Generating NI report: {output_file}")

with pd.ExcelWriter(output_file, engine='xlsxwriter') as writer:
    workbook = writer.book

    # Formats
    header_fmt = workbook.add_format({
        'bold': True,
        'bg_color': '#1F3864',
        'font_color': '#FFFFFF',
        'border': 1,
        'text_wrap': True,
        'valign': 'vcenter',
        'align': 'center',
    })
    cell_fmt = workbook.add_format({'border': 1, 'valign': 'vcenter', 'text_wrap': True})
    date_fmt = workbook.add_format({'border': 1, 'valign': 'vcenter', 'num_format': 'dd-mmm-yyyy'})
    datetime_fmt = workbook.add_format({'border': 1, 'valign': 'vcenter', 'num_format': 'dd-mmm-yyyy hh:mm'})

    # Tab colors per sheet
    tab_colors = {
        'ip_admission':   '#C00000',
        'procedure':      '#ED7D31',
        'follow_up':      '#2E75B6',
        'radiology_test': '#70AD47',
    }

    for task_code, sheet_name in TASK_TYPES.items():
        print(f"  Fetching {sheet_name}...")
        df = pd.read_sql(QUERY, conn, params={'task_type_code': task_code})

        if df.empty:
            print(f"    No records found.")
            # Write empty sheet with header
            df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
            worksheet = writer.sheets[sheet_name]
            worksheet.set_tab_color(tab_colors[task_code])
            continue

        # Strip timezone from datetime cols for Excel compatibility
        for col in df.columns:
            if pd.api.types.is_datetime64_any_dtype(df[col]):
                df[col] = pd.to_datetime(df[col]).dt.tz_localize(None)

        df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1, header=False)
        worksheet = writer.sheets[sheet_name]
        worksheet.set_tab_color(tab_colors[task_code])

        # Write header row with formatting
        for col_num, col_name in enumerate(df.columns):
            worksheet.write(1, col_num, col_name, header_fmt)

        # Apply cell formatting and auto-width
        col_widths = [max(len(str(col)), 10) for col in df.columns]
        for row_num, row in enumerate(df.itertuples(index=False), start=2):
            for col_num, val in enumerate(row):
                col_name = df.columns[col_num]
                if val is None or (isinstance(val, float) and pd.isna(val)):
                    worksheet.write_blank(row_num, col_num, None, cell_fmt)
                elif 'Date' in col_name or 'At' in col_name:
                    if isinstance(val, (pd.Timestamp,)):
                        worksheet.write_datetime(row_num, col_num, val.to_pydatetime(), datetime_fmt)
                    else:
                        worksheet.write(row_num, col_num, str(val) if val else '', cell_fmt)
                else:
                    worksheet.write(row_num, col_num, val, cell_fmt)
                # Track column width
                cell_len = len(str(val)) if val is not None else 0
                col_widths[col_num] = min(max(col_widths[col_num], cell_len), 40)

        # Set column widths
        for col_num, width in enumerate(col_widths):
            worksheet.set_column(col_num, col_num, width + 2)

        # Freeze top 2 rows (row 0 = summary, row 1 = header)
        worksheet.freeze_panes(2, 0)

        # Add summary in row 0
        summary_fmt = workbook.add_format({
            'bold': True, 'bg_color': '#F2F2F2', 'font_size': 11,
            'border': 1, 'align': 'left', 'valign': 'vcenter'
        })
        worksheet.merge_range(0, 0, 0, len(df.columns) - 1,
            f"{sheet_name}  |  Total NI Records: {len(df)}  |  Exported: {today}",
            summary_fmt)
        worksheet.set_row(0, 20)
        worksheet.set_row(1, 30)

        print(f"    {len(df)} records written.")

print(f"\nDone! Report saved: {os.path.abspath(output_file)}")
conn.close()
