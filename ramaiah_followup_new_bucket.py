"""
Ramaiah pilot — raw dump of patients in the FOLLOW-UP 'new' bucket (OPD workflow).

Bucket logic — TRULY untouched follow-up cases (scoped to action_type='follow_up'):
    - visits_actions.action_type      = 'follow_up'
    - visits_actions.workflow_id       = OPD workflow (6c5aff0f-...)
    - ALL FOUR workflow status columns must be 'new' (i.e. no work done yet):
        workflow_status               = 'new'
        workflow_sub_status           = 'new'
        workflow_secondary_status     = 'new'
        workflow_secondary_sub_status = 'new'
    - patient is_active = TRUE
  => 672 distinct patients (verified 2026-06-18).

  NOTE: the earlier logic only filtered workflow_status='new' and excluded
  workflow_secondary_status='couldnt_reach'. That let in patients who had been
  worked on with any OTHER non-new secondary status. Requiring all four columns
  to be 'new' is the robust definition of an untouched ("new") case.

One row per patient (latest follow_up action). Columns:
    UHID, name, age, department, doctor, last_visit_date, clinical_summary (raw JSON),
    due_date (from visits_actions).
"""
import json
import psycopg2
import psycopg2.extras
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OPD_WORKFLOW_ID = '6c5aff0f-ca94-4d82-a87b-fa7cb8c3f215'
OUTPUT_FILE = "c:/Users/Aryan/OneDrive/Desktop/wp-web-Automated-analytics/Ramaiah_Followup_New_Bucket.xlsx"

SQL = """
SELECT DISTINCT ON (p.id)
    p.id                                                  AS patient_id,
    COALESCE(p.client_uhid, p.uhid)                       AS uhid,
    p.name                                                AS patient_name,
    p.age                                                 AS age,
    COALESCE(pv.department,  p.last_visit ->> 'department')  AS department,
    COALESCE(pv.doctor_name, p.last_visit ->> 'doctor_name') AS doctor,
    p.last_visit_date                                     AS last_visit_date,
    p.clinical_summary                                    AS clinical_summary,
    p.ip_potential_metrics                                AS ip_potential_metrics,
    p.ip_conversion_probability                           AS ip_conversion_probability,
    va.due_date                                           AS due_date
FROM visits_actions va
JOIN patients p             ON p.id = va.patient_id
LEFT JOIN patient_visits pv ON pv.id = va.visit_id
WHERE va.action_type                  = 'follow_up'
  AND va.workflow_id                  = %s
  AND va.workflow_status              = 'new'
  AND va.workflow_sub_status          = 'new'
  AND va.workflow_secondary_status    = 'new'
  AND va.workflow_secondary_sub_status = 'new'
  AND p.is_active = TRUE
ORDER BY p.id, va.created_at DESC NULLS LAST;
"""


def main():
    conn = psycopg2.connect(
        host='34.93.65.151', database='ramaiah-pilot',
        user='postgres', password=')IKS]x2fkTk7Uj6i', port='5432',
    )
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(SQL, (OPD_WORKFLOW_ID,))
        rows = cur.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Follow-up New Bucket"

    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10)
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    align_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="top", wrap_text=True)
    thin = Side(style="thin", color="D9D9D9")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["Patient ID", "UHID", "Name", "Age", "Department", "Doctor",
               "Last Visit Date", "Clinical Summary (raw JSON)",
               "IP Potential Metrics (raw JSON)", "IP Conversion Probability", "Due Date"]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell

    for r in rows:
        cs = r['clinical_summary']
        cs_str = json.dumps(cs, ensure_ascii=False) if cs is not None else ""
        ipm = r['ip_potential_metrics']
        ipm_str = json.dumps(ipm, ensure_ascii=False) if ipm is not None else ""
        row_data = [
            str(r['patient_id']),
            r['uhid'] or "",
            r['patient_name'] or "",
            r['age'] or "",
            r['department'] or "",
            r['doctor'] or "",
            r['last_visit_date'].isoformat() if r['last_visit_date'] else "",
            cs_str,
            ipm_str,
            r['ip_conversion_probability'] or "",
            r['due_date'].isoformat() if r['due_date'] else "",
        ]
        ws.append(row_data)
        row_idx = ws.max_row
        for col_idx in range(1, len(row_data) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = font_data
            cell.alignment = align_left
            cell.border = border_cell

    col_widths = [38, 16, 26, 6, 22, 28, 16, 120, 80, 22, 22]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    wb.save(OUTPUT_FILE)
    print(f"Exported {len(rows)} patients -> {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
