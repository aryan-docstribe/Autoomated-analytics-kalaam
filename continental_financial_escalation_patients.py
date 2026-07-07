"""
Financial Escalation Patients Report — Continental Pilot DB

One row per unique patient who has a financial escalation (financial_concern,
insurance, loan, insurance_loan_pending).

Columns:
  Patient ID | Client UHID | Patient Name | Doctor | Department | Phone |
  Assigned Agent | Financial Counsellor | Remarks | Visit Date | Date Marked
"""

import os
import socket
import psycopg2
import psycopg2.extras
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

load_dotenv()


# ── DB connection ──────────────────────────────────────────────────────────────

def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        with socket.create_connection((host, int(port)), timeout=connect_timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"DB not reachable: host={host}, port={port}: {e}") from e
    conn_kwargs = {
        'host': host,
        'database': os.getenv('DB_NAME'),
        'user': os.getenv('DB_USER'),
        'password': os.getenv('DB_PASSWORD'),
        'port': port,
        'connect_timeout': connect_timeout,
    }
    if sslmode:
        conn_kwargs['sslmode'] = sslmode
    return psycopg2.connect(**conn_kwargs)


# ── Query ──────────────────────────────────────────────────────────────────────

SQL = """
WITH financial_esc AS (
    -- All financial escalations (one row per escalation, not deduplicated by patient)
    SELECT
        id                  AS esc_id,
        patient_id,
        escalation_type,
        status              AS esc_status,
        assigned_to         AS assigned_to_id,
        original_agent_id,
        remarks             AS esc_remarks,
        created_at          AS esc_created_at
    FROM public.disposition_escalations
    WHERE escalation_type IN (
        'financial_concern',
        'insurance',
        'loan',
        'insurance_loan_pending'
    )
      AND created_at::date <= '2026-06-30'
),
latest_visit AS (
    -- Latest visit per patient for doctor + department
    SELECT DISTINCT ON (patient_id)
        patient_id,
        doctor_name,
        department,
        visit_date
    FROM public.patient_visits
    ORDER BY patient_id, visit_date DESC NULLS LAST
),
latest_call AS (
    -- Latest call per patient: prefer call directly linked to a financial escalation,
    -- fall back to the latest call for that patient regardless
    SELECT DISTINCT ON (patient_id)
        patient_id,
        created_by_id       AS call_agent_id,
        remarks             AS call_remarks,
        created_at          AS date_marked
    FROM public.call_history
    ORDER BY patient_id,
             (escalation_id IS NOT NULL) DESC,
             created_at DESC
)
SELECT
    p.id                                                                    AS patient_id,
    p.client_uhid,
    p.name                                                                  AS patient_name,
    COALESCE(lv.doctor_name, '')                                            AS doctor,
    COALESCE(lv.department, '')                                             AS department,
    COALESCE(p.phone, '')                                                   AS phone,
    TRIM(COALESCE(u_agent.first_name, '') || ' ' || COALESCE(u_agent.last_name, ''))
                                                                            AS assigned_agent,
    -- Agent who logged the financial call in call_history
    TRIM(COALESCE(u_call_agent.first_name, '') || ' ' || COALESCE(u_call_agent.last_name, ''))
                                                                            AS call_agent,
    -- Financial counsellor: look up by patient's department in floor_counsellor_mappings
    COALESCE(
        TRIM(COALESCE(u_fc.first_name, '') || ' ' || COALESCE(u_fc.last_name, '')),
        ''
    )                                                                       AS financial_counsellor,
    -- original_agent_id from disposition_escalations mapped to user name
    TRIM(COALESCE(u_orig.first_name, '') || ' ' || COALESCE(u_orig.last_name, ''))
                                                                            AS original_agent,
    -- assigned_to from disposition_escalations mapped to user name
    TRIM(COALESCE(u_assigned.first_name, '') || ' ' || COALESCE(u_assigned.last_name, ''))
                                                                            AS escalation_assigned_to,
    -- Latest non-empty remark: prefer call_history, fallback to esc_remarks
    COALESCE(
        NULLIF(TRIM(lc.call_remarks), ''),
        NULLIF(TRIM(fe.esc_remarks),  '')
    )                                                                       AS remarks,
    lv.visit_date,
    lc.date_marked,
    fe.escalation_type,
    fe.esc_status
FROM financial_esc fe
JOIN public.patients p          ON p.id = fe.patient_id
LEFT JOIN latest_visit lv       ON lv.patient_id = fe.patient_id
LEFT JOIN latest_call lc        ON lc.patient_id = fe.patient_id
LEFT JOIN public.users u_agent  ON u_agent.id = p.agent_id
-- Match financial counsellor by department from the patient's latest visit
LEFT JOIN LATERAL (
    SELECT fcm.counsellor_user_id
    FROM public.floor_counsellor_mappings fcm
    WHERE fcm.is_active = TRUE
      AND LOWER(TRIM(fcm.department)) = LOWER(TRIM(lv.department))
    LIMIT 1
) fc_map ON TRUE
LEFT JOIN public.users u_fc       ON u_fc.id = fc_map.counsellor_user_id
LEFT JOIN public.users u_orig      ON u_orig.id = fe.original_agent_id
LEFT JOIN public.users u_assigned  ON u_assigned.id = fe.assigned_to_id
LEFT JOIN public.users u_call_agent ON u_call_agent.id = lc.call_agent_id
ORDER BY lc.date_marked DESC NULLS LAST;
"""


# ── Excel styling helpers ──────────────────────────────────────────────────────

HEADER_BG   = 'FF1F3864'   # dark navy
HEADER_FC   = 'FFFFFFFF'
ALT_BG      = 'FFE8EEFF'
BORDER_COLOR= 'FFB0B0B0'


def thin_border():
    s = Side(style='thin', color=BORDER_COLOR)
    return Border(left=s, right=s, top=s, bottom=s)


def header_cell(cell, value):
    cell.value = value
    cell.font = Font(name='Calibri', bold=True, size=11, color=HEADER_FC)
    cell.fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type='solid')
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = thin_border()


def data_cell(cell, value, alt=False):
    cell.value = value
    bg = ALT_BG if alt else 'FFFFFFFF'
    cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=10)
    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    cell.border = thin_border()


# ── Main ───────────────────────────────────────────────────────────────────────

ESCALATION_TYPE_LABEL = {
    'financial_concern':      'Financial Concern',
    'insurance':              'Insurance',
    'loan':                   'Loan',
    'insurance_loan_pending': 'Insurance / Loan Pending',
}

HEADERS = [
    'Patient ID',
    'Client UHID',
    'Patient Name',
    'Doctor',
    'Department',
    'Phone',
    'Assigned Agent',
    'Agent Who Logged Call',
    'Financial Counsellor',
    'Original Agent (Escalation)',
    'Assigned To (Escalation)',
    'Escalation Type',
    'Escalation Status',
    'Remarks',
    'Visit Date',
    'Date Marked',
]

COL_WIDTHS = [38, 18, 25, 28, 22, 16, 22, 24, 22, 26, 26, 22, 18, 50, 18, 20]


def fmt_dt(val):
    if val is None:
        return ''
    if isinstance(val, datetime):
        return val.strftime('%d-%b-%Y %H:%M')
    return str(val)


def fmt_date(val):
    if val is None:
        return ''
    if hasattr(val, 'strftime'):
        return val.strftime('%d-%b-%Y')
    return str(val)


def run():
    print("Connecting to DB…")
    conn = get_db_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            print("Running query…")
            cur.execute(SQL)
            rows = cur.fetchall()
    finally:
        conn.close()

    print(f"Fetched {len(rows)} patients with financial escalations.")

    wb = Workbook()
    ws = wb.active
    ws.title = 'Financial Escalation Patients'
    ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 32

    for col_idx, (hdr, width) in enumerate(zip(HEADERS, COL_WIDTHS), start=1):
        header_cell(ws.cell(row=1, column=col_idx), hdr)
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = width

    for row_idx, r in enumerate(rows, start=2):
        alt = (row_idx % 2 == 0)
        values = [
            str(r['patient_id']),
            r['client_uhid'] or '',
            r['patient_name'] or '',
            r['doctor'] or '',
            r['department'] or '',
            r['phone'] or '',
            r['assigned_agent'] or '',
            r['call_agent'] or '',
            r['financial_counsellor'] or '',
            r['original_agent'] or '',
            r['escalation_assigned_to'] or '',
            ESCALATION_TYPE_LABEL.get(r['escalation_type'], r['escalation_type'] or ''),
            (r['esc_status'] or '').replace('_', ' ').title(),
            r['remarks'] or '',
            fmt_date(r['visit_date']),
            fmt_dt(r['date_marked']),
        ]
        for col_idx, val in enumerate(values, start=1):
            data_cell(ws.cell(row=row_idx, column=col_idx), val, alt=alt)
        ws.row_dimensions[row_idx].height = 18

    out_file = f"Continental_Financial_Escalation_Patients_{datetime.now().strftime('%d-%b-%Y_%H%M%S')}.xlsx"
    wb.save(out_file)
    print(f"Saved: {out_file}")


if __name__ == '__main__':
    run()
