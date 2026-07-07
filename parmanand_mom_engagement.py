r"""
Parmanand Month-on-Month Patient Engagement & IP Admission Waterfall Report
Generates an Excel report covering Dec 2025 - May 2026 with:
  1. MoM Summary - Patient engagement waterfall (like the screenshot) per month cohort
  2. IP Admission Waterfall - Dec-May cohort waterfall with is_active=true filter
  3. Raw Data sheets (one per month cohort) with all engagement records
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, date
from dateutil.relativedelta import relativedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# ── Color palette (same as daily_analytics.py) ──────────────────────────────
COLORS = {
    'dark_blue':    '1F4E78',
    'light_blue':   'D6E4F5',
    'light_blue_2': 'B4C7E7',
    'light_green':  'C6E0B4',
    'green':        '70AD47',
    'dark_green':   '548235',
    'red':          'C00000',
    'orange':       'FFC000',
    'white':        'FFFFFF',
    'black':        '000000',
    'gray':         'D9D9D9',
    'peach':        'FCE4D6',
    'yellow':       'E5EA7A',
}

# Month cohorts: advised_date window for each cohort
MONTHS = [
    ('Dec 2025', date(2025, 12, 1),  date(2025, 12, 31)),
    ('Jan 2026', date(2026, 1, 1),   date(2026, 1, 31)),
    ('Feb 2026', date(2026, 2, 1),   date(2026, 2, 28)),
    ('Mar 2026', date(2026, 3, 1),   date(2026, 3, 31)),
    ('Apr 2026', date(2026, 4, 1),   date(2026, 4, 30)),
    ('May 2026', date(2026, 5, 1),   date(2026, 5, 30)),
]

REPORT_END = date(2026, 5, 30)   # snapshot date (latest data)

# ── DB helpers ───────────────────────────────────────────────────────────────

def get_db_connection():
    host    = os.getenv('DB_HOST', 'localhost')
    port    = os.getenv('DB_PORT', '5432')
    timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')
    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"Cannot reach {host}:{port} — {e}") from e
    kw = dict(host=host, database=os.getenv('DB_NAME'), user=os.getenv('DB_USER'),
              password=os.getenv('DB_PASSWORD'), port=port, connect_timeout=timeout)
    if sslmode:
        kw['sslmode'] = sslmode
    return psycopg2.connect(**kw)


def _ist_window(d: date):
    """Return (start_str, end_str) for IST-aware UTC window for a single date."""
    return (f"{d.strftime('%Y-%m-%d')} 00:00:00",
            f"{(d + relativedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00")


# ── Main data fetch ──────────────────────────────────────────────────────────
# We fetch the full dataset once (Dec 2025 – May 2026) and split by advised month in Python.

FETCH_QUERY = """
WITH base AS (
    SELECT
        va.visit_id,
        va.patient_id,
        va.agent_id,
        va.action_type                         AS task_type,
        va.source,
        va.workflow_secondary_sub_status,

        CASE
            WHEN va.workflow_status = 'visited'                                              THEN 'visited'
            WHEN va.workflow_status = 'booking'                                              THEN 'booking'
            WHEN va.workflow_status = 'cost_help'                                            THEN 'cost_help'
            WHEN va.workflow_status = 'insurance_loan_pending'                               THEN 'insurance_loan_pending'
            WHEN va.workflow_status = 'waiting_for_doctor_reports'                           THEN 'waiting_for_doctor_reports'
            WHEN va.workflow_status = 'fitness_awaited'                                      THEN 'fitness_awaited'
            WHEN va.workflow_status = 'on_medications'                                       THEN 'on_medications'
            WHEN va.workflow_status = 'second_opinion'                                       THEN 'second_opinion'
            WHEN va.workflow_status = 'follow_up'                                            THEN 'follow_up'
            WHEN va.workflow_status = 'not_interested'                                       THEN 'not_interested'
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach' THEN 'not_connected'
            ELSE 'pending'
        END AS status,

        CASE
            WHEN va.workflow_status = 'visited'                                              THEN 1
            WHEN va.workflow_status = 'booking'                                              THEN 2
            WHEN va.workflow_status = 'cost_help'                                            THEN 3
            WHEN va.workflow_status = 'insurance_loan_pending'                               THEN 4
            WHEN va.workflow_status = 'waiting_for_doctor_reports'                           THEN 5
            WHEN va.workflow_status = 'fitness_awaited'                                      THEN 6
            WHEN va.workflow_status = 'on_medications'                                       THEN 7
            WHEN va.workflow_status = 'second_opinion'                                       THEN 8
            WHEN va.workflow_status = 'follow_up'                                            THEN 9
            WHEN va.workflow_status = 'not_interested'                                       THEN 10
            WHEN va.workflow_status = 'new' AND va.workflow_secondary_status = 'couldnt_reach' THEN 11
            ELSE 12
        END AS priority,

        va.created_at

    FROM public.visits_actions va
    LEFT JOIN public.patient_visits pv ON va.visit_id = pv.id

    WHERE va.action_type IN (
        'ip_admission','obstetrics','radiology_test','lab_test',
        'follow_up','referral','medication','physiotherpy','procedure'
    )
    AND va.workflow_status <> 'not_advised'
    AND va.created_at >= (TIMESTAMP '2025-12-01 00:00:00' AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
    AND va.created_at <  (TIMESTAMP '2026-05-31 00:00:00' AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC')
),

patient_level_tasks AS (
    SELECT DISTINCT ON (b.patient_id, b.task_type)
        b.visit_id, b.patient_id, b.task_type, b.agent_id,
        b.status, b.created_at, b.source, b.workflow_secondary_sub_status
    FROM base b
    WHERE b.task_type IN ('ip_admission', 'obstetrics')
    ORDER BY b.patient_id, b.task_type, b.priority, b.created_at DESC
),

visit_level_tasks AS (
    SELECT DISTINCT ON (b.visit_id, b.task_type)
        b.visit_id, b.patient_id, b.task_type, b.agent_id,
        b.status, b.created_at, b.source, b.workflow_secondary_sub_status
    FROM base b
    WHERE b.task_type IN (
        'radiology_test','lab_test','follow_up','referral',
        'medication','procedure','physiotherapy'
    )
    ORDER BY b.visit_id, b.task_type, b.priority, b.created_at DESC
)

SELECT
    t.visit_id,
    t.patient_id,
    t.task_type,
    t.source,
    t.workflow_secondary_sub_status,

    pr.center_id,
    c.name                                                      AS center_name,
    c.hospital_id,
    h.name                                                      AS hospital_name,

    pv.department,
    pv.doctor_name,

    (pv.visit_date AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')  AS visit_date_ist,
    t.agent_id,
    t.status,

    CASE
        WHEN t.status IN (
            'cost_help','insurance_loan_pending','waiting_for_doctor_reports',
            'fitness_awaited','on_medications','second_opinion'
        ) THEN 'follow_up'
        ELSE t.status
    END AS final_status,

    CASE WHEN t.task_type = 'ip_admission'
         THEN p.clinical_summary->'medical_tags'->>'admission_type'    END AS admission_type,
    CASE WHEN t.task_type = 'ip_admission'
         THEN p.clinical_summary->'medical_tags'->>'admission_urgency' END AS admission_urgency,
    CASE WHEN t.task_type = 'ip_admission'
         THEN p.clinical_summary->'medical_tags'->>'admission_plan_type' END AS admission_plan_type,
    CASE WHEN t.task_type = 'obstetrics'
         THEN p.clinical_summary->'pregnancy_dating'->>'trimester'     END AS trimester,

    (t.created_at    AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')   AS action_created_at_ist,
    (pv.visit_date   AT TIME ZONE 'UTC' AT TIME ZONE 'Asia/Kolkata')   AS patient_visit_date_ist,

    p.is_active

FROM (
    SELECT * FROM patient_level_tasks
    UNION ALL
    SELECT * FROM visit_level_tasks
) t

LEFT JOIN public.patient_visits pv ON t.visit_id  = pv.id
LEFT JOIN public.prescriptions  pr ON pv.prescription_id = pr.id
LEFT JOIN public.centers        c  ON pr.center_id = c.id
LEFT JOIN public.hospitals      h  ON c.hospital_id = h.id
LEFT JOIN public.patients       p  ON t.patient_id  = p.id

ORDER BY visit_date_ist DESC;
"""


def fetch_all_data() -> pd.DataFrame:
    print("Fetching data from DB …")
    conn = get_db_connection()
    try:
        df = pd.read_sql(FETCH_QUERY, conn)
    finally:
        conn.close()
    # Normalise timestamps
    df['action_created_at_ist'] = pd.to_datetime(df['action_created_at_ist'], errors='coerce')
    df['visit_date_ist']        = pd.to_datetime(df['visit_date_ist'],        errors='coerce')
    # advised_month = calendar month of action_created_at_ist
    df['advised_month'] = df['action_created_at_ist'].dt.to_period('M')
    print(f"  -> {len(df):,} rows fetched")
    return df


# ── Styling helpers ───────────────────────────────────────────────────────────

def _thin_border():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def style(cell, bg=None, fc='000000', bold=False, h='center', v='center', wrap=True, border=True):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font      = Font(name='Calibri', size=11, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if border:
        cell.border = _thin_border()

def hdr(cell, text, bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, h='center'):
    cell.value = text
    style(cell, bg=bg, fc=fc, bold=bold, h=h)

def val(cell, text, bg=None, fc=COLORS['black'], bold=False, h='center'):
    cell.value = text
    style(cell, bg=bg, fc=fc, bold=bold, h=h)


# ── Engagement waterfall computation ─────────────────────────────────────────
# Each month cohort = patients whose tasks were advised (created_at) in that month.
# Columns = snapshot dates: end of each month up to REPORT_END.
# Statuses tracked: Pending, Completed(visited), Booking, Follow Up(+sub-statuses), Declined(not_interested)

STATUS_ROWS = ['Pending', 'Completed', 'Booking', 'Follow Up', 'Declined']

STATUS_COLOR = {
    'Pending':   None,
    'Completed': COLORS['light_green'],
    'Booking':   COLORS['light_blue'],
    'Follow Up': COLORS['light_blue_2'],
    'Declined':  COLORS['peach'],
}

def _map_final(status):
    if status in ('visited',):
        return 'Completed'
    if status in ('booking',):
        return 'Booking'
    if status in ('follow_up', 'cost_help', 'insurance_loan_pending',
                  'waiting_for_doctor_reports', 'fitness_awaited',
                  'on_medications', 'second_opinion', 'not_connected'):
        return 'Follow Up'
    if status in ('not_interested',):
        return 'Declined'
    return 'Pending'


def compute_waterfall(cohort_df: pd.DataFrame, snapshot_dates: list[date]) -> dict:
    """
    For a cohort of tasks, return {status_label: {snapshot_date: count}} .
    At each snapshot date we count patients using the BEST status up to that date.
    """
    if cohort_df.empty:
        return {s: {d: 0 for d in snapshot_dates} for s in STATUS_ROWS}

    # Build long table: (patient_id, action_created_at_ist, final_status)
    df = cohort_df[['patient_id', 'action_created_at_ist', 'final_status']].copy()
    df['mapped'] = df['final_status'].apply(_map_final)

    priority = {s: i for i, s in enumerate(STATUS_ROWS)}  # lower = better

    result = {s: {} for s in STATUS_ROWS}
    total_patients = df['patient_id'].nunique()

    for snap in snapshot_dates:
        snap_ts = pd.Timestamp(snap, tz='UTC') + pd.Timedelta(days=1)  # end of day
        sub = df[df['action_created_at_ist'] <= snap_ts].copy()
        if sub.empty:
            for s in STATUS_ROWS:
                result[s][snap] = 0
            continue
        # best status per patient (lowest priority index = best outcome)
        sub['prio'] = sub['mapped'].map(priority)
        best = sub.sort_values('prio').drop_duplicates('patient_id', keep='first')
        counts = best['mapped'].value_counts().to_dict()
        for s in STATUS_ROWS:
            result[s][snap] = counts.get(s, 0)

    # Add "Initial" column = cohort size
    result['_initial'] = total_patients
    return result


def _month_snapshots(label: str, months_list) -> list[date]:
    """Return one snapshot date per month from the cohort month onwards (end of month or REPORT_END)."""
    cohort_idx = next(i for i, (lbl, _, _) in enumerate(months_list) if lbl == label)
    snaps = []
    for lbl, _, end in months_list[cohort_idx:]:
        snaps.append(min(end, REPORT_END))
    return snaps


# ── Sheet: MoM Engagement Waterfall ──────────────────────────────────────────

def create_mom_waterfall_sheet(wb, df: pd.DataFrame):
    """
    One sheet per task_type (Admission separate; all others on one combined sheet).
    For ip_admission + is_active=True: separate sheet called "IP Admission Waterfall".
    For all tasks combined (including ip_admission): "Engagement Waterfall".
    """
    _create_waterfall(wb, df, "Engagement Waterfall", task_filter=None, active_only=False)
    _create_waterfall(wb, df, "IP Admission Waterfall", task_filter='ip_admission', active_only=True)


def _create_waterfall(wb, df: pd.DataFrame, sheet_name: str, task_filter, active_only: bool):
    ws = wb.create_sheet(sheet_name)

    if task_filter:
        data = df[df['task_type'] == task_filter].copy()
    else:
        data = df.copy()

    if active_only:
        data = data[data['is_active'] == True].copy()

    # Build column header dates: unique snapshot dates across all cohorts
    all_snap_dates = sorted(set(
        sd for lbl, _, _ in MONTHS for sd in _month_snapshots(lbl, MONTHS)
    ))

    # Title row
    total_cols = 3 + len(all_snap_dates)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title = f"{sheet_name} — Dec 2025 to May 2026"
    if active_only:
        title += " (Active Patients Only)"
    hdr(ws.cell(1, 1), title)
    ws.row_dimensions[1].height = 22

    # Header row 2: Advised Date | Status | Initial | <snapshot months>
    hdr(ws.cell(2, 1), "Advised Date")
    hdr(ws.cell(2, 2), "Status")
    hdr(ws.cell(2, 3), "Initial")
    for i, sd in enumerate(all_snap_dates):
        hdr(ws.cell(2, 4 + i), sd.strftime('%d %b %Y'))

    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 10
    for i in range(len(all_snap_dates)):
        ws.column_dimensions[get_column_letter(4 + i)].width = 14

    row = 3
    for lbl, mstart, mend in MONTHS:
        period = pd.Period(mstart.strftime('%Y-%m'), freq='M')
        cohort = data[data['advised_month'] == period].copy()
        snaps  = _month_snapshots(lbl, MONTHS)
        wf     = compute_waterfall(cohort, snaps)
        initial = wf.get('_initial', 0)

        snap_set = set(snaps)
        status_rows_here = STATUS_ROWS  # all 5

        for si, status in enumerate(status_rows_here):
            # Col A: month label (merged across status rows)
            if si == 0:
                ws.merge_cells(
                    start_row=row, start_column=1,
                    end_row=row + len(status_rows_here) - 1, end_column=1
                )
                ws.cell(row, 1).value = lbl
                style(ws.cell(row, 1), bg=COLORS['dark_blue'], fc=COLORS['white'],
                      bold=True, h='center', v='center')

            # Col B: status label
            sbg = STATUS_COLOR.get(status)
            sfc = COLORS['white'] if status == 'Declined' else COLORS['black']
            ws.cell(row, 2).value = status
            style(ws.cell(row, 2), bg=sbg, fc=sfc, bold=(status == 'Completed'))

            # Col C: initial count (only on first status row)
            if si == 0:
                ws.cell(row, 3).value = initial
                style(ws.cell(row, 3), bold=True, h='center')
            else:
                ws.cell(row, 3).value = ""
                style(ws.cell(row, 3))

            # Snapshot columns
            for i, sd in enumerate(all_snap_dates):
                c = ws.cell(row, 4 + i)
                if sd in snap_set:
                    cnt = wf[status].get(sd, 0)
                    pct = int(round(cnt / initial * 100)) if initial else 0
                    c.value = f"{cnt} ({pct}%)" if cnt else "0 (0%)"
                    style(c, bg=sbg, fc=sfc, h='center')
                else:
                    c.value = ""
                    style(c, bg=COLORS['gray'])
            row += 1

        # Thin separator between cohort groups
        for ci in range(1, total_cols + 1):
            cell = ws.cell(row - 1, ci)
            cell.border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='medium')
            )

    print(f"Sheet '{sheet_name}' created")


# ── Sheet: Patient Engagement Performance (MoM summary) ──────────────────────
# Mirrors the screenshot: rows = metric labels, cols = months

ENGAGEMENT_METRICS = [
    ('Pending',      None),
    ('Completed',    COLORS['light_green']),
    ('Booking',      COLORS['light_blue']),
    ('Follow Up',    COLORS['light_blue_2']),
    ('Declined',     COLORS['peach']),
]


def create_mom_engagement_summary_sheet(wb, df: pd.DataFrame):
    ws = wb.create_sheet("MoM Engagement Summary")

    month_labels = [lbl for lbl, _, _ in MONTHS]
    total_cols = 2 + len(month_labels)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    hdr(ws.cell(1, 1), "Patient Engagement Performance — Month on Month (Dec 2025 – May 2026)")
    ws.row_dimensions[1].height = 22

    # Column headers
    hdr(ws.cell(2, 1), "Task Type")
    hdr(ws.cell(2, 2), "Metric")
    for i, lbl in enumerate(month_labels):
        hdr(ws.cell(2, 3 + i), lbl)

    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 16
    for i in range(len(month_labels)):
        ws.column_dimensions[get_column_letter(3 + i)].width = 16

    TASK_DISPLAY = [
        ('ip_admission',  'IP Admission',  True),
        ('obstetrics',    'Obstetrics',    False),
        ('radiology_test','Radiology',     False),
        ('lab_test',      'Lab Test',      False),
        ('follow_up',     'Follow Up',     False),
        ('procedure',     'Procedure',     False),
    ]

    row = 3
    for task_key, task_label, active_only in TASK_DISPLAY:
        tdf = df[df['task_type'] == task_key].copy()
        if active_only:
            tdf = tdf[tdf['is_active'] == True].copy()

        # Compute per-month status counts (latest snapshot = end of that month)
        month_counts = {}
        for lbl, mstart, mend in MONTHS:
            period = pd.Period(mstart.strftime('%Y-%m'), freq='M')
            cohort = tdf[tdf['advised_month'] == period].copy()
            snap   = [min(mend, REPORT_END)]
            wf     = compute_waterfall(cohort, snap)
            sd     = snap[0]
            month_counts[lbl] = {
                'initial': wf.get('_initial', 0),
                **{s: wf[s].get(sd, 0) for s in STATUS_ROWS}
            }

        metric_rows = [('Initial', None)] + list(ENGAGEMENT_METRICS)
        for mi, (metric, bg) in enumerate(metric_rows):
            if mi == 0:
                ws.merge_cells(
                    start_row=row, start_column=1,
                    end_row=row + len(metric_rows) - 1, end_column=1
                )
                ws.cell(row, 1).value = task_label
                style(ws.cell(row, 1), bg=COLORS['dark_blue'], fc=COLORS['white'],
                      bold=True, h='center', v='center')

            fc = COLORS['white'] if metric == 'Declined' else COLORS['black']
            ws.cell(row, 2).value = metric
            style(ws.cell(row, 2), bg=bg, fc=fc, bold=(metric in ('Completed', 'Initial')))

            for i, (lbl, _, _) in enumerate(MONTHS):
                mc = month_counts[lbl]
                init = mc['initial']
                if metric == 'Initial':
                    txt = str(init)
                    cbg = COLORS['light_blue_2']
                else:
                    cnt  = mc.get(metric, 0)
                    pct  = int(round(cnt / init * 100)) if init else 0
                    txt  = f"{cnt} ({pct}%)" if cnt else "0 (0%)"
                    cbg  = bg
                ws.cell(row, 3 + i).value = txt
                style(ws.cell(row, 3 + i), bg=cbg,
                      fc=fc if metric != 'Initial' else COLORS['black'],
                      bold=(metric == 'Initial'), h='center')
            row += 1

        # Separator
        for ci in range(1, total_cols + 1):
            ws.cell(row - 1, ci).border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='medium')
            )

    print("Sheet 'MoM Engagement Summary' created")


# ── Raw data sheets (one per month cohort) ───────────────────────────────────

RAW_COLS = [
    'patient_id', 'visit_id', 'task_type', 'final_status', 'status',
    'visit_date_ist', 'action_created_at_ist', 'department', 'doctor_name',
    'center_name', 'hospital_name', 'source', 'is_active',
    'admission_type', 'admission_urgency', 'admission_plan_type', 'trimester',
]

RAW_HEADERS = [
    'Patient ID', 'Visit ID', 'Task Type', 'Final Status', 'Status',
    'Visit Date', 'Action Created At', 'Department', 'Doctor',
    'Center', 'Hospital', 'Source', 'Active',
    'Admission Type', 'Admission Urgency', 'Admission Plan', 'Trimester',
]


def create_raw_data_sheets(wb, df: pd.DataFrame):
    for lbl, mstart, mend in MONTHS:
        period = pd.Period(mstart.strftime('%Y-%m'), freq='M')
        cohort = df[df['advised_month'] == period].copy()

        sheet_name = f"Raw {lbl}"
        ws = wb.create_sheet(sheet_name)

        total_cols = len(RAW_HEADERS)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        hdr(ws.cell(1, 1), f"Raw Data — {lbl} Cohort  ({len(cohort):,} records)")
        ws.row_dimensions[1].height = 20

        for ci, h in enumerate(RAW_HEADERS, 1):
            hdr(ws.cell(2, ci), h, bg=COLORS['light_blue_2'], fc=COLORS['black'])

        for ri, (_, row_data) in enumerate(cohort.iterrows(), start=3):
            for ci, col in enumerate(RAW_COLS, 1):
                v = row_data.get(col, '')
                if pd.isna(v):
                    v = ''
                elif isinstance(v, (pd.Timestamp, datetime)):
                    v = v.strftime('%d-%m-%Y %H:%M') if not pd.isna(v) else ''
                ws.cell(ri, ci).value = v
                style(ws.cell(ri, ci), h='left', border=False)

        col_widths = [14, 14, 16, 14, 24, 18, 20, 20, 22, 20, 20, 12, 8, 18, 18, 18, 12]
        for ci, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w

        print(f"  Raw sheet '{sheet_name}' — {len(cohort):,} rows")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    df = fetch_all_data()

    wb = Workbook()
    # Remove default empty sheet
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']

    print("\nBuilding sheets …")
    create_mom_engagement_summary_sheet(wb, df)
    create_mom_waterfall_sheet(wb, df)
    create_raw_data_sheets(wb, df)

    fname = f"Parmanand_MoM_Engagement_{date.today().strftime('%d-%m-%Y')}.xlsx"
    wb.save(fname)
    print(f"\nDone! Report saved: {fname}")


if __name__ == '__main__':
    main()
