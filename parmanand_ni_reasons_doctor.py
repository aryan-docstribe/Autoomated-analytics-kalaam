"""
Not Interested — Reasons Analysis | Doctor-wise Breakdown — IPD & OPD
Parmanand Hospital — May 2026

Matches the format in the reference image exactly.
Source: call_history (same as daily_analytics.py), NI calls in May,
joined to visits_actions + patient_visits for doctor + workflow_type.
NI reason classified from remarks free-text.
One patient counted once per doctor (deduped on patient_id + doctor).
"""

import os
import re
import psycopg2
import pandas as pd
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

load_dotenv()

START_DATE  = date(2026, 5, 1)
END_DATE    = date(2026, 5, 31)
OUTPUT_FILE = (
    f"Parmanand_NI_Reasons_Doctor_IPD_OPD_"
    f"{START_DATE.strftime('%d-%b-%Y')}_to_{END_DATE.strftime('%d-%b-%Y')}.xlsx"
)

# ── NI reason buckets (exact column labels matching the image) ────────────────

REASON_NOT_REQUIRED  = 'Not Required\nAnymore'
REASON_COMPETITORS   = 'Lost to\nCompetitors'
REASON_NOT_WILLING   = 'Not Willing for\nAdmission'
REASON_CALL_OTHER    = 'Call Disconnecting\n/ Other'
REASON_UNAFFORDABLE  = 'Unaffordable'
REASON_EXPIRED       = 'Patient\nExpired'
REASON_INSURANCE     = 'Insurance\nApproval Denied'
REASON_MEDICATION    = 'On\nMedications'

NI_REASON_COLS = [
    REASON_NOT_REQUIRED,
    REASON_COMPETITORS,
    REASON_NOT_WILLING,
    REASON_CALL_OTHER,
    REASON_UNAFFORDABLE,
    REASON_EXPIRED,
    REASON_INSURANCE,
    REASON_MEDICATION,
]
ALL_COLS   = ['Doctor'] + NI_REASON_COLS + ['Total NI']
COL_WIDTHS = [26, 13, 13, 15, 16, 12, 10, 14, 12, 10]

COLORS = {
    'header_bg':    '1F4E78',
    'header_fg':    'FFFFFF',
    'col_bg':       '2E75B6',
    'row_alt':      'EBF3FB',
    'row_white':    'FFFFFF',
    'total_bg':     'D6E4F5',
    'total_fg':     '1F4E79',
    'ni_red':       'C00000',
    'dash_color':   '8497B0',
    'border':       'BFBFBF',
}

# ── DB ─────────────────────────────────────────────────────────────────────────

def get_conn():
    return psycopg2.connect(
        host=os.getenv('DB_HOST'),
        port=os.getenv('DB_PORT', '5432'),
        dbname=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'),
        password=os.getenv('DB_PASSWORD'),
    )

# ── NI reason classifier ───────────────────────────────────────────────────────
# Based on exhaustive review of all actual remarks in the DB

def classify_ni(remarks: str, call_sub_reason: str) -> str:
    t = (remarks or '').lower().strip()

    # ── Patient Expired ──
    if any(k in t for k in ['no more', 'expired', 'passed away', 'death', 'died', 'demise']):
        return REASON_EXPIRED

    # ── Insurance / Panel issues ──
    if any(k in t for k in [
        'insurance', 'policy', 'cashless', 'tpa', 'claim',
        'panel is not applicable', 'dgehs', 'panel not applicable',
    ]):
        return REASON_INSURANCE

    # ── Unaffordable / cost too high ──
    if any(k in t for k in [
        'estimate was higher', 'estimate is higher', 'charges are too high',
        'high estimate', 'charges too high', 'expensive', 'costly',
        'afford', '2 lakh', 'budget', 'cost', 'fees are',
    ]):
        return REASON_UNAFFORDABLE

    # ── On Medications / continuing treatment (non-surgical) ──
    if any(k in t for k in [
        'on medication', 'medication', 'medicine', 'continuing her medication',
        'continue medication', 'physiotherapy going on somewhere else',
        'physio going on somewhere', 'physio going on some where',
        "physiotherapy going on somewhere else and they don't want to change",
    ]):
        return REASON_MEDICATION

    # ── Lost to Competitors (going / went elsewhere for surgery/treatment) ──
    if any(k in t for k in [
        'somewhere else', 'some where else', 'another hospital', 'other hospital',
        'going on from some', 'treatment is going on', 'treatment going on',
        'treatment done somewhere', 'showing in another', 'showing somewhere',
        'showing some where', 'showing elshwere', 'showing outside',
        'clinic is near', 'go somewhere near', 'near him', 'near to',
        'going to another', 'referred to', 'referred outside',
        'showing in other', 'done from somewhere', 'done her surgery from',
        'done his surgery from', 'done her surgery form',
        'surgery from another', 'surgery from some',
        'surgery somewhere else', 'admitted somewhere',
        'consulting other doctor', 'consulted other doctor',
        'treatment is going some where', 'treatment goin on some where',
        'treatment going  some where', 'doctor referred', 'recommended outside',
    ]):
        return REASON_COMPETITORS

    # ── Not Willing for Admission (refusing surgery/procedure explicitly) ──
    if any(k in t for k in [
        "don't want surgery", "dont want surgery", "not want surgery",
        "doesn't want surgery", "does not want surgery",
        "don't want admission", "dont want admission",
        "don't want to do the surgery", "dont want to do the surgery",
        "denied the operation", "denied for the physio",
        "don't want physio", "dont want physio",
        "not ready for the procedure", "not ready for surgery",
        "afraid of op", "afraid of surgery", 'not willing for',
        "don't want any surgury", "dont want any surgury",
        "don't want any kind of surgery", "dont want any kind of surgery",
        "don't need surgery", "dont need surgery",
        "not planning", "denying for the implant",
        "doctor said no need for sur",
        "doctor didn't advised", "doctor did not advise",
        "not advised by doctor",
    ]):
        return REASON_NOT_WILLING

    # ── Call Disconnecting / Negative feedback / Bad experience ──
    if any(k in t for k in [
        'disconnect', 'busy', 'not reachable', 'not picking',
        'switched off', 'not answering', 'call drop', 'wrong number',
        'said no and disconnected', 'disconnected the call',
    ]) or call_sub_reason == 'negative_feedback' or any(k in t for k in [
        'experience was not good', 'not good here', 'not satisfied',
        'staff and coordination', 'treatment didn', 'treatment did not',
        'no relief', 'had no relief', 'operation failed',
    ]):
        return REASON_CALL_OTHER

    # ── Not Required Anymore (default: fine, no need, self-booking, done, out of reach) ──
    return REASON_NOT_REQUIRED

# ── Doctor name normalisation ──────────────────────────────────────────────────

_CANON = {
    'shekhar srivastav':   'Dr. Shekhar Srivastava',
    'shekhar srivastava':  'Dr. Shekhar Srivastava',
    'anuj jain':           'Dr. Anuj Jain',
    'nikhil verma':        'Dr. Nikhil Verma',
    'biswarup sen':        'Dr. Biswarup Sen',
    'dhruv nayan kundra':  'Dr. Dhruv Kundra',
    'dhruv kundra':        'Dr. Dhruv Kundra',
    'ankit varshney':      'Dr. Ankit Varshney',
    'bk singh':            'Dr. BK Singh',
    'b.k. singh':          'Dr. BK Singh',
    'b k singh':           'Dr. BK Singh',
    'deepansh gupta':      'Dr. Deepansh Gupta',
    'deepankar verma':     'Dr. Deepankar Verma',
    'vivek kumar chhimpa': 'Dr. Vivek Kumar Chhimpa',
    'vivek kumar chimpa':  'Dr. Vivek Kumar Chhimpa',
    'vivek kr chhimpa':    'Dr. Vivek Kumar Chhimpa',
    'vivek kr chimipra':   'Dr. Vivek Kumar Chhimpa',
    'amit kumar shridhar': 'Dr. Amit Kumar Shridhar',
    'amit kr shridhar':    'Dr. Amit Kumar Shridhar',
    'amit kumar shrodhar': 'Dr. Amit Kumar Shridhar',
    'jogendra singh':      'Dr. Jogendra Singh',
    'mudit gupta':         'Dr. Mudit Gupta',
    'varun thareja':       'Dr. Varun Thareja',
    'manish srivastava':   'Dr. Manish Srivastava',
    'mayank goyal':        'Dr. Mayank Goyal',
    'nafisa parveen':      'Dr. Nafisa Parveen',
    'archana singh':       'Dr. Archana Singh',
    'aman rohatgi':        'Dr. Aman Rohatgi',
    'saurabh sagar':       'Dr. Saurabh Sagar',
    'bikas kumar singh':   'Dr. Bikas Kumar Singh',
    'ruchi vashisht':      'Dr. Ruchi Vashisht',
    'deepak verma':        'Dr. Deepak Verma',
    'ambika dixit':        'Dr. Ambika Dixit',
    'nitin jain':          'Dr. Nitin Jain',
    'shraddha jain':       'Dr. Shraddha Jain',
    'kumar saurav':        'Kumar Saurav',
}

# Doctors shown individually in image; everyone else → Others
TOP_DOCTORS_IPD = {
    'Dr. Shekhar Srivastava', 'Dr. Anuj Jain', 'Dr. Nikhil Verma',
    'Dr. Ankit Varshney', 'Dr. Biswarup Sen', 'Dr. Dhruv Kundra',
    'Dr. BK Singh', 'Dr. Deepankar Verma', 'Dr. Deepansh Gupta',
    'Dr. Vivek Kumar Chhimpa',
}
TOP_DOCTORS_OPD = {
    'Dr. Shekhar Srivastava', 'Dr. Anuj Jain', 'Dr. Nikhil Verma',
    'Dr. Ankit Varshney', 'Dr. Biswarup Sen', 'Dr. Dhruv Kundra',
    'Dr. BK Singh', 'Dr. Deepankar Verma', 'Dr. Deepansh Gupta',
    'Dr. Vivek Kumar Chhimpa', 'Dr. Amit Kumar Shridhar',
}

def canonicalize(name):
    if not name:
        return 'Unknown'
    cleaned = re.sub(r'\bdr\.?\s*', '', name.strip(), flags=re.IGNORECASE).strip().lower()
    # Remove extra spaces
    cleaned = re.sub(r'\s+', ' ', cleaned)
    for key, canon in _CANON.items():
        if key in cleaned or cleaned in key:
            return canon
    # Multi-doctor entries → Others
    if '/' in name:
        return 'Others'
    return 'Dr. ' + name.strip().title().replace('Dr. ', '').replace('Dr ', '')

# ── Fetch ─────────────────────────────────────────────────────────────────────

QUERY = """
SELECT
    va.workflow_type,
    pv.doctor_name,
    ch.patient_id,
    ch.remarks,
    ch.call_sub_reason
FROM public.call_history ch
LEFT JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'
LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
WHERE ch.call_reason = 'not_interested'
  AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
  AND va.workflow_type IN ('ipd', 'opd')
  AND pv.doctor_name IS NOT NULL
"""

def fetch_data():
    conn = get_conn()
    try:
        df = pd.read_sql(QUERY, conn, params=(START_DATE, END_DATE))
    finally:
        conn.close()

    df['doctor_name'] = df['doctor_name'].apply(canonicalize)
    df['ni_reason']   = df.apply(
        lambda r: classify_ni(r['remarks'], r['call_sub_reason']), axis=1
    )
    # One patient counted once per (workflow_type, doctor): keep the last call's remark
    df = df.sort_values('patient_id')  # stable sort before dedup
    df = df.drop_duplicates(subset=['workflow_type', 'doctor_name', 'patient_id'], keep='last')
    return df

# ── Aggregate ─────────────────────────────────────────────────────────────────

def aggregate(df, top_doctors):
    # Map minor doctors to 'Others'
    df = df.copy()
    df['doctor_group'] = df['doctor_name'].apply(
        lambda d: d if d in top_doctors else 'Others'
    )

    pivot = (
        df.groupby(['doctor_group', 'ni_reason'])['patient_id']
        .nunique()
        .unstack(fill_value=0)
        .reset_index()
    )
    pivot.columns.name = None

    for col in NI_REASON_COLS:
        if col not in pivot.columns:
            pivot[col] = 0

    pivot['Total NI'] = pivot[NI_REASON_COLS].sum(axis=1)
    pivot = pivot.rename(columns={'doctor_group': 'Doctor'})

    # Sort: Others always last, rest by Total NI desc
    others = pivot[pivot['Doctor'] == 'Others']
    main   = pivot[pivot['Doctor'] != 'Others'].sort_values('Total NI', ascending=False)
    pivot  = pd.concat([main, others], ignore_index=True)

    # Grand Total
    total_row = {'Doctor': 'Grand Total'}
    for col in NI_REASON_COLS:
        total_row[col] = int(pivot[col].sum())
    total_row['Total NI'] = int(pivot['Total NI'].sum())

    result = pd.concat([pivot, pd.DataFrame([total_row])], ignore_index=True)
    return result[ALL_COLS]

# ── Excel helpers ─────────────────────────────────────────────────────────────

def hex_fill(code):
    return PatternFill('solid', fgColor=code)

def thin_border():
    s = Side(style='thin', color=COLORS['border'])
    return Border(left=s, right=s, top=s, bottom=s)

# ── Write one table block (title + header + data rows) ────────────────────────

def write_table(ws, df, section_title, start_row):
    """Write a titled table at start_row. Returns the next free row after the table."""
    n_cols = len(ALL_COLS)

    # Section title bar
    ws.merge_cells(start_row=start_row, start_column=1,
                   end_row=start_row, end_column=n_cols)
    tc = ws.cell(row=start_row, column=1, value=section_title)
    tc.font      = Font(name='Calibri', bold=True, size=13, color=COLORS['header_fg'])
    tc.fill      = hex_fill(COLORS['header_bg'])
    tc.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[start_row].height = 34

    # Column headers
    hdr_row = start_row + 1
    for c_idx, col in enumerate(ALL_COLS, 1):
        cell = ws.cell(row=hdr_row, column=c_idx, value=col)
        cell.font      = Font(name='Calibri', bold=True, size=10, color=COLORS['header_fg'])
        cell.fill      = hex_fill(COLORS['col_bg'])
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border    = thin_border()
    ws.row_dimensions[hdr_row].height = 44

    # Data rows
    for r_idx, row in df.reset_index(drop=True).iterrows():
        excel_row = hdr_row + 1 + r_idx
        is_total  = row['Doctor'] == 'Grand Total'
        is_alt    = r_idx % 2 == 1

        base_fill = (hex_fill(COLORS['total_bg']) if is_total else
                     hex_fill(COLORS['row_alt'])  if is_alt  else
                     hex_fill(COLORS['row_white']))

        for c_idx, col in enumerate(ALL_COLS, 1):
            raw     = row[col]
            display = '—' if (col not in ('Doctor', 'Total NI') and raw == 0) else raw

            cell = ws.cell(row=excel_row, column=c_idx, value=display)
            cell.border    = thin_border()
            cell.fill      = base_fill
            cell.alignment = Alignment(
                horizontal='left' if c_idx == 1 else 'center',
                vertical='center', wrap_text=True,
            )

            if col == 'Total NI':
                cell.font = Font(name='Calibri', size=11, bold=True, color=COLORS['ni_red'])
            elif display == '—':
                cell.font = Font(name='Calibri', size=12, color=COLORS['dash_color'])
            elif is_total:
                cell.font = Font(name='Calibri', size=11, bold=True, color=COLORS['total_fg'])
            else:
                cell.font = Font(name='Calibri', size=11, color='000000')

        ws.row_dimensions[excel_row].height = 24

    return hdr_row + 1 + len(df)  # next free row

# ── Main ───────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    print(f"Fetching NI data: {START_DATE} to {END_DATE}")
    df_raw = fetch_data()

    df_ipd_raw = df_raw[df_raw['workflow_type'] == 'ipd']
    df_opd_raw = df_raw[df_raw['workflow_type'] == 'opd']
    print(f"IPD NI patients: {df_ipd_raw['patient_id'].nunique()}")
    print(f"OPD NI patients: {df_opd_raw['patient_id'].nunique()}")
    print()

    df_ipd = aggregate(df_ipd_raw, TOP_DOCTORS_IPD)
    df_opd = aggregate(df_opd_raw, TOP_DOCTORS_OPD)

    print("=== IPD NI Reasons ===")
    print(df_ipd.to_string(index=False))
    print()
    print("=== OPD NI Reasons ===")
    print(df_opd.to_string(index=False))
    print()

    wb = Workbook()
    ws = wb.active
    ws.title = 'NI Reasons — Doctor-wise'

    # Set column widths once
    for c_idx, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = 'B2'

    # IPD table starting row 1
    next_row = write_table(
        ws, df_ipd,
        'Not Interested — Reasons Analysis  |  IPD Doctor-wise  |  May 2026',
        start_row=1,
    )

    # 2-row gap between tables
    next_row += 2

    # OPD table
    write_table(
        ws, df_opd,
        'Not Interested — Reasons Analysis  |  OPD Doctor-wise  |  May 2026',
        start_row=next_row,
    )

    wb.save(OUTPUT_FILE)
    print(f"Saved: {OUTPUT_FILE}")
