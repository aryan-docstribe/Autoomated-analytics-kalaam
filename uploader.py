r"""
Uploader / Doctor Day-wise Prescription Upload Report

Generates an Excel with two sheets:
  1. Uploader Wise  -> Uploader x Date pivot + Uploader Performance summary
  2. Doctor Wise    -> Doctor   x Date pivot + Doctor Performance summary
Duplicate doctor names (typos / combos / prefix variants) are merged.
"""

import os
import re
import socket
import psycopg2
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

COLORS = {
    'dark_blue': '1F4E78',
    'light_blue': 'D6E4F5',
    'light_blue_2': 'B4C7E7',
    'white': 'FFFFFF',
    'black': '000000',
    'gray': 'D9D9D9',
    'green': '70AD47',
    'light_green': 'C6E0B4',
}


def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')

    with socket.create_connection((host, int(port)), timeout=connect_timeout):
        pass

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


def get_date_input():
    while True:
        try:
            start_str = input("Enter START date (DD-MM-YYYY): ")
            start_date = datetime.strptime(start_str, "%d-%m-%Y").date()

            end_str = input("Enter END date (DD-MM-YYYY): ")
            end_date = datetime.strptime(end_str, "%d-%m-%Y").date()

            if start_date > end_date:
                print("Start date cannot be after end date. Try again.\n")
                continue

            center_name = input("Enter Center Name (optional, press Enter for all): ").strip()
            center_name = center_name if center_name else None
            return start_date, end_date, center_name
        except ValueError:
            print("Invalid date format. Please use DD-MM-YYYY format.\n")


# ----------------------------------------------------------------------------
# Name normalisation
# ----------------------------------------------------------------------------

def normalize_uploader_name(name):
    if not name or not isinstance(name, str):
        return 'Unknown'
    n = re.sub(r'\s+', ' ', name.strip())
    return n.title() if n else 'Unknown'


def normalize_doctor_name(name):
    """Strip Dr. prefix, collapse typos / combos, return canonical 'Dr. NAME'."""
    if not name or not isinstance(name, str):
        return 'Dr. UNKNOWN'

    n = name.strip().replace('\t', ' ')
    n = re.sub(r'^(DR\.?|Dr\.?)\s*[-]?\s*', '', n, flags=re.IGNORECASE).strip()
    n = re.sub(r'\s+', ' ', n).upper().strip()
    if not n:
        return 'Dr. UNKNOWN'

    DOCTOR_MAP = {
        # ANUJ JAIN variants
        'ANUJ JANI DEEPAKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN DEEPANKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN DEEPAKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN/ DEEPANKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN / DEEPANKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN / DEEPAKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN / DEEPAKNAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN / DEEPANAKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN / DEENAPANKAR VERMA': 'ANUJ JAIN',
        'ANUJ JAIN / DEEPAK VERMA': 'ANUJ JAIN',
        'ANUJ JAIN/ DEEPAKAR VERMA': 'ANUJ JAIN',
        'ANU JAIN / DEEPANKAR VERMA': 'ANUJ JAIN',
        'ANU JAIN': 'ANUJ JAIN',
        'ANSU JAIN': 'ANUJ JAIN',
        'ANUJ JANI': 'ANUJ JAIN',
        'ANUJ JAIN  DEEPANKAR VERMA': 'ANUJ JAIN',

        # ANJU JAIN variants
        'ANJU JAIN DEEPAKAR VERMA': 'ANJU JAIN',
        'ANJU JAIN / DEEPANKAR VERMA': 'ANJU JAIN',
        'ANJU JAIN DEEPANKAR VERMA': 'ANJU JAIN',

        # ANKIT VARSHNEY variants
        'ANKIT VARSINEY': 'ANKIT VARSHNEY',
        'ANKIT VARSNEY': 'ANKIT VARSHNEY',

        # SHEKHAR SRIVASTAV variants
        'SHEKHAR SRIVASTAVA': 'SHEKHAR SRIVASTAV',

        # B.K. SINGH variants
        'B K SINGH': 'B.K. SINGH',
        'B. K. SINGH': 'B.K. SINGH',
        'BIKAS KUMAR SINGH': 'B.K. SINGH',
        'BIKAS KUMAR SINHA': 'B.K. SINGH',
        'BIKASH KUMAR SINGH': 'B.K. SINGH',

        # NIKHIL VERMA variants
        'NIKHIL  VERMA': 'NIKHIL VERMA',
        'NIKHIL R. VERMA': 'NIKHIL VERMA',

        # AMIT SHRIDHAR variants
        'AMIT SHRIDHAR': 'AMIT KUMAR SHRIDHAR',
        'AMIT KUMAR SRIDHAR': 'AMIT KUMAR SHRIDHAR',

        # AMIT KR SRIVASTAV / combos
        'AMIT KR SRIVASTAV / VIVEK KR CHHIMPA': 'AMIT KR SRIVASTAV',
        'AMIT KR SRIVASTAV / VIVEK KR CHHIPA': 'AMIT KR SRIVASTAV',
        'AMIT KR SRIVASTAV / VIVEK KR CHIMIPRA': 'AMIT KR SRIVASTAV',
        'AMIT KR SRIVASTAV / VIVEK KR CHIMPA': 'AMIT KR SRIVASTAV',
        'AMIT KR. SRIVASTAV / VIVEK KR. CHHIPA': 'AMIT KR SRIVASTAV',

        # VIVEK KUMAR CHHIMPA variants
        'VIVEK KUMAR CHHIPA': 'VIVEK KUMAR CHHIMPA',
        'VIVEK KUMAR CHIMPA': 'VIVEK KUMAR CHHIMPA',

        # AMAN ROHATGI combo
        'AMAN ROHATGI / B.K. SINGH': 'AMAN ROHATGI',

        # DEEPANKAR VERMA variants
        'DEEPANSANK VERMA': 'DEEPANKAR VERMA',
        'DEEPAKAR VERMA': 'DEEPANKAR VERMA',

        # VARUN THAREJA combo
        'VARUN THAREJA; DR. B.K. SINGH': 'VARUN THAREJA',
        'VARUN THAREJA; B.K. SINGH': 'VARUN THAREJA',
    }

    n = DOCTOR_MAP.get(n, n)
    return f"Dr. {n}"


# ----------------------------------------------------------------------------
# Data fetching
# ----------------------------------------------------------------------------

def fetch_uploader_daily_data(start_date, end_date, center_name=None):
    conn = None
    try:
        conn = get_db_connection()
        query = """
            SELECT
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by, 'Unknown') AS uploader,
                DATE(p.created_at AT TIME ZONE 'Asia/Kolkata') AS upload_date,
                COUNT(DISTINCT p.id) AS upload_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE DATE(p.created_at AT TIME ZONE 'Asia/Kolkata') >= %s
              AND DATE(p.created_at AT TIME ZONE 'Asia/Kolkata') <= %s
              AND (%s IS NULL OR c.name = %s)
            GROUP BY uploader, upload_date
            ORDER BY uploader, upload_date;
        """
        df = pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
        if not df.empty:
            df['uploader'] = df['uploader'].apply(normalize_uploader_name)
            df = df.groupby(['uploader', 'upload_date'], as_index=False)['upload_count'].sum()
        return df
    finally:
        if conn:
            conn.close()


def fetch_doctor_daily_data(start_date, end_date, center_name=None):
    conn = None
    try:
        conn = get_db_connection()
        query = """
            SELECT
                COALESCE(NULLIF(TRIM(pv.doctor_name), ''), d.name, 'Unknown') AS doctor,
                DATE(p.created_at AT TIME ZONE 'Asia/Kolkata') AS upload_date,
                COUNT(DISTINCT p.id) AS upload_count
            FROM public.prescriptions p
            LEFT JOIN public.patient_visits pv
                ON pv.prescription_id = p.id
            LEFT JOIN public.doctors d
                ON d.id = pv.doctor_id
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE DATE(p.created_at AT TIME ZONE 'Asia/Kolkata') >= %s
              AND DATE(p.created_at AT TIME ZONE 'Asia/Kolkata') <= %s
              AND (%s IS NULL OR c.name = %s)
            GROUP BY doctor, upload_date
            ORDER BY doctor, upload_date;
        """
        df = pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
        if not df.empty:
            df['doctor'] = df['doctor'].apply(normalize_doctor_name)
            df = df.groupby(['doctor', 'upload_date'], as_index=False)['upload_count'].sum()
        return df
    finally:
        if conn:
            conn.close()


# ----------------------------------------------------------------------------
# Styling helper
# ----------------------------------------------------------------------------

def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False,
                     align_h='center', align_v='center', font_size=11):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=font_size, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    cell.border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )


# ----------------------------------------------------------------------------
# Sheet builder
# ----------------------------------------------------------------------------

def build_sheet(ws, df, index_col, header_label, title_label, start_date, end_date):
    """Pivot: rows=index_col, columns=dates with data, values=counts.
    Adds a Performance summary table below the pivot."""
    if df.empty:
        ws['A1'] = "No data found for the selected date range."
        return

    pivot = df.pivot_table(
        index=index_col, columns='upload_date',
        values='upload_count', fill_value=0, aggfunc='sum'
    )
    # only dates that actually have uploads (any uploader/doctor > 0)
    date_cols = sorted([c for c in pivot.columns if pivot[c].sum() > 0])
    pivot = pivot[date_cols]
    pivot = pivot.loc[pivot.sum(axis=1) > 0]  # drop fully-empty rows
    pivot['Total'] = pivot.sum(axis=1)
    pivot = pivot.sort_values('Total', ascending=False)

    total_col_idx = len(date_cols) + 2
    grand_total = int(pivot['Total'].sum())

    # --- Title row ---
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col_idx)
    tc = ws.cell(row=1, column=1,
                 value=f"{title_label} ({start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')})")
    apply_cell_style(tc, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, font_size=14)

    # --- Header row ---
    hrow = 2
    hc = ws.cell(row=hrow, column=1, value=header_label)
    apply_cell_style(hc, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='left')
    for ci, d in enumerate(date_cols, start=2):
        c = ws.cell(row=hrow, column=ci, value=d.strftime('%d-%b'))
        apply_cell_style(c, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)
    c = ws.cell(row=hrow, column=total_col_idx, value="Total")
    apply_cell_style(c, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)

    # --- Data rows ---
    for ri, (name, row_data) in enumerate(pivot.iterrows(), start=hrow + 1):
        bg = COLORS['light_blue'] if (ri - hrow) % 2 == 0 else COLORS['white']
        cell = ws.cell(row=ri, column=1, value=name)
        apply_cell_style(cell, bg_color=bg, align_h='left', bold=True)
        for ci, d in enumerate(date_cols, start=2):
            cell = ws.cell(row=ri, column=ci, value=int(row_data[d]))
            apply_cell_style(cell, bg_color=bg)
        cell = ws.cell(row=ri, column=total_col_idx, value=int(row_data['Total']))
        apply_cell_style(cell, bg_color=COLORS['gray'], bold=True)

    # --- Grand total row ---
    grow = hrow + len(pivot) + 1
    cell = ws.cell(row=grow, column=1, value="Grand Total")
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='left')
    for ci, d in enumerate(date_cols, start=2):
        cell = ws.cell(row=grow, column=ci, value=int(pivot[d].sum()))
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)
    cell = ws.cell(row=grow, column=total_col_idx, value=grand_total)
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)

    # --- Column widths ---
    ws.column_dimensions['A'].width = 30
    for ci in range(2, total_col_idx + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 11

    # --- Performance summary table (below pivot, columns A-C) ---
    s_start = grow + 3
    month_label = start_date.strftime('%B %Y')
    ws.merge_cells(start_row=s_start, start_column=1, end_row=s_start, end_column=3)
    tc = ws.cell(row=s_start, column=1, value=f"{header_label} Performance ({month_label})")
    apply_cell_style(tc, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, font_size=12)

    sh_row = s_start + 1
    for ci, hdr in enumerate([header_label, 'Count', 'Distribution'], start=1):
        cell = ws.cell(row=sh_row, column=ci, value=hdr)
        apply_cell_style(cell, bg_color=COLORS['light_blue_2'], bold=True,
                         align_h='left' if ci == 1 else 'center')

    totals = pivot['Total'].sort_values(ascending=False)

    for ri, (name, count) in enumerate(totals.items(), start=sh_row + 1):
        count = int(count)
        pct = (count / grand_total * 100) if grand_total > 0 else 0
        bg = COLORS['light_blue'] if (ri - sh_row) % 2 == 0 else COLORS['white']
        cell = ws.cell(row=ri, column=1, value=name)
        apply_cell_style(cell, bg_color=bg, align_h='left', bold=True)
        cell = ws.cell(row=ri, column=2, value=count)
        apply_cell_style(cell, bg_color=bg)
        cell = ws.cell(row=ri, column=3, value=f"{pct:.0f}%")
        apply_cell_style(cell, bg_color=bg)

    gt_row = sh_row + len(totals) + 1
    cell = ws.cell(row=gt_row, column=1, value="Grand Total")
    apply_cell_style(cell, bg_color=COLORS['dark_green'] if 'dark_green' in COLORS else COLORS['dark_blue'],
                     font_color=COLORS['white'], bold=True, align_h='left')
    cell = ws.cell(row=gt_row, column=2, value=grand_total)
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)
    cell = ws.cell(row=gt_row, column=3, value="100%")
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------

def main():
    print("\n" + "=" * 60)
    print("UPLOADER / DOCTOR DAY-WISE PRESCRIPTION UPLOAD REPORT")
    print("=" * 60 + "\n")

    start_date, end_date, center_name = get_date_input()

    print(f"\nDate Range: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
    if center_name:
        print(f"Center: {center_name}")
    else:
        print("Center filter: ALL")

    print("\nFetching uploader-wise data...")
    uploader_df = fetch_uploader_daily_data(start_date, end_date, center_name)
    print(f"   Found {len(uploader_df)} uploader rows")

    print("Fetching doctor-wise data...")
    doctor_df = fetch_doctor_daily_data(start_date, end_date, center_name)
    print(f"   Found {len(doctor_df)} doctor rows")

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Uploader Wise"
    build_sheet(ws1, uploader_df, 'uploader', 'Uploader',
                'Uploader-wise Daily Uploads', start_date, end_date)

    ws2 = wb.create_sheet("Doctor Wise")
    build_sheet(ws2, doctor_df, 'doctor', 'Doctor',
                'Doctor-wise Daily Uploads', start_date, end_date)

    filename = f"Uploader_Report_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx"
    filepath = os.path.join(os.getcwd(), filename)

    try:
        wb.save(filepath)
    except PermissionError:
        timestamp = datetime.now().strftime("%H%M%S")
        filename = (f"Uploader_Report_{start_date.strftime('%d-%m-%Y')}"
                    f"_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx")
        filepath = os.path.join(os.getcwd(), filename)
        wb.save(filepath)

    print(f"\n{'=' * 60}")
    print("REPORT GENERATED SUCCESSFULLY!")
    print(f"{'=' * 60}")
    print(f"File saved: {filepath}")


if __name__ == "__main__":
    import warnings
    warnings.filterwarnings('ignore', category=UserWarning, module='pandas')
    main()
