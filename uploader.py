r"""
Uploader-wise Daily Upload Report
Generates an Excel report with:
- Rows: Each uploader (counsellor)
- Columns: Each date in the selected range
- Values: Number of prescriptions uploaded by that uploader on that date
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
    'white': 'FFFFFF',
    'black': '000000',
    'gray': 'D9D9D9',
}


def get_db_connection():
    """Create and return database connection"""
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
    """Get date range input from user"""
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


def fetch_uploader_daily_data(start_date, end_date, center_name=None):
    """Fetch uploader-wise daily prescription upload counts"""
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
        return pd.read_sql(query, conn, params=(start_date, end_date, center_name, center_name))
    finally:
        if conn:
            conn.close()


def normalize_doctor_name(name):
    """Normalize doctor name: strip prefix, fix typos, uppercase"""
    if not name or not isinstance(name, str):
        return 'UNKNOWN'

    n = name.strip().replace('\t', ' ')

    # Strip DR/Dr/DR./Dr. prefix variants
    n = re.sub(r'^(DR\.?|Dr\.?)\s*[-]?\s*', '', n, flags=re.IGNORECASE).strip()

    # Normalize spaces and uppercase
    n = re.sub(r'\s+', ' ', n).upper().strip()

    if not n:
        return 'UNKNOWN'

    # Map known typos/variations to canonical names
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
        'ANUJ JAIN DEEPANKAR VERMA': 'ANUJ JAIN',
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
        'B K Singh': 'B.K. SINGH',
        'B. K. SINGH': 'B.K. SINGH',
        'BIKAS KUMAR SINGH': 'B.K. SINGH',
        'BIKAS KUMAR SINHA': 'B.K. SINGH',
        'BIKASH KUMAR SINGH': 'B.K. SINGH',

        # NIKHIL VERMA variants
        'NIKHIL  VERMA': 'NIKHIL VERMA',
        'NIKHIL R. VERMA': 'NIKHIL VERMA',

        # AMIT SHRIDHAR variants
        'AMIT KUMAR SHRIDHAR': 'AMIT KUMAR SHRIDHAR',
        'AMIT SHRIDHAR': 'AMIT KUMAR SHRIDHAR',
        'AMIT KR SRIVASTAV / VIVEK KR CHHIMPA': 'AMIT KR SRIVASTAV',
        'AMIT KR SRIVASTAV / VIVEK KR CHHIPA': 'AMIT KR SRIVASTAV',
        'AMIT KR SRIVASTAV / VIVEK KR CHIMIPRA': 'AMIT KR SRIVASTAV',
        'AMIT KR SRIVASTAV / VIVEK KR CHIMPA': 'AMIT KR SRIVASTAV',
        'AMIT KR. SRIVASTAV / VIVEK KR. CHHIPA': 'AMIT KR SRIVASTAV',
        'AMIT KUMAR SRIDHAR': 'AMIT KUMAR SHRIDHAR',
        'AMIT KR SRIVASTAV': 'AMIT KR SRIVASTAV',

        # VIVEK KUMAR CHHIMPA variants
        'VIVEK KUMAR CHHIPA': 'VIVEK KUMAR CHHIMPA',
        'VIVEK KUMAR CHIMPA': 'VIVEK KUMAR CHHIMPA',

        # AMAN ROHATGI combo
        'AMAN ROHATGI / B.K. SINGH': 'AMAN ROHATGI',

        # DEEPANSANK VERMA
        'DEEPANSANK VERMA': 'DEEPANKAR VERMA',

        # ANKIT VARSNEY
        'ANKIT VARSNEY': 'ANKIT VARSHNEY',

        # VARUN THAREJA combo
        'VARUN THAREJA; DR. B.K. SINGH': 'VARUN THAREJA',
        'VARUN THAREJA; B.K. SINGH': 'VARUN THAREJA',

        # KANIE VERMA
        'KANIE VERMA': 'KANIE VERMA',
    }

    n = DOCTOR_MAP.get(n, n)
    return f"Dr. {n}"


def fetch_doctor_daily_data(start_date, end_date, center_name=None):
    """Fetch doctor-wise daily prescription upload counts"""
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

        # Normalize doctor names and re-aggregate
        if not df.empty:
            df['doctor'] = df['doctor'].apply(normalize_doctor_name)
            df = df.groupby(['doctor', 'upload_date'], as_index=False)['upload_count'].sum()

        return df
    finally:
        if conn:
            conn.close()


def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False, align_h='center', align_v='center'):
    """Apply styling to a cell"""
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    cell.border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )


def build_sheet(ws, df, index_col, title_label, start_date, end_date, add_summary=False):
    """Build a pivot sheet with rows=index_col, columns=dates, values=counts"""
    if df.empty:
        ws['A1'] = "No data found for the selected date range."
        return

    pivot = df.pivot_table(index=index_col, columns='upload_date', values='upload_count', fill_value=0, aggfunc='sum')
    pivot = pivot.sort_index()
    pivot['Total'] = pivot.sum(axis=1)

    all_dates = pd.date_range(start_date, end_date).date
    for d in all_dates:
        if d not in pivot.columns:
            pivot[d] = 0

    date_cols = sorted([c for c in pivot.columns if c != 'Total'])
    pivot = pivot[date_cols + ['Total']]

    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(date_cols) + 2)
    title_cell = ws.cell(row=1, column=1)
    title_cell.value = f"{title_label} ({start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')})"
    apply_cell_style(title_cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)
    title_cell.font = Font(name='Calibri', size=14, bold=True, color=COLORS['white'])

    # Header row
    header_row = 3
    header_label = index_col.replace('_', ' ').title()
    ws.cell(row=header_row, column=1, value=header_label)
    apply_cell_style(ws.cell(row=header_row, column=1), bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='left')

    for col_idx, d in enumerate(date_cols, start=2):
        cell = ws.cell(row=header_row, column=col_idx, value=d.strftime('%d-%b'))
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)

    total_col = len(date_cols) + 2
    cell = ws.cell(row=header_row, column=total_col, value="Total")
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)

    # Data rows
    for row_idx, (name, row_data) in enumerate(pivot.iterrows(), start=header_row + 1):
        cell = ws.cell(row=row_idx, column=1, value=name)
        apply_cell_style(cell, align_h='left')

        for col_idx, d in enumerate(date_cols, start=2):
            val = int(row_data[d])
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            bg = COLORS['light_blue'] if (row_idx - header_row) % 2 == 0 else COLORS['white']
            apply_cell_style(cell, bg_color=bg)

        total_val = int(row_data['Total'])
        cell = ws.cell(row=row_idx, column=total_col, value=total_val)
        apply_cell_style(cell, bg_color=COLORS['gray'], bold=True)

    # Grand total row
    grand_row = header_row + len(pivot) + 1
    cell = ws.cell(row=grand_row, column=1, value="Grand Total")
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='left')

    for col_idx, d in enumerate(date_cols, start=2):
        val = int(pivot[d].sum())
        cell = ws.cell(row=grand_row, column=col_idx, value=val)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)

    grand_total = int(pivot['Total'].sum())
    cell = ws.cell(row=grand_row, column=total_col, value=grand_total)
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)

    # Column widths
    ws.column_dimensions['A'].width = 30
    for col_idx in range(2, total_col + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 12

    # Summary table (Doctor Performance with Count & Distribution %)
    if add_summary:
        summary_start = grand_row + 3
        # Title
        ws.merge_cells(start_row=summary_start, start_column=1, end_row=summary_start, end_column=3)
        title_cell = ws.cell(row=summary_start, column=1)
        title_cell.value = f"{header_label} Performance ({start_date.strftime('%B %Y')})"
        apply_cell_style(title_cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)
        title_cell.font = Font(name='Calibri', size=13, bold=True, color=COLORS['white'])

        # Headers
        sh_row = summary_start + 1
        for ci, hdr in enumerate([header_label, 'Count', 'Distribution'], start=1):
            cell = ws.cell(row=sh_row, column=ci, value=hdr)
            apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True,
                             align_h='left' if ci == 1 else 'center')

        # Sort by total descending
        totals = pivot['Total'].sort_values(ascending=False)

        for ri, (name, count) in enumerate(totals.items(), start=sh_row + 1):
            count = int(count)
            pct = (count / grand_total * 100) if grand_total > 0 else 0

            cell = ws.cell(row=ri, column=1, value=name)
            bg = COLORS['light_blue'] if (ri - sh_row) % 2 == 0 else COLORS['white']
            apply_cell_style(cell, bg_color=bg, align_h='left')

            cell = ws.cell(row=ri, column=2, value=count)
            apply_cell_style(cell, bg_color=bg)

            cell = ws.cell(row=ri, column=3, value=f"{pct:.0f}%")
            apply_cell_style(cell, bg_color=bg)

        # Grand total row in summary
        gt_row = sh_row + len(totals) + 1
        cell = ws.cell(row=gt_row, column=1, value="Grand Total")
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True, align_h='left')
        cell = ws.cell(row=gt_row, column=2, value=grand_total)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)
        cell = ws.cell(row=gt_row, column=3, value="100%")
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'], bold=True)


def main():
    print("\n" + "=" * 60)
    print("UPLOADER-WISE DAILY UPLOAD REPORT")
    print("=" * 60 + "\n")

    start_date, end_date, center_name = get_date_input()

    print(f"\nDate Range: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
    if center_name:
        print(f"Center: {center_name}")

    print("\nFetching uploader-wise data...")
    uploader_df = fetch_uploader_daily_data(start_date, end_date, center_name)
    print(f"Found {len(uploader_df)} uploader records")

    print("Fetching doctor-wise data...")
    doctor_df = fetch_doctor_daily_data(start_date, end_date, center_name)
    print(f"Found {len(doctor_df)} doctor records")

    wb = Workbook()
    # Sheet 1: Uploader Wise
    ws1 = wb.active
    ws1.title = "Uploader Wise Uploads"
    build_sheet(ws1, uploader_df, 'uploader', 'Uploader-wise Daily Uploads', start_date, end_date)

    # Sheet 2: Doctor Wise (with summary table)
    ws2 = wb.create_sheet("Doctor Wise Uploads")
    build_sheet(ws2, doctor_df, 'doctor', 'Doctor-wise Daily Uploads', start_date, end_date, add_summary=True)

    os.makedirs("reports", exist_ok=True)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f"reports/Uploader_Report_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}_{timestamp}.xlsx"
    wb.save(filename)
    print(f"\nReport saved: {filename}")


if __name__ == "__main__":
    main()
