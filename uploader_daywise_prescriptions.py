"""
Uploader-wise Day-wise Prescription Count Report
Generates an Excel with a pivot table: rows = uploaders, columns = dates,
values = prescription count uploaded that day.
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, timedelta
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
    'gray': 'D9D9D9',
    'light_green': 'C6E0B4',
    'orange': 'FFC000',
}


def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    connect_timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')

    try:
        with socket.create_connection((host, int(port)), timeout=connect_timeout):
            pass
    except OSError as e:
        raise ConnectionError(
            f"DB not reachable: host={host}, port={port}. Error: {e}"
        ) from e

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

            print(f"\nDate range: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
            print(f"Center: {center_name or 'ALL'}")
            return start_date, end_date, center_name
        except ValueError:
            print("Invalid date format. Please use DD-MM-YYYY.\n")


def fetch_uploader_daywise(start_date, end_date, center_name=None):
    """
    Fetch prescription count grouped by uploader AND IST date.
    Returns a DataFrame with columns: uploader, prescription_date, count
    """
    conn = None
    try:
        conn = get_db_connection()
        start_datetime = f"{start_date.strftime('%Y-%m-%d')} 00:00:00"
        end_datetime = f"{(end_date + timedelta(days=1)).strftime('%Y-%m-%d')} 00:00:00"

        query = """
            SELECT
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by::text, 'Unknown') AS uploader,
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date AS prescription_date,
                COUNT(DISTINCT p.id) AS prescription_count
            FROM public.prescriptions p
            LEFT JOIN public.users u
                ON u.id = p.uploaded_by
            LEFT JOIN public.centers c
                ON c.id = p.center_id
            WHERE p.created_at >= (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND p.created_at < (
                TIMESTAMP %s AT TIME ZONE 'Asia/Kolkata' AT TIME ZONE 'UTC'
            )
              AND (%s IS NULL OR c.name = %s)
            GROUP BY
                COALESCE(NULLIF(TRIM(u.first_name), ''), p.uploaded_by::text, 'Unknown'),
                (p.created_at AT TIME ZONE 'Asia/Kolkata')::date
            ORDER BY
                uploader ASC,
                prescription_date ASC;
        """

        df = pd.read_sql(
            query,
            conn,
            params=(start_datetime, end_datetime, center_name, center_name)
        )
        return df
    finally:
        if conn:
            conn.close()


def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False,
                     align_h='center', align_v='center', border=True, font_size=11):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=font_size, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    if border:
        thin = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
        cell.border = thin


def build_excel(pivot_df, start_date, end_date, center_name, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Uploader Day-wise Rx Count"

    date_cols = [c for c in pivot_df.columns if c not in ('uploader', 'Total')]
    all_cols = ['uploader'] + date_cols + ['Total']

    # ---- Title row ----
    title_text = (
        f"Uploader-wise Day-wise Prescription Count  |  "
        f"{start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}"
        + (f"  |  Center: {center_name}" if center_name else "")
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(all_cols))
    title_cell = ws.cell(row=1, column=1, value=title_text)
    apply_cell_style(title_cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center', font_size=13, border=False)
    ws.row_dimensions[1].height = 28

    # ---- Header row ----
    for col_idx, col_name in enumerate(all_cols, start=1):
        if col_name == 'uploader':
            header_val = 'Uploader'
        elif col_name == 'Total':
            header_val = 'Total'
        else:
            # Format date header as "DD-Mon" e.g. "01-Jun"
            try:
                dt = pd.to_datetime(col_name)
                header_val = dt.strftime('%d-%b')
            except Exception:
                header_val = str(col_name)

        cell = ws.cell(row=2, column=col_idx, value=header_val)
        apply_cell_style(cell, bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    # ---- Data rows ----
    for row_idx, row_data in enumerate(pivot_df.itertuples(index=False), start=3):
        for col_idx, col_name in enumerate(all_cols, start=1):
            val = getattr(row_data, col_name.replace('-', '_'), None)
            # pandas replaces hyphens in column names; access via position instead
            val = pivot_df.iloc[row_idx - 3][col_name]

            if col_name == 'uploader':
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                apply_cell_style(cell, align_h='left', bg_color=COLORS['light_blue'])
            elif col_name == 'Total':
                cell = ws.cell(row=row_idx, column=col_idx, value=int(val) if val else 0)
                apply_cell_style(cell, bold=True, bg_color=COLORS['light_blue_2'], align_h='center')
            else:
                display_val = int(val) if val and val > 0 else ''
                cell = ws.cell(row=row_idx, column=col_idx, value=display_val)
                apply_cell_style(cell, align_h='center')

    # ---- Grand Total row ----
    total_row_idx = len(pivot_df) + 3
    ws.merge_cells(start_row=total_row_idx, start_column=1, end_row=total_row_idx, end_column=1)
    cell = ws.cell(row=total_row_idx, column=1, value='Grand Total')
    apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                     bold=True, align_h='center')

    for col_idx, col_name in enumerate(all_cols, start=1):
        if col_name == 'uploader':
            continue
        col_sum = int(pivot_df[col_name].sum())
        cell = ws.cell(row=total_row_idx, column=col_idx, value=col_sum)
        apply_cell_style(cell, bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                         bold=True, align_h='center')

    # ---- Column widths ----
    ws.column_dimensions[get_column_letter(1)].width = 22  # uploader
    for col_idx in range(2, len(all_cols)):
        ws.column_dimensions[get_column_letter(col_idx)].width = 10
    ws.column_dimensions[get_column_letter(len(all_cols))].width = 10  # Total

    wb.save(output_path)
    print(f"\nExcel saved: {output_path}")


def main():
    start_date, end_date, center_name = get_date_input()

    print("\nFetching data from database...")
    raw_df = fetch_uploader_daywise(start_date, end_date, center_name)

    if raw_df.empty:
        print("No prescription data found for the given range.")
        return

    raw_df['prescription_date'] = pd.to_datetime(raw_df['prescription_date'])
    raw_df['prescription_count'] = raw_df['prescription_count'].fillna(0).astype(int)

    # Pivot: rows = uploader, columns = date
    pivot = raw_df.pivot_table(
        index='uploader',
        columns='prescription_date',
        values='prescription_count',
        aggfunc='sum',
        fill_value=0
    )
    pivot.columns = [c.strftime('%Y-%m-%d') for c in pivot.columns]
    pivot = pivot.reset_index()
    pivot.columns.name = None

    # Sort uploaders by total descending
    date_cols = [c for c in pivot.columns if c != 'uploader']
    pivot['Total'] = pivot[date_cols].sum(axis=1)
    pivot = pivot.sort_values('Total', ascending=False).reset_index(drop=True)

    center_suffix = f"_{center_name.replace(' ', '_')}" if center_name else ""
    output_filename = (
        f"Uploader_Daywise_Prescriptions"
        f"_{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}"
        f"{center_suffix}.xlsx"
    )
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), output_filename)

    build_excel(pivot, start_date, end_date, center_name, output_path)

    # Quick summary
    print(f"\nSummary:")
    print(f"  Total uploaders: {len(pivot)}")
    print(f"  Total prescriptions: {pivot['Total'].sum()}")
    print(f"  Date range: {start_date} to {end_date}")
    print(f"\nTop 5 uploaders:")
    for _, r in pivot.head(5).iterrows():
        print(f"  {r['uploader']}: {r['Total']}")


if __name__ == '__main__':
    main()
