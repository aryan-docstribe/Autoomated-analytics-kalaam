r"""
Continental Pilot - Counsellor-wise Day-wise Patient Outreach Trend
Fetches from each counsellor's first active date up to 25-Jun-2026.
Counsellors: sri.hari@kalaam.com, shiva.n@kalaam.com
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import date, timedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter

load_dotenv()

COLORS = {
    'dark_blue': '1F4E78',
    'light_blue': 'D6E4F5',
    'light_blue_2': 'B4C7E7',
    'white': 'FFFFFF',
    'gray': 'D9D9D9',
    'orange': 'FFC000',
    'green': '70AD47',
}

END_DATE = date(2026, 6, 25)

COUNSELLORS = [
    'sri.hari@kalaam.com',
    'shiva.n@kalaam.com',
]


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
        'database': 'continental-pilot',
        'user': os.getenv('DB_USER'),
        'password': os.getenv('DB_PASSWORD'),
        'port': port,
        'connect_timeout': connect_timeout,
    }
    if sslmode:
        conn_kwargs['sslmode'] = sslmode

    return psycopg2.connect(**conn_kwargs)


def apply_cell_style(cell, bg_color=None, font_color='000000', bold=False,
                     align_h='left', align_v='center', border=True):
    if bg_color:
        cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=align_h, vertical=align_v, wrap_text=True)
    if border:
        thin = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
        cell.border = thin


def fetch_daywise_outreach(conn, email: str) -> pd.DataFrame:
    """
    Returns a DataFrame with columns: call_date (date), patients_outreached (int),
    patients_connected (int).
    Covers from the counsellor's very first call_history row up to END_DATE.
    """
    query = """
        SELECT
            (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date  AS call_date,
            COUNT(DISTINCT ch.patient_id)                       AS patients_outreached,
            COUNT(DISTINCT CASE
                WHEN LOWER(TRIM(ch.call_status)) = 'connected'
                THEN ch.patient_id
            END)                                                AS patients_connected
        FROM public.call_history ch
        JOIN public.users u
            ON u.id = ch.created_by_id
        WHERE LOWER(TRIM(u.email)) = %s
          AND (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date <= %s
        GROUP BY (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date
        ORDER BY call_date ASC;
    """
    df = pd.read_sql(query, conn, params=(email.strip().lower(), END_DATE))
    df['call_date'] = pd.to_datetime(df['call_date']).dt.date
    df['patients_outreached'] = df['patients_outreached'].fillna(0).astype(int)
    df['patients_connected'] = df['patients_connected'].fillna(0).astype(int)
    return df


def fetch_all_counsellors(conn) -> dict:
    """Returns {email: DataFrame} for each counsellor."""
    result = {}
    for email in COUNSELLORS:
        df = fetch_daywise_outreach(conn, email)
        result[email] = df
        if df.empty:
            print(f"  [WARN] No data found for {email}")
        else:
            print(f"  {email}: {len(df)} days, {df['patients_outreached'].sum()} total outreached")
    return result


def get_display_name(email: str) -> str:
    mapping = {
        'sri.hari@kalaam.com': 'Sri Hari',
        'shiva.n@kalaam.com': 'Shiva N',
    }
    return mapping.get(email.lower(), email.split('@')[0])


def create_combined_trend_sheet(wb, data: dict):
    """
    Sheet 1 — side-by-side day-wise table with a line chart showing
    both counsellors' outreach trend.
    Columns: Date | Sri Hari Outreached | Sri Hari Connected | Shiva N Outreached | Shiva N Connected
    """
    ws = wb.create_sheet("Outreach Trend", 0)

    ws.merge_cells('A1:E1')
    ws['A1'] = "Day-wise Patient Outreach Trend – Sri Hari & Shiva N (up to 25-Jun-2026)"
    ws['A1'].font = Font(name='Calibri', size=14, bold=True, color='000000')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 8  # spacer

    # Build unified date range covering both counsellors
    all_dates = set()
    for df in data.values():
        all_dates.update(df['call_date'].tolist())
    if not all_dates:
        ws['A3'] = 'No data found.'
        return

    all_dates = sorted(all_dates)

    # Map each email -> dict of {date: outreached, date: connected}
    lookup = {}
    for email, df in data.items():
        lookup[email] = {
            row['call_date']: (int(row['patients_outreached']), int(row['patients_connected']))
            for _, row in df.iterrows()
        }

    emails = list(data.keys())
    names = [get_display_name(e) for e in emails]

    # Header row 3
    headers = ['Date']
    for name in names:
        headers.append(f'{name} – Outreached')
        headers.append(f'{name} – Connected')

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        apply_cell_style(cell, bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    # Data rows
    row = 4
    for d in all_dates:
        ws.cell(row=row, column=1, value=d.strftime('%d-%b-%Y'))
        apply_cell_style(ws.cell(row=row, column=1), align_h='center')

        for col_offset, email in enumerate(emails):
            out, conn = lookup[email].get(d, (0, 0))
            out_col = 2 + col_offset * 2
            conn_col = out_col + 1
            ws.cell(row=row, column=out_col, value=out)
            apply_cell_style(ws.cell(row=row, column=out_col), align_h='center')
            ws.cell(row=row, column=conn_col, value=conn)
            apply_cell_style(ws.cell(row=row, column=conn_col), align_h='center',
                             bg_color=COLORS['light_blue'])
        row += 1

    # Totals row
    ws.cell(row=row, column=1, value='Total')
    apply_cell_style(ws.cell(row=row, column=1), bg_color=COLORS['dark_blue'],
                     font_color=COLORS['white'], bold=True, align_h='center')
    for col_offset, email in enumerate(emails):
        df = data[email]
        out_total = int(df['patients_outreached'].sum())
        conn_total = int(df['patients_connected'].sum())
        out_col = 2 + col_offset * 2
        conn_col = out_col + 1
        ws.cell(row=row, column=out_col, value=out_total)
        apply_cell_style(ws.cell(row=row, column=out_col),
                         bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                         bold=True, align_h='center')
        ws.cell(row=row, column=conn_col, value=conn_total)
        apply_cell_style(ws.cell(row=row, column=conn_col),
                         bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                         bold=True, align_h='center')

    # Column widths
    ws.column_dimensions['A'].width = 16
    for i in range(2, len(headers) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 22

    # Line chart — outreached columns only (cols 2 and 4)
    chart = LineChart()
    chart.title = None
    chart.style = 10
    chart.y_axis.title = 'Patients Outreached'
    chart.x_axis.title = 'Date'
    chart.height = 12
    chart.width = 28

    data_end_row = row - 1  # last data row (before totals)
    cats = Reference(ws, min_col=1, min_row=4, max_row=data_end_row)

    series_cols = [2, 4]  # outreached cols for email[0], email[1]
    colors_series = ['1F4E78', '70AD47']
    for i, (sc, color, name) in enumerate(zip(series_cols, colors_series, names)):
        data_ref = Reference(ws, min_col=sc, min_row=3, max_row=data_end_row)
        chart.add_data(data_ref, titles_from_data=True)
        s = chart.series[i]
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 25000
        s.marker.symbol = 'circle'
        s.marker.size = 5
        s.marker.graphicalProperties.solidFill = color
        s.marker.graphicalProperties.line.solidFill = color

    chart.set_categories(cats)
    chart.legend.position = 'b'

    ws.add_chart(chart, f"G3")
    print("Sheet 1: Outreach Trend created")


def create_individual_sheet(wb, email: str, df: pd.DataFrame):
    """Per-counsellor sheet: date | outreached | connected | connection rate."""
    name = get_display_name(email)
    ws = wb.create_sheet(name)

    ws.merge_cells('A1:D1')
    ws['A1'] = f"{name} – Patient Outreach Trend (up to 25-Jun-2026)"
    ws['A1'].font = Font(name='Calibri', size=13, bold=True, color='000000')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 7

    headers = ['Date', 'Patients Outreached', 'Patients Connected', 'Connection Rate']
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        apply_cell_style(cell, bg_color=COLORS['light_blue_2'], bold=True, align_h='center')

    if df.empty:
        ws['A4'] = 'No data available.'
        apply_cell_style(ws['A4'], align_h='left')
        return

    row = 4
    for _, r in df.iterrows():
        out = int(r['patients_outreached'])
        conn = int(r['patients_connected'])
        rate = f"{round(conn / out * 100)}%" if out else '0%'

        ws.cell(row=row, column=1, value=r['call_date'].strftime('%d-%b-%Y'))
        apply_cell_style(ws.cell(row=row, column=1), align_h='center')
        ws.cell(row=row, column=2, value=out)
        apply_cell_style(ws.cell(row=row, column=2), align_h='center')
        ws.cell(row=row, column=3, value=conn)
        apply_cell_style(ws.cell(row=row, column=3), align_h='center',
                         bg_color=COLORS['light_blue'])
        ws.cell(row=row, column=4, value=rate)
        apply_cell_style(ws.cell(row=row, column=4), align_h='center')
        row += 1

    # Totals
    total_out = int(df['patients_outreached'].sum())
    total_conn = int(df['patients_connected'].sum())
    total_rate = f"{round(total_conn / total_out * 100)}%" if total_out else '0%'
    ws.cell(row=row, column=1, value='Total')
    ws.cell(row=row, column=2, value=total_out)
    ws.cell(row=row, column=3, value=total_conn)
    ws.cell(row=row, column=4, value=total_rate)
    for col in range(1, 5):
        apply_cell_style(ws.cell(row=row, column=col),
                         bg_color=COLORS['dark_blue'], font_color=COLORS['white'],
                         bold=True, align_h='center')

    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 18

    # Line chart for outreached
    chart = LineChart()
    chart.title = None
    chart.style = 10
    chart.y_axis.title = 'Patients Outreached'
    chart.x_axis.title = 'Date'
    chart.height = 11
    chart.width = 24
    chart.legend = None

    data_end_row = row - 1
    data_ref = Reference(ws, min_col=2, min_row=3, max_row=data_end_row)
    cats = Reference(ws, min_col=1, min_row=4, max_row=data_end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)

    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.line.solidFill = '1F4E78'
        s.graphicalProperties.line.width = 25000
        s.marker.symbol = 'circle'
        s.marker.size = 5
        s.marker.graphicalProperties.solidFill = '1F4E78'
        s.marker.graphicalProperties.line.solidFill = '1F4E78'

    ws.add_chart(chart, "F3")
    print(f"Sheet: {name} created")


def main():
    print("Connecting to continental-pilot DB...")
    conn = get_db_connection()
    print("Connected.\n")

    print("Fetching day-wise outreach data...")
    data = fetch_all_counsellors(conn)
    conn.close()

    wb = Workbook()
    wb.remove(wb.active)  # remove default empty sheet

    create_combined_trend_sheet(wb, data)
    for email in COUNSELLORS:
        create_individual_sheet(wb, email, data[email])

    filename = "Continental_Counsellor_Outreach_Trend_till_25Jun2026.xlsx"
    wb.save(filename)
    print(f"\nReport saved: {filename}")


if __name__ == '__main__':
    main()
