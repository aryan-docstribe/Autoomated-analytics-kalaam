"""
Export all patients whose prescriptions were uploaded by the "alok" and
"subhrata" users.

Columns: patient_id, patient_name, department, doctor_name, uploader_name,
agent_name, phone, uploaded_at, visit_date.
"""

import os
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
    'header': '2E75B6',
    'white': 'FFFFFF',
    'even': 'EBF3FB',
    'odd': 'FFFFFF',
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
        raise ConnectionError(f"DB not reachable: host={host}, port={port}. {e}") from e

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


# Match uploader by first_name (case-insensitive) for "alok" and "subhrata".
# ILIKE patterns catch e.g. "Subhrata", "Subrata", "Alok Kumar".
UPLOADER_PATTERNS = ['alok%', 'subhrata%', 'subrata%']

SQL = """
    SELECT
        p.id::text                                                           AS patient_id,
        p.name                                                               AS patient_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        TRIM(CONCAT(COALESCE(up.first_name,''),' ',COALESCE(up.last_name,''))) AS uploader_name,
        TRIM(CONCAT(COALESCE(ag.first_name,''),' ',COALESCE(ag.last_name,''))) AS agent_name,
        p.phone                                                              AS phone,
        (pr.created_at AT TIME ZONE 'Asia/Kolkata')                          AS uploaded_at,
        pv.visit_date                                                        AS visit_date
    FROM public.prescriptions pr
    JOIN public.users         up ON up.id = pr.uploaded_by
    LEFT JOIN public.patient_visits pv ON pv.prescription_id = pr.id
    LEFT JOIN public.patients  p  ON p.id = pv.patient_id
    LEFT JOIN public.users     ag ON ag.id = p.agent_id
    WHERE LOWER(TRIM(up.first_name)) LIKE ANY(%s::text[])
    ORDER BY uploader_name, department, doctor_name, patient_name, uploaded_at;
"""


def apply_style(cell, bg=None, fc='000000', bold=False, ah='left', sz=10):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=sz, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=True)
    s = Side(style='thin')
    cell.border = Border(left=s, right=s, top=s, bottom=s)


def build_excel(df, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Prescriptions"

    cols = [
        ('Patient ID', 38), ('Patient Name', 24), ('Department', 22),
        ('Doctor Name', 26), ('Uploader Name', 20), ('Agent Name', 20),
        ('Phone', 16), ('Uploaded At', 20), ('Visit Date', 14),
    ]
    keys = ['patient_id', 'patient_name', 'department', 'doctor_name',
            'uploader_name', 'agent_name', 'phone', 'uploaded_at', 'visit_date']

    last_col = get_column_letter(len(cols))
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = "Prescriptions Uploaded by Alok & Subhrata"
    apply_style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', sz=13)
    ws.row_dimensions[1].height = 26

    for ci, (hdr, w) in enumerate(cols, 1):
        apply_style(ws.cell(row=2, column=ci, value=hdr),
                    bg=COLORS['header'], fc=COLORS['white'], bold=True, ah='center')
        ws.column_dimensions[get_column_letter(ci)].width = w

    for ri, (_, row) in enumerate(df.iterrows(), start=3):
        bg = COLORS['even'] if ri % 2 == 0 else COLORS['odd']
        for ci, key in enumerate(keys, 1):
            val = row[key]
            if pd.isna(val):
                val = ''
            elif key in ('uploaded_at', 'visit_date'):
                try:
                    val = pd.to_datetime(val).strftime(
                        '%d-%m-%Y %H:%M' if key == 'uploaded_at' else '%d-%m-%Y')
                except Exception:
                    val = str(val)
            else:
                val = str(val)
            apply_style(ws.cell(row=ri, column=ci, value=val), bg=bg)

    ws.freeze_panes = 'A3'
    wb.save(output_path)
    print(f"Excel saved: {output_path}")


def main():
    print("Fetching prescriptions uploaded by Alok & Subhrata...")
    with get_db_connection() as conn:
        df = pd.read_sql(SQL, conn, params=(UPLOADER_PATTERNS,))

    if df.empty:
        print("No matching prescriptions found.")
        return

    print(f"Rows fetched: {len(df)}")
    print("\nUploader breakdown:")
    print(df['uploader_name'].value_counts().to_string())

    out = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        f"Prescriptions_Alok_Subhrata_{datetime.now().strftime('%d-%m-%Y')}.xlsx"
    )
    build_excel(df, out)


if __name__ == '__main__':
    main()
