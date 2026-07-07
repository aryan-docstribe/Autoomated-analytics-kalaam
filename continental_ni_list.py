r"""
Continental Pilot — Not Interested Patient List (simple flat export).

One row per UNIQUE Not Interested patient for a given day (defaults to today),
scoped exactly like NI_continental.py's fetch_ni_data():

  - call_history rows with call_reason IN ('not_interested', 'notinterested')
  - each call's meta_data->selected_actions -> visits_actions tasks
  - keep only action_type IN ('ip_admission', 'procedure')
  - per patient, prefer the ip_admission task; fall back to procedure
  - the chosen call is the most recent NI call carrying that priority task

Columns:
  Client UHID | Patient Name | Department | Doctor Name | PA Name | Remarks

Remarks are the actual text written on the chosen NI call (call_history.remarks).
"""

import os
import socket
import psycopg2
import pandas as pd
from datetime import datetime, date
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

# Same excluded internal/system accounts as NI_continental.py
EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',   # Rishav
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',   # Admin User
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
        'database': os.getenv('DB_NAME'),
        'user': os.getenv('DB_USER'),
        'password': os.getenv('DB_PASSWORD'),
        'port': port,
        'connect_timeout': connect_timeout,
    }
    if sslmode:
        conn_kwargs['sslmode'] = sslmode
    return psycopg2.connect(**conn_kwargs)


def fetch_ni_patients(start_date, end_date):
    """One row per UNIQUE NI patient (ip_admission priority, procedure fallback).

    Mirrors NI_continental.py fetch_ni_data() scoping; returns the columns the
    user asked for plus the actual call remarks.
    """
    sql = """
    WITH ni_tasks AS (
        SELECT
            ch.id              AS call_id,
            ch.patient_id,
            ch.created_by_id   AS agent_id,
            ch.remarks,
            ch.created_at,
            va.action_type
        FROM public.call_history ch
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa ON ch.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.call_reason IN ('not_interested', 'notinterested')
          AND ch.created_by_id != ALL(%s)
          AND va.action_type IN ('ip_admission', 'procedure')
    ),
    chosen AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            agent_id,
            remarks,
            created_at,
            action_type AS task_type
        FROM ni_tasks
        ORDER BY
            patient_id,
            CASE action_type WHEN 'ip_admission' THEN 0 ELSE 1 END,
            created_at DESC
    )
    SELECT
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS pa_name,
        COALESCE(c.remarks, '')                                              AS remarks
    FROM chosen c
    LEFT JOIN public.patients p ON p.id = c.patient_id
    LEFT JOIN public.users    u ON u.id = c.agent_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))              AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g')) AS department
        FROM public.patient_visits
        WHERE patient_id = c.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    ORDER BY department, doctor_name, pa_name, patient_name;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, EXCLUDED_IDS))
    return df


def style(cell, bg=None, fc='000000', bold=False, ah='center', wrap=True):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=wrap)
    thin = Side(style='thin')
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def build_excel(df, start_date, end_date, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Not Interested Patients"

    headers = ['Client UHID', 'Patient Name', 'Department', 'Doctor Name', 'PA Name', 'Remarks']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    if start_date == end_date:
        label = start_date.strftime('%d %b %Y')
    else:
        label = f"{start_date.strftime('%d %b')} - {end_date.strftime('%d %b %Y')}"

    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = f"Continental — Not Interested Patients  ({label})"
    style(ws['A1'], bg='1F4E78', fc='FFFFFF', bold=True, ah='center')
    ws.row_dimensions[1].height = 30

    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h), bg='1F4E78', fc='FFFFFF', bold=True)
    ws.row_dimensions[2].height = 26

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1, value="No Not Interested patients found for this date range."),
              bg='FCE4D6', bold=True)
    else:
        row = 3
        toggle = False
        for _, r in df.iterrows():
            bg = 'F2F2F2' if toggle else 'FFFFFF'
            toggle = not toggle
            vals = [r['client_uhid'], r['patient_name'], r['department'],
                    r['doctor_name'], r['pa_name'], r['remarks']]
            for ci, v in enumerate(vals, 1):
                ah = 'left' if ci in (2, 3, 4, 5, 6) else 'center'
                style(ws.cell(row=row, column=ci, value=('' if v is None else str(v))), bg=bg, ah=ah)
            row += 1

        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        style(ws.cell(row=row, column=1, value=f"TOTAL NOT INTERESTED PATIENTS: {len(df)}"),
              bg='548235', fc='FFFFFF', bold=True)
        ws.row_dimensions[row].height = 24

    widths = [18, 28, 26, 26, 22, 60]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A3'

    wb.save(out_path)
    return out_path


def get_date_input():
    """Default to today on blank input; otherwise parse a single day or range."""
    today = date.today()

    def _clean(x):
        return x.replace('﻿', '').strip()

    s = _clean(input(f"Enter START date (DD-MM-YYYY) [default {today.strftime('%d-%m-%Y')} = today]: "))
    if not s:
        return today, today
    start_date = datetime.strptime(s, "%d-%m-%Y").date()
    e = _clean(input("Enter END date   (DD-MM-YYYY) [blank = same as start]: "))
    end_date = datetime.strptime(e, "%d-%m-%Y").date() if e else start_date
    return start_date, end_date


def main():
    start_date, end_date = get_date_input()
    print(f"\nFetching Not Interested patients from "
          f"{start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')} ...\n")

    df = fetch_ni_patients(start_date, end_date)
    print(f"  Found {len(df)} unique Not Interested patient(s).")

    if start_date == end_date:
        fname = f"Continental_NotInterested_{start_date.strftime('%d-%m-%Y')}.xlsx"
    else:
        fname = (f"Continental_NotInterested_"
                 f"{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx")
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), fname)

    build_excel(df, start_date, end_date, out_path)
    print(f"\n  Saved: {out_path}")


if __name__ == "__main__":
    main()
