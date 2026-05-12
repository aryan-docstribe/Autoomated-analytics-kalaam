r"""
Department-wise + Doctor-wise + Agent-wise Not Interested Patient Report
For Continental Pilot DB.

Three-sheet Excel report:
  Sheet 1 — "Not Interested Patients":
    Department | Doctor | Agent | Client UHID | Patient | Task Type | Task Title | Remarks
    One row per UNIQUE NI patient (priority ip_admission task; fallback procedure).

  Sheet 2 — "IP Admission Analytics":
    Per-Agent metrics (Outreach / Connected / Completed / Bookings / Follow Up /
    Not Interested) — distinct patient counts. Sort by outreach DESC, single
    TOTAL row at bottom (mirrors reference SQL with GROUPING SETS).

  Sheet 3 — "Raw Engagement Data":
    Client UHID | Patient | Phone | Doctor | Department | Agent | Action Type |
    Workflow Status | Workflow Secondary Status | Scope
    One row per (call × selected task) for patients in IPD scope.

Each NI call may have multiple selected tasks (via meta_data->selected_actions →
visits_actions); we emit one row per task so users can see exactly which task was
marked Not Interested.

Pulls call_history rows with call_reason in ('not_interested', 'notinterested'),
joins each patient to their latest patient_visits row for doctor + department.
"""

import os
import re
import socket
import textwrap
import psycopg2
import psycopg2.extras
import pandas as pd
from datetime import datetime, timedelta
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

load_dotenv()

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
    'dept_band':    '305496',
    'doctor_band':  '8FAADC',
    'row_alt':      'F2F2F2',
}

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',  # Rishav
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',  # Admin User
]

PA_MAPPING_FILE = os.path.join(os.path.dirname(__file__), 'PA doctor mapping.xlsx')

# Hardcoded email → department mapping (mirrors generate_analytics.py).
# Used by the Pending Opportunities slide so dept attribution matches that report exactly.
EMAIL_DEPT_MAP = {
    'anila@kalaam.com':         'Medical Gastroenterology',
    'anjali@kalaam.com':        'Obstetrics & Gynaecology',
    'aruna@kalaam.com':         'Obstetrics & Gynaecology',
    'bhagya@kalaam.com':        'Medical Gastroenterology',
    'bhavitha@kalaam.com':      'Surgical Oncology',
    'chinna@kalaam.com':        'Orthopaedics',
    'deepika@kalaam.com':       'Cardiology',
    'devika@kalaam.com':        'Neurology',
    'durgeshwari@kalaam.com':   'Neuro Surgery',
    'grace@kalaam.com':         'Orthopaedics',
    'harshini@kalaam.com':      'Neuro Surgery',
    'hasini@kalaam.com':        'Medical Gastroenterology',
    'irfan@kalaam.com':         'ENT',
    'jani@kalaam.com':          'Neurology',
    'kunta@kalaam.com':         'Medical Gastroenterology',
    'manasa@kalaam.com':        'Neurology',
    'mary@kalaam.com':          'Surgical Oncology',
    'prabhu@kalaam.com':        'Cardiology',
    'pragnya@kalaam.com':       'Neuro Surgery',
    'remidala@kalaam.com':      'Orthopaedics',
    'sabavath@kalaam.com':      'Nephrology',
    'sahruja@kalaam.com':       'Obstetrics & Gynaecology',
    'santhosh@kalaam.com':      'Medical Gastroenterology',
    'soumitra@kalaam.com':      'Urology',
    'soumya@kalaam.com':        'Neurology',
    'srilekha@kalaam.com':      'Orthopaedics',
    'sumanth@kalaam.com':       'Neuro Surgery',
    'surendra@kalaam.com':      'Cardiology',
    'swetha@kalaam.com':        'Surgical Oncology',
    'syeda@kalaam.com':         'Nephrology',
    'tabassum@kalaam.com':      'ENT',
    'thara@kalaam.com':         'Medical Gastroenterology',
    'vishal@kalaam.com':        'Oncology',
    'yatham@kalaam.com':        'Urology',
    'yerolla@kalaam.com':       'Cardiology',
}


def load_pa_mapping():
    """Load PA → (doctor, department) from 'PA doctor mapping.xlsx'.
    Returns two dicts keyed by lowercase email."""
    email_doctor = {}
    email_dept   = {}
    if not os.path.exists(PA_MAPPING_FILE):
        print(f"  [warn] PA mapping file not found: {PA_MAPPING_FILE}")
        return email_doctor, email_dept
    from openpyxl import load_workbook
    wb = load_workbook(PA_MAPPING_FILE, read_only=True, data_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        # File columns: PA Name | Doctor | Department | Username (email)
        _pa_name, doctor, dept, email = (list(row) + [None, None, None, None])[:4]
        key = str(email or '').strip().lower()
        if not key:
            continue
        email_doctor[key] = (doctor or '').strip()
        email_dept[key]   = (dept   or '').strip()
    wb.close()
    return email_doctor, email_dept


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


def style(cell, bg=None, fc='000000', bold=False, ah='center', av='center', wrap=True, border=True, size=11):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical=av, wrap_text=wrap)
    if border:
        thin = Side(style='thin')
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def export_sheet_as_png(ws, out_path, font_size=18, wrap_cell_chars=40, wrap_header_chars=16):
    """Render an openpyxl worksheet to PNG in the same style as
    generate_analytics.py — honors merged cells, fills, bold, font color,
    and horizontal alignment.
    """
    max_row = ws.max_row
    max_col = ws.max_column
    if max_row == 0 or max_col == 0:
        return

    # Map merged ranges: top-left -> (row_span, col_span); mark other cells covered
    merged_span = {}
    covered = set()
    for mr in ws.merged_cells.ranges:
        merged_span[(mr.min_row, mr.min_col)] = (
            mr.max_row - mr.min_row + 1,
            mr.max_col - mr.min_col + 1,
        )
        for r in range(mr.min_row, mr.max_row + 1):
            for c in range(mr.min_col, mr.max_col + 1):
                if (r, c) != (mr.min_row, mr.min_col):
                    covered.add((r, c))

    def _get_fill(cell):
        try:
            fg = cell.fill.fgColor
            if fg is not None and fg.type == 'rgb' and fg.rgb:
                rgb = str(fg.rgb)
                if rgb and rgb != '00000000' and rgb.upper() != 'FFFFFFFF':
                    return '#' + rgb[-6:]
        except Exception:
            pass
        return '#FFFFFF'

    def _get_font_color(cell):
        try:
            fc = cell.font.color
            if fc is not None and fc.type == 'rgb' and fc.rgb:
                return '#' + str(fc.rgb)[-6:]
        except Exception:
            pass
        return '#000000'

    def _get_bold(cell):
        try:
            return bool(cell.font.bold)
        except Exception:
            return False

    def _get_align(_cell):
        # All cells render center-aligned — matches the user-requested layout.
        return 'center'

    def _load_font(bold):
        for path in (
            'C:/Windows/Fonts/calibrib.ttf' if bold else 'C:/Windows/Fonts/calibri.ttf',
            'C:/Windows/Fonts/arialbd.ttf'  if bold else 'C:/Windows/Fonts/arial.ttf',
        ):
            try:
                return ImageFont.truetype(path, font_size)
            except Exception:
                continue
        return ImageFont.load_default()

    font_r = _load_font(False)
    font_b = _load_font(True)
    pad_x = int(font_size * 0.7)
    pad_y = int(font_size * 0.5)
    line_h = font_size + 4

    _dummy = ImageDraw.Draw(Image.new('RGB', (1, 1)))
    def _text_w(text, fnt):
        bb = _dummy.textbbox((0, 0), text, font=fnt)
        return bb[2] - bb[0]

    # Extract and wrap cell content
    cell_info = {}
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            if (r, c) in covered:
                continue
            cell = ws.cell(row=r, column=c)
            s = '' if cell.value is None else str(cell.value)
            if r == 1:                         # title row — no wrapping
                lines = s.split('\n') if s else ['']
            elif r == 2:                       # header row
                raw = s.split('\n') if '\n' in s else [s]
                lines = []
                for ln in raw:
                    lines.extend(textwrap.wrap(ln, wrap_header_chars) or [''])
            else:                              # data rows
                raw = s.split('\n') if '\n' in s else [s]
                lines = []
                for ln in raw:
                    lines.extend(textwrap.wrap(ln, wrap_cell_chars) or [''])
            cell_info[(r, c)] = {
                'lines': lines,
                'fill':  _get_fill(cell),
                'fc':    _get_font_color(cell),
                'bold':  _get_bold(cell),
                'align': _get_align(cell),
                'span':  merged_span.get((r, c), (1, 1)),
            }

    # Column widths — from single-column cells
    col_w = [0] * (max_col + 2)
    for (r, c), info in cell_info.items():
        rs, cs = info['span']
        if cs != 1:
            continue
        fnt = font_b if info['bold'] else font_r
        w_px = max((_text_w(ln, fnt) for ln in info['lines']), default=0) + 2 * pad_x
        col_w[c] = max(col_w[c], w_px)

    # Expand widths for multi-column merged cells that need more room
    for (r, c), info in cell_info.items():
        rs, cs = info['span']
        if cs == 1:
            continue
        fnt = font_b if info['bold'] else font_r
        w_needed = max((_text_w(ln, fnt) for ln in info['lines']), default=0) + 2 * pad_x
        total = sum(col_w[cc] for cc in range(c, c + cs))
        if total < w_needed:
            extra = (w_needed - total + cs - 1) // cs
            for cc in range(c, c + cs):
                col_w[cc] += extra
    for c in range(1, max_col + 1):
        col_w[c] = max(col_w[c], 50)

    # Row heights — from single-row cells, then expand for multi-row merged cells
    row_h = [0] * (max_row + 2)
    for (r, c), info in cell_info.items():
        rs, cs = info['span']
        if rs != 1:
            continue
        h_px = len(info['lines']) * line_h + 2 * pad_y
        row_h[r] = max(row_h[r], h_px)
    for (r, c), info in cell_info.items():
        rs, cs = info['span']
        if rs == 1:
            continue
        h_px = len(info['lines']) * line_h + 2 * pad_y
        total = sum(row_h[rr] for rr in range(r, r + rs))
        if total < h_px:
            extra = (h_px - total + rs - 1) // rs
            for rr in range(r, r + rs):
                row_h[rr] += extra
    for r in range(1, max_row + 1):
        row_h[r] = max(row_h[r], line_h + 2 * pad_y)

    # Absolute positions
    x_at = [0] * (max_col + 2)
    for c in range(1, max_col + 1):
        x_at[c + 1] = x_at[c] + col_w[c]
    y_at = [0] * (max_row + 2)
    for r in range(1, max_row + 1):
        y_at[r + 1] = y_at[r] + row_h[r]
    img_w, img_h = x_at[max_col + 1], y_at[max_row + 1]
    if img_w <= 0 or img_h <= 0:
        return

    def _hex2rgb(h):
        h = h.lstrip('#')
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))

    img = Image.new('RGB', (img_w, img_h), 'white')
    draw = ImageDraw.Draw(img)
    BORDER = (180, 180, 180)

    for (r, c), info in cell_info.items():
        rs, cs = info['span']
        x0, y0 = x_at[c], y_at[r]
        w = sum(col_w[cc] for cc in range(c, c + cs))
        h = sum(row_h[rr] for rr in range(r, r + rs))
        draw.rectangle([x0, y0, x0 + w - 1, y0 + h - 1],
                       fill=_hex2rgb(info['fill']), outline=BORDER)

        lines = info['lines']
        if not lines or lines == ['']:
            continue
        fnt = font_b if info['bold'] else font_r
        fc = _hex2rgb(info['fc'])
        block_h = len(lines) * line_h
        y_cur = y0 + max(pad_y, (h - block_h) // 2)
        for ln in lines:
            tw_px = _text_w(ln, fnt)
            if info['align'] == 'center':
                tx = x0 + (w - tw_px) // 2
            elif info['align'] == 'right':
                tx = x0 + w - pad_x - tw_px
            else:
                tx = x0 + pad_x
            draw.text((tx, y_cur), ln, font=fnt, fill=fc)
            y_cur += line_h

    img.save(out_path)


def export_ipd_assigned_png(ws, out_path):
    """Render the 'IPD Assigned' sheet to PNG using the exact logic from
    generate_analytics.py — merged first two cols for dept/total rows, fonts
    sized for screenshot sharing, every cell centered.
    """
    # Read cell values + fill colours
    sheet_data  = []
    cell_colors = []
    for ws_row in ws.iter_rows():
        values, colors = [], []
        for cell in ws_row:
            values.append(str(cell.value) if cell.value is not None else "")
            fill_rgb = None
            try:
                fg = cell.fill.fgColor
                if fg.type == "rgb" and fg.rgb not in ("00000000", "FFFFFFFF", "FF000000"):
                    fill_rgb = "#" + fg.rgb[2:]
            except Exception:
                pass
            colors.append(fill_rgb or "#FFFFFF")
        sheet_data.append(values)
        cell_colors.append(colors)

    if len(sheet_data) < 2:
        return

    col_headers = sheet_data[1]   # row 2 is the column header (row 1 is the title)
    data_rows   = sheet_data[2:]
    color_rows  = cell_colors[2:]
    n_rows = len(data_rows)
    n_cols = len(col_headers)

    FONT_SIZE = 26
    PAD_X     = int(FONT_SIZE * 0.8)
    PAD_Y     = int(FONT_SIZE * 0.5)

    def load_font(bold=False):
        for path in (
            "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
            "C:/Windows/Fonts/arialbd.ttf"  if bold else "C:/Windows/Fonts/arial.ttf",
        ):
            try:
                return ImageFont.truetype(path, FONT_SIZE)
            except Exception:
                continue
        return ImageFont.load_default()

    font      = load_font(bold=False)
    font_bold = load_font(bold=True)

    def text_wh(text, fnt):
        dummy = ImageDraw.Draw(Image.new("RGB", (1, 1)))
        bb = dummy.textbbox((0, 0), text, font=fnt)
        return bb[2] - bb[0], bb[3] - bb[1]

    def multiline_w(text, fnt):
        return max(text_wh(line, fnt)[0] for line in text.split('\n'))

    def hex2rgb(h):
        h = h.lstrip('#')
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))

    WRAP_COLS  = set(range(n_cols - 3, n_cols))
    WRAP_WIDTH = 10
    wrapped_headers = []
    for c, h in enumerate(col_headers):
        if c in WRAP_COLS:
            wrapped_headers.append('\n'.join(textwrap.wrap(str(h), WRAP_WIDTH)))
        else:
            wrapped_headers.append(str(h))

    MERGE_FIRST_N = 2
    col_w = []
    for c in range(n_cols):
        w = multiline_w(wrapped_headers[c], font_bold)
        for r_idx, row in enumerate(data_rows):
            is_merged_row = color_rows[r_idx][0] in ("#FFF2CC", "#D6E4F0")
            if is_merged_row and c < MERGE_FIRST_N:
                continue
            is_bold = is_merged_row
            w = max(w, text_wh(str(row[c]), font_bold if is_bold else font)[0])
        col_w.append(w + 2 * PAD_X)

    line_h      = text_wh("Ag", font_bold)[1]
    hdr_lines   = max(wh.count('\n') + 1 for wh in wrapped_headers)
    TITLE_H     = line_h + 2 * PAD_Y + 8
    HDR_H       = hdr_lines * line_h + 2 * PAD_Y
    DATA_ROW_H  = line_h + 2 * PAD_Y

    img_w = sum(col_w)
    img_h = TITLE_H + HDR_H + n_rows * DATA_ROW_H

    img  = Image.new("RGB", (img_w, img_h), "white")
    draw = ImageDraw.Draw(img)
    BORDER = (180, 180, 180)

    def draw_cell(x, y, w, h, bg_hex, text, fnt, fg=(0, 0, 0)):
        bg = hex2rgb(bg_hex)
        draw.rectangle([x, y, x + w - 1, y + h - 1], fill=bg, outline=BORDER)
        lines = text.split('\n')
        total_th = len(lines) * line_h
        y_cur = y + (h - total_th) // 2
        for line in lines:
            tw, _ = text_wh(line, fnt)
            draw.text((x + (w - tw) // 2, y_cur), line, font=fnt, fill=fg)
            y_cur += line_h

    # Title row
    title_text = sheet_data[0][0] if sheet_data and sheet_data[0] else "PA-wise Pending Opportunities Count"
    draw_cell(0, 0, img_w, TITLE_H, "#1F3864", title_text, font_bold, fg=(255, 255, 255))

    # Column header row
    x = 0
    for c, hdr in enumerate(wrapped_headers):
        draw_cell(x, TITLE_H, col_w[c], HDR_H, "#4472C4", hdr, font_bold, fg=(255, 255, 255))
        x += col_w[c]

    # Data rows
    for r_idx, (row_vals, row_colors) in enumerate(zip(data_rows, color_rows)):
        y        = TITLE_H + HDR_H + r_idx * DATA_ROW_H
        bg0      = row_colors[0]
        is_dept  = bg0 == "#FFF2CC"
        is_grand = bg0 == "#D6E4F0"
        is_bold  = is_dept or is_grand
        fnt      = font_bold if is_bold else font
        x        = 0

        if is_dept or is_grand:
            merged_w = sum(col_w[:MERGE_FIRST_N])
            draw_cell(x, y, merged_w, DATA_ROW_H, bg0, row_vals[0], fnt)
            x += merged_w
            for c in range(MERGE_FIRST_N, n_cols):
                draw_cell(x, y, col_w[c], DATA_ROW_H, row_colors[c], row_vals[c], fnt)
                x += col_w[c]
        else:
            for c, val in enumerate(row_vals):
                draw_cell(x, y, col_w[c], DATA_ROW_H, row_colors[c], val, fnt)
                x += col_w[c]

    img.save(out_path)


def normalize_dept(dept):
    """Collapse department variants to a canonical short form.
    Examples:
      'UROLOGY & RENAL TRANSPLANT & ROBOTIC SURGERY' -> 'UROLOGY'
      'DEPARTMENT OF ENT - HEAD & NECK SURGERY'      -> 'ENT'
      'ENT & SURGICAL ONCOLOGY'                      -> 'ENT'
      'ORTHOPEADICS, JOINT CENTER'                   -> 'ORTHOPAEDICS'
    """
    if dept is None:
        return 'Unknown'
    d = str(dept).strip().upper()
    if not d:
        return 'Unknown'
    # Strip common prefix
    d = re.sub(r'^DEPARTMENT\s+OF\s+', '', d)
    # Take only the part before " & ", " - ", or ","
    d = re.split(r'\s*&\s*|\s+-\s+|,', d)[0].strip()
    # Common typo / spelling fixes
    fixes = {
        'ORTHOPEADICS': 'ORTHOPAEDICS',
    }
    return fixes.get(d, d) or 'Unknown'


def get_date_input():
    while True:
        try:
            start_str = input("Enter START date (DD-MM-YYYY): ").strip()
            start_date = datetime.strptime(start_str, "%d-%m-%Y").date()

            end_str = input("Enter END date   (DD-MM-YYYY): ").strip()
            end_date = datetime.strptime(end_str, "%d-%m-%Y").date()

            if start_date > end_date:
                print("Start date cannot be after end date. Try again.\n")
                continue

            print(f"\nFetching data from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}\n")
            return start_date, end_date
        except ValueError:
            print("Invalid date format. Use DD-MM-YYYY.\n")


def fetch_ni_data(start_date, end_date):
    """One row per UNIQUE NI patient (workflow_type='ipd' scope only).

    For each patient, pick a single attributed task:
      Priority-1: any of their NI calls had an `ip_admission` task → use that.
      Priority-2 (fallback): no ip_admission anywhere → use a `procedure` task.

    The chosen call is the most recent NI call carrying the priority task.
    """
    sql = """
    WITH ni_tasks AS (
        SELECT
            ch.id              AS call_id,
            ch.patient_id,
            ch.created_by_id   AS agent_id,
            ch.remarks,
            ch.created_at,
            va.action_type,
            va.title           AS task_title
        FROM public.call_history ch
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
        ) sa ON ch.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.call_reason IN ('not_interested', 'notinterested')
          AND ch.created_by_id != ALL(%s)
          AND va.workflow_type = 'ipd'
          AND va.action_type IN ('ip_admission', 'procedure')
    ),
    chosen AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            call_id,
            agent_id,
            remarks,
            created_at,
            action_type        AS task_type,
            task_title
        FROM ni_tasks
        ORDER BY
            patient_id,
            CASE action_type WHEN 'ip_admission' THEN 0 ELSE 1 END,
            created_at DESC
    )
    SELECT
        c.patient_id,
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        COALESCE(c.remarks, '')                                              AS remarks,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        (c.created_at AT TIME ZONE 'Asia/Kolkata')                           AS call_time_ist,
        c.task_type,
        c.task_title
    FROM chosen c
    LEFT JOIN public.patients p ON p.id = c.patient_id
    LEFT JOIN public.users    u ON u.id = c.agent_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))                  AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g'))     AS department
        FROM public.patient_visits
        WHERE patient_id = c.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    ORDER BY department, doctor_name, agent_name, patient_name;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, EXCLUDED_IDS))
    return df


def _date_range_label(start_date, end_date):
    if start_date == end_date:
        return start_date.strftime('%d %b %Y')
    return f"{start_date.strftime('%d %b')} - {end_date.strftime('%d %b %Y')}"


def build_report_sheet(wb, df, start_date, end_date):
    ws = wb.active
    ws.title = "Not Interested Patients"

    headers = ['Client UHID', 'Patient Name', 'PA Name', 'Remarks']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"Not Interested Patients  "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Header row
    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 28

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1, value="No 'Not Interested' patients found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
    else:
        # One row per unique patient — pick the first call's remarks/agent for the patient
        df_sorted = df.sort_values(['agent_name', 'patient_name', 'call_time_ist'])
        seen_patients = set()
        rows_to_emit = []
        for _, r in df_sorted.iterrows():
            pid = r['patient_id']
            if pid in seen_patients:
                continue
            seen_patients.add(pid)
            rows_to_emit.append(r)

        row = 3
        row_toggle = False
        for r in rows_to_emit:
            row_bg = COLORS['row_alt'] if row_toggle else COLORS['white']
            row_toggle = not row_toggle

            ws.cell(row=row, column=1, value=str(r['client_uhid']) if r['client_uhid'] else '')
            ws.cell(row=row, column=2, value=str(r['patient_name']) if r['patient_name'] else '')
            ws.cell(row=row, column=3, value=str(r['agent_name']) if r['agent_name'] else '')
            ws.cell(row=row, column=4, value=str(r['remarks']) if r['remarks'] else '')
            for ci in range(1, n_cols + 1):
                style(ws.cell(row=row, column=ci), bg=row_bg, ah='center')
            row += 1

        # Grand total
        total = len(rows_to_emit)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        ws.cell(row=row, column=1, value=f"TOTAL NOT INTERESTED PATIENTS: {total}")
        style(ws.cell(row=row, column=1),
              bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
        ws.row_dimensions[row].height = 24

    widths = [18, 28, 22, 55]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# IP-Admission Engagement Analytics (workflow_type='ipd', action_type='ip_admission')
# ---------------------------------------------------------------------------

def fetch_agent_engagement(start_date, end_date):
    """Per-agent engagement data — covers EVERY call_history patient in
    the date range (no patients.workflow_type filter).

    Scope (Outreach / Connected): all distinct patients in call_history
      on the user's date range.

    Priority status (for Visited / Booking / Follow Up / Not Interested):
      Resolved per patient by mapping their call's meta_data->selected_actions
      → visits_actions:
      P1 — selected task with action_type='ip_admission' AND workflow_type='ipd'
           → use that task's workflow_status
      P2 — selected task with action_type='procedure'    AND workflow_type='ipd'
           → use that task's workflow_status (only when patient has no ip_admission)
      P3 (fallback) — patients.workflow_status (any workflow_type)
    """
    sql = """
    WITH calls AS (
        SELECT
            ch.id                                                                AS call_id,
            ch.patient_id,
            ch.created_by_id                                                     AS agent_id,
            TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
            LOWER(COALESCE(u.email, ''))                                         AS agent_email,
            ch.call_status,
            ch.call_reason,
            ch.meta_data
        FROM public.call_history ch
        LEFT JOIN public.users u ON u.id = ch.created_by_id
        WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
          AND ch.created_by_id != ALL(%s)
    ),
    scope_patients AS (
        SELECT DISTINCT patient_id FROM calls
    ),
    -- Priority chain. Tasks come from meta_data->selected_actions → visits_actions.
    -- Lower pri wins. P1/P2 require workflow_type='ipd'. P3 = ultimate fallback.
    --   P1: selected ip_admission task (ipd) workflow_status
    --   P2: selected procedure    task (ipd) workflow_status
    --   P3: patients.workflow_status (no workflow_type restriction)
    priority_candidates AS (
        SELECT
            c.patient_id,
            1 AS pri,
            va.workflow_status AS status_val,
            va.created_at      AS ts
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS action_id
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE va.action_type   = 'ip_admission'
          AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT
            c.patient_id,
            2 AS pri,
            va.workflow_status,
            va.created_at
        FROM calls c
        JOIN LATERAL (
            SELECT jsonb_array_elements_text(c.meta_data->'selected_actions') AS action_id
        ) sa ON c.meta_data ? 'selected_actions'
        JOIN public.visits_actions va ON va.id::text = sa.action_id
        WHERE va.action_type   = 'procedure'
          AND va.workflow_type = 'ipd'

        UNION ALL

        SELECT
            p.id              AS patient_id,
            3                 AS pri,
            p.workflow_status AS status_val,
            NULL::timestamptz AS ts
        FROM public.patients p
        WHERE p.id IN (SELECT patient_id FROM scope_patients)
    ),
    priority_status AS (
        SELECT DISTINCT ON (patient_id)
            patient_id,
            status_val AS priority_status,
            pri        AS priority_level
        FROM priority_candidates
        WHERE status_val IS NOT NULL AND TRIM(status_val) <> ''
        ORDER BY patient_id, pri, ts DESC NULLS LAST
    )
    SELECT
        c.call_id,
        c.patient_id,
        c.agent_id,
        c.agent_name,
        c.agent_email,
        c.call_status,
        c.call_reason,
        ps.priority_status,
        ps.priority_level,
        COALESCE(NULLIF(TRIM(pv.department), ''), 'Unknown')  AS department,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), '')        AS doctor_name
    FROM calls c
    LEFT JOIN priority_status ps ON ps.patient_id = c.patient_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')),  '\\s+', ' ', 'g')) AS department,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(doctor_name, '')), '\\s+', ' ', 'g')) AS doctor_name
        FROM public.patient_visits
        WHERE patient_id = c.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, EXCLUDED_IDS))
    if not df.empty:
        df['department'] = df['department'].map(normalize_dept)
    return df


# Backwards-compat alias
fetch_ip_admission_engagement = fetch_agent_engagement


def fetch_pending_data():
    """Pending visits_actions tasks — restricted to ip_admission tasks
    on the IPD workflow. Used to compute per-agent overdue task count."""
    sql = """
    SELECT
        va.patient_id,
        va.action_type,
        va.agent_id,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        LOWER(COALESCE(u.email, ''))                                         AS agent_email,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown') AS department,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), '')        AS doctor_name,
        va.workflow_status,
        va.workflow_secondary_status,
        va.follow_up_date,
        va.created_at
    FROM public.visits_actions va
    LEFT JOIN public.patient_visits pv ON pv.id = va.visit_id
    LEFT JOIN public.users u ON u.id = va.agent_id
    WHERE va.workflow_type = 'ipd'
      AND va.action_type   = 'ip_admission'
      AND va.agent_id != ALL(%s)
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(EXCLUDED_IDS,))
    return df


def calculate_pending_count(pending_df, end_date):
    """Mirrors continental.py logic — distinct overdue patients."""
    if pending_df.empty:
        return 0
    ap = pending_df.copy()
    ap['created_at']     = pd.to_datetime(ap['created_at'], utc=True, errors='coerce')
    ap['follow_up_date'] = pd.to_datetime(ap['follow_up_date'], errors='coerce')

    cutoff_new_new  = (pd.Timestamp(end_date) - pd.Timedelta(days=1)).tz_localize('UTC')
    cutoff_followup =  pd.Timestamp(end_date) - pd.Timedelta(days=1)

    pending_filtered = ap[
        (
            (ap['workflow_status'] == 'new') &
            (ap['workflow_secondary_status'] == 'new') &
            (ap['created_at'].notna()) &
            (ap['created_at'] < cutoff_new_new)
        ) |
        (
            (ap['workflow_status'].isin([
                'follow_up', 'booking', 'insurance_loan_pending',
                'waiting_for_doctor_reports', 'second_opinion', 'cost_help'
            ])) &
            (ap['follow_up_date'].notna()) &
            (ap['follow_up_date'].dt.date <= cutoff_followup.date())
        ) |
        (
            (ap['workflow_status'] == 'new') &
            (ap['workflow_secondary_status'] == 'couldnt_reach_patient') &
            (ap['follow_up_date'].notna()) &
            (ap['follow_up_date'].dt.date <= cutoff_followup.date())
        )
    ]
    return int(pending_filtered['patient_id'].nunique())


def _pct_int(num, denom):
    if not denom:
        return 0
    return int(((num / denom) * 100) + 0.5)


def _compute_metrics(sub):
    """Distinct-patient metrics — covers every call_history patient in scope.

    - Outreach        = COUNT(DISTINCT patient_id)
    - Connected       = COUNT(DISTINCT patient_id) WHERE call_status='connected'
    - Not Connected   = Outreach - Connected
    - Visited / Booking / Follow Up / Not Interested = of CONNECTED patients,
      bucket by their priority task workflow_status (ip_admission > procedure;
      patients table fallback).
    - Care Impact Rate = (Visited + Booking) / Connected, integer percentage.
    """
    empty = dict(outreach=0, connected=0, connected_pct=0,
                 not_connected=0, not_connected_pct=0,
                 visited=0, booking=0, follow_up=0, not_interested=0,
                 care_impact_rate=0, pending=0)
    if sub.empty:
        return empty

    outreach  = int(sub['patient_id'].nunique())
    conn_mask = sub['call_status'] == 'connected'
    connected = int(sub[conn_mask]['patient_id'].nunique())
    not_conn  = max(0, outreach - connected)

    # Distinct connected patients (one row per patient). Patients with NULL
    # priority_status are kept so they can be folded into Follow Up below.
    conn_pts = (sub[conn_mask][['patient_id', 'priority_status']]
                .drop_duplicates(subset=['patient_id']))

    visited = int((conn_pts['priority_status'] == 'visited').sum())
    booking = int((conn_pts['priority_status'] == 'booking').sum())
    not_int = int((conn_pts['priority_status'] == 'not_interested').sum())
    # Follow Up absorbs everything that isn't Visited / Booking / Not Interested,
    # so Visited + Bookings + Follow Up + Not Interested == Connected (no leakage
    # of in-progress statuses like 'new', 'cost_help', 'on_medications', etc.).
    follow_up = max(0, connected - visited - booking - not_int)

    return dict(
        outreach=outreach,
        connected=connected,
        connected_pct=_pct_int(connected, outreach),
        not_connected=not_conn,
        not_connected_pct=_pct_int(not_conn, outreach),
        visited=visited,
        booking=booking,
        follow_up=follow_up,
        not_interested=not_int,
        care_impact_rate=_pct_int(visited + booking, connected),
        pending=0,  # filled in by sheet builder via pending lookup
    )


def build_ip_admission_analytics_sheet(wb, df, start_date, end_date, pending_df=None, pa_doctor_map=None):
    """Patient Engagement Performance — continental.py format with Department.

    Layout (Department band → per-agent rows under it):
      Department | Agent | Unique Outreach | Connected (n%) | Not Connected (n%)
                 | Visited | Bookings | Care Impact Rate | Follow Up | Not Interested
                 | Total Pending

    Each metric column has its own background color (per continental.py).
    Agents with pending tasks but no calls today are also included.
    """
    ws = wb.create_sheet("Agent Engagement Analytics")

    # (header_label, value_resolver, bg_color, font_color, bold)
    METRIC_COLS = [
        ('Unique Patient\nOutreach',
         lambda m: m['outreach'],
         None, COLORS['black'], True),
        ('Total Patient Educated\n(Connected)',
         lambda m: f"{m['connected']} ({m['connected_pct']}%)",
         COLORS['light_blue'], COLORS['black'], True),
        ('Not Connected',
         lambda m: f"{m['not_connected']} ({m['not_connected_pct']}%)",
         COLORS['peach'], COLORS['black'], True),
        ('Visited',
         lambda m: m['visited'],
         COLORS['light_green'], COLORS['black'], True),
        ('Bookings',
         lambda m: m['booking'],
         COLORS['light_green'], COLORS['black'], True),
        ('Care Impact\nRate',
         lambda m: f"{m['care_impact_rate']}%",
         COLORS['green'], COLORS['white'], True),
        ('Follow Up',
         lambda m: m['follow_up'],
         COLORS['light_blue'], COLORS['black'], False),
        ('Not Interested',
         lambda m: m['not_interested'],
         COLORS['red'], COLORS['white'], True),
        ('Total\nPending',
         lambda m: m['pending'],
         COLORS['orange'], COLORS['black'], True),
    ]
    n_metric = len(METRIC_COLS)
    n_cols = 2 + n_metric  # Department + Agent + metrics
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"Patient Engagement Performance "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Header row
    for ci, h in enumerate(['Doctor Name', 'PA Name'], 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    for mi, (header, *_rest) in enumerate(METRIC_COLS):
        style(ws.cell(row=2, column=3 + mi, value=header),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 38

    widths = [28, 22, 16, 18, 16, 12, 12, 14, 12, 16, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Pending lookup tables ----------------------------------------------------
    # Build per-(dept, agent), per-dept, per-agent, and grand-total pending counts.
    pending_by_dept_agent = {}
    pending_by_dept       = {}
    pending_by_agent      = {}
    pending_agent_meta    = {}  # agent_id -> agent_name (for pending-only rows)
    pending_agent_dept    = {}  # agent_id -> dept (most-frequent dept)
    pending_agent_email   = {}  # agent_id -> email (lowercase)
    pending_agent_doctor  = {}  # agent_id -> most-frequent doctor_name

    if pending_df is not None and not pending_df.empty:
        pdf = pending_df.copy()
        pdf['department'] = pdf['department'].map(normalize_dept)
        for dept, sub in pdf.groupby('department', sort=False):
            pending_by_dept[dept] = calculate_pending_count(sub, end_date)
        for agent_id, sub in pdf.groupby('agent_id', sort=False):
            pending_by_agent[agent_id] = calculate_pending_count(sub, end_date)
            pending_agent_meta[agent_id] = sub.iloc[0].get('agent_name') or 'Unknown'
            em = sub.iloc[0].get('agent_email') if 'agent_email' in sub.columns else ''
            pending_agent_email[agent_id] = str(em or '').strip().lower()
            # Pick the dept with most pending tasks for this agent
            top_dept = sub['department'].value_counts().idxmax()
            pending_agent_dept[agent_id] = top_dept
            # Pick the most-frequent doctor for this agent (raw-data fallback)
            if 'doctor_name' in sub.columns:
                docs = sub['doctor_name'].dropna().astype(str).str.strip()
                docs = docs[docs != '']
                pending_agent_doctor[agent_id] = docs.value_counts().idxmax() if not docs.empty else ''
        for (dept, agent_id), sub in pdf.groupby(['department', 'agent_id'], sort=False):
            pending_by_dept_agent[(dept, agent_id)] = calculate_pending_count(sub, end_date)

    if df.empty and not pending_by_dept_agent:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1,
                      value="No engagement or pending data found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
        return

    def write_data_row(row, dept_val, agent_val, metrics, total_row=False, dept_band=False):
        # Department + Agent label cells
        if total_row:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            style(ws.cell(row=row, column=1, value=dept_val),
                  bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
        elif dept_band:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            style(ws.cell(row=row, column=1, value=f"DEPARTMENT: {dept_val}"),
                  bg=COLORS['dept_band'], fc=COLORS['white'], bold=True, ah='center', size=12)
        else:
            style(ws.cell(row=row, column=1, value=dept_val or ''),
                  bg=COLORS['light_blue_2'], bold=True, ah='center')
            style(ws.cell(row=row, column=2, value=agent_val),
                  bg=COLORS['light_blue_2'], bold=True, ah='center')

        # Metric cells with per-column color (override to total color if total_row)
        for mi, (_h, resolver, bg, fc, bold) in enumerate(METRIC_COLS):
            col = 3 + mi
            val = resolver(metrics)
            if total_row or dept_band:
                cell_bg = COLORS['dark_green'] if total_row else COLORS['dept_band']
                cell_fc = COLORS['white']
                cell_bold = True
            else:
                cell_bg, cell_fc, cell_bold = bg, fc, bold
            style(ws.cell(row=row, column=col, value=val),
                  bg=cell_bg, fc=cell_fc, bold=cell_bold, ah='center')

    # Build (dept, agent_name) -> (metrics, pending, agent_id?) map.
    # First pass: agents that called today (have engagement data).
    dept_agent_metrics = {}     # {(dept, agent_name): metrics}
    dept_agent_pending = {}     # {(dept, agent_name): pending_count}
    dept_agent_doctor  = {}     # {(dept, agent_name): mapped doctor name}
    seen_agent_ids = set()
    pa_doctor_map = pa_doctor_map or {}

    def _doctor_for(sub_df):
        # Priority 1 — PA doctor mapping (file-driven, authoritative when present).
        if pa_doctor_map:
            for em in sub_df.get('agent_email', pd.Series(dtype=str)).dropna().unique():
                doc = pa_doctor_map.get(str(em).strip().lower())
                if doc:
                    return doc
        # Priority 2 — fall back to the most-common doctor_name from the raw
        # engagement data for this PA (so unmapped PAs still show a doctor).
        if 'doctor_name' in sub_df.columns:
            docs = sub_df['doctor_name'].dropna().astype(str).str.strip()
            docs = docs[docs != '']
            if not docs.empty:
                return docs.value_counts().idxmax()
        return ''

    if not df.empty:
        for (dept, agent_name), sub in df.groupby(['department', 'agent_name'], sort=False):
            metrics = _compute_metrics(sub)
            agent_ids_in_group = sub['agent_id'].unique().tolist()
            seen_agent_ids.update(agent_ids_in_group)
            # Pending for this dept-agent combo: sum across this agent's IDs
            pending = sum(
                pending_by_dept_agent.get((dept, aid), 0)
                for aid in agent_ids_in_group
            )
            metrics['pending'] = pending
            key = (dept, agent_name or 'Unknown')
            dept_agent_metrics[key] = metrics
            dept_agent_pending[key] = pending
            dept_agent_doctor[key]  = _doctor_for(sub)

    # Add pending-only agents (have pending but no calls in date range)
    for agent_id, pending_cnt in pending_by_agent.items():
        if agent_id in seen_agent_ids or pending_cnt == 0:
            continue
        dept = pending_agent_dept.get(agent_id, 'Unknown')
        agent_name = pending_agent_meta.get(agent_id, str(agent_id))
        empty_m = _compute_metrics(df.iloc[0:0])  # empty
        empty_m['pending'] = pending_cnt
        key = (dept, agent_name)
        dept_agent_metrics[key] = empty_m
        # Doctor for pending-only agents: PA mapping first, then most-common
        # doctor_name from this agent's pending tasks (raw-data fallback).
        email = pending_agent_email.get(agent_id, '') if pending_agent_email else ''
        mapped = pa_doctor_map.get(email, '') if pa_doctor_map else ''
        dept_agent_doctor[key] = mapped or pending_agent_doctor.get(agent_id, '')

    # Per-dept totals — recompute with pending included
    dept_metrics = {}
    for dept in {d for (d, _a) in dept_agent_metrics}:
        if df.empty:
            base = _compute_metrics(df.iloc[0:0])
        else:
            dept_df = df[df['department'] == dept]
            base = _compute_metrics(dept_df)
        base['pending'] = pending_by_dept.get(dept, 0)
        dept_metrics[dept] = base

    # Sort departments by outreach DESC (then by pending DESC as tiebreaker for pending-only depts)
    sorted_depts = sorted(
        dept_metrics.items(),
        key=lambda x: (x[1]['outreach'], x[1]['pending']),
        reverse=True,
    )

    # Split agents: active (outreach > 0) vs zero-outreach
    active_metrics   = {k: v for k, v in dept_agent_metrics.items() if v['outreach'] > 0}
    inactive_metrics = {k: v for k, v in dept_agent_metrics.items() if v['outreach'] == 0}

    # Recalculate dept totals for active agents only
    active_depts = {d for (d, _) in active_metrics}
    active_sorted_depts = sorted(
        [(dept, dm) for dept, dm in sorted_depts if dept in active_depts],
        key=lambda x: (x[1]['outreach'], x[1]['pending']),
        reverse=True,
    )

    row = 3
    for dept, dm in active_sorted_depts:
        # Recalculate dept band metrics from active agents only
        active_dept_agents = [(a, m) for (d, a), m in active_metrics.items() if d == dept]
        if not active_dept_agents:
            continue
        if not df.empty:
            dept_df = df[df['department'] == dept]
            active_agent_names = {a for (a, _) in active_dept_agents}
            dept_df = dept_df[dept_df['agent_name'].isin(active_agent_names)]
            active_dm = _compute_metrics(dept_df)
        else:
            active_dm = _compute_metrics(df.iloc[0:0])
        active_dm['pending'] = sum(m['pending'] for (_, m) in active_dept_agents)

        write_data_row(row, dept, '', active_dm, dept_band=True)
        ws.row_dimensions[row].height = 22
        row += 1

        active_dept_agents.sort(key=lambda x: (x[1]['outreach'], x[1]['pending']), reverse=True)
        for agent, m in active_dept_agents:
            doctor = dept_agent_doctor.get((dept, agent), '') or ''
            write_data_row(row, doctor, agent, m)
            row += 1

    # Grand TOTAL (active only)
    if not df.empty and active_metrics:
        active_agent_names_all = {a for (_, a) in active_metrics}
        active_df = df[df['agent_name'].isin(active_agent_names_all)]
        grand = _compute_metrics(active_df)
    else:
        grand = _compute_metrics(df.iloc[0:0])
    grand['pending'] = sum(m['pending'] for m in active_metrics.values())
    write_data_row(row, 'TOTAL', '', grand, total_row=True)
    ws.row_dimensions[row].height = 24

    ws.freeze_panes = 'A3'

    # ── Second sheet: PAs with 0 outreach ──────────────────────────────────────
    if inactive_metrics:
        ws2 = wb.create_sheet("PA - No Outreach")
        last_col2 = get_column_letter(n_cols)

        ws2.merge_cells(f'A1:{last_col2}1')
        ws2['A1'] = (f"PA - No Outreach  ({_date_range_label(start_date, end_date)})")
        style(ws2['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
        ws2.row_dimensions[1].height = 32

        for ci, h in enumerate(['Doctor Name', 'PA Name'], 1):
            style(ws2.cell(row=2, column=ci, value=h),
                  bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
        for mi, (header, *_rest) in enumerate(METRIC_COLS):
            style(ws2.cell(row=2, column=3 + mi, value=header),
                  bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
        ws2.row_dimensions[2].height = 38

        for i, w in enumerate(widths, 1):
            ws2.column_dimensions[get_column_letter(i)].width = w

        def write_data_row2(row, dept_val, agent_val, metrics, total_row=False, dept_band=False):
            if total_row:
                ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
                style(ws2.cell(row=row, column=1, value=dept_val),
                      bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
            elif dept_band:
                ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
                style(ws2.cell(row=row, column=1, value=f"DEPARTMENT: {dept_val}"),
                      bg=COLORS['dept_band'], fc=COLORS['white'], bold=True, ah='center', size=12)
            else:
                style(ws2.cell(row=row, column=1, value=dept_val or ''),
                      bg=COLORS['light_blue_2'], bold=True, ah='center')
                style(ws2.cell(row=row, column=2, value=agent_val),
                      bg=COLORS['light_blue_2'], bold=True, ah='center')
            for mi, (_h, resolver, bg, fc, bold) in enumerate(METRIC_COLS):
                col = 3 + mi
                val = resolver(metrics)
                if total_row or dept_band:
                    cell_bg = COLORS['dark_green'] if total_row else COLORS['dept_band']
                    cell_fc = COLORS['white']
                    cell_bold = True
                else:
                    cell_bg, cell_fc, cell_bold = bg, fc, bold
                style(ws2.cell(row=row, column=col, value=val),
                      bg=cell_bg, fc=cell_fc, bold=cell_bold, ah='center')

        inactive_depts = sorted({d for (d, _) in inactive_metrics})
        row2 = 3
        inactive_grand_pending = 0
        for dept in inactive_depts:
            dept_agents = [(a, m) for (d, a), m in inactive_metrics.items() if d == dept]
            dept_agents.sort(key=lambda x: x[1]['pending'], reverse=True)

            # Dept band metrics: aggregate pending from all inactive agents in this dept
            dept_dm = _compute_metrics(df.iloc[0:0])
            dept_dm['pending'] = sum(m['pending'] for (_, m) in dept_agents)

            write_data_row2(row2, dept, '', dept_dm, dept_band=True)
            ws2.row_dimensions[row2].height = 22
            row2 += 1
            for agent, m in dept_agents:
                doctor = dept_agent_doctor.get((dept, agent), '') or ''
                write_data_row2(row2, doctor, agent, m)
                row2 += 1
                inactive_grand_pending += m['pending']

        # Grand TOTAL row
        grand2 = _compute_metrics(df.iloc[0:0])
        grand2['pending'] = inactive_grand_pending
        write_data_row2(row2, 'TOTAL', '', grand2, total_row=True)
        ws2.row_dimensions[row2].height = 24

        ws2.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# PA-wise Pending Opportunities Count (mirrors generate_analytics(1).py output)
# ---------------------------------------------------------------------------

def fetch_pa_pending_opportunities(end_date):
    """Returns (combined_rows, unassigned_rows) for the Pending Opportunities sheet.

    `end_date` — pending follow-ups are those whose follow_up_date <= end_date
    (so the report reflects state as of the user-selected end date, not today).

    combined_rows: list of (pa_name, email, dept, new_cases, followup_pending)
      — IPD assigned users (dept from PA mapping) + Gynaec users (dept fixed).
    unassigned_rows: list of (workflow, dept, doctor, new_cases, followup_pending).
    """
    # SQL mirrors generate_analytics.py exactly — exclude closed/invalid sub-statuses,
    # and exclude not_advised. follow_up_date filter parameterised on end_date.
    ipd_new_sql = """
        SELECT u.first_name || ' ' || u.last_name AS user_name,
               COUNT(*) AS case_count, u.email
        FROM patients p
        JOIN workflows w ON p.workflow_id = w.id
        JOIN users u ON p.agent_id = u.id
        WHERE w.workflow_code = 'ipd'
          AND p.workflow_status = 'new'
          AND p.workflow_secondary_status != 'couldnt_reach'
          AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
          AND p.workflow_status != 'not_advised'
          AND p.agent_id IS NOT NULL
          AND p.is_active = TRUE
        GROUP BY u.first_name, u.last_name, u.email
        ORDER BY case_count DESC;
    """
    ipd_fu_sql = """
        SELECT u.first_name || ' ' || u.last_name AS user_name,
               COUNT(*) AS case_count, u.email
        FROM patients p
        JOIN workflows w ON p.workflow_id = w.id
        JOIN users u ON p.agent_id = u.id
        WHERE w.workflow_code = 'ipd'
          AND (
              (p.workflow_status NOT IN ('new', 'not_interested', 'visited'))
              OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                  AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_inquiry'))
          )
          AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
          AND p.workflow_status != 'not_advised'
          AND p.follow_up_date <= %s
          AND p.agent_id IS NOT NULL
          AND p.is_active = TRUE
        GROUP BY u.first_name, u.last_name, u.email
        ORDER BY case_count DESC;
    """
    gynae_new_sql = """
        SELECT u.first_name || ' ' || u.last_name AS user_name,
               COUNT(DISTINCT p.id) AS case_count, u.email
        FROM patients p
        JOIN workflows w ON p.workflow_id = w.id
        JOIN visits_actions va ON va.patient_id = p.id AND va.action_type = 'ip_admission'
        JOIN users u ON p.agent_id = u.id
        WHERE w.workflow_code = 'gynae_workflow'
          AND p.workflow_status = 'new'
          AND p.workflow_secondary_status != 'couldnt_reach'
          AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
          AND p.workflow_status != 'not_advised'
          AND p.agent_id IS NOT NULL
          AND p.is_active = TRUE
        GROUP BY u.first_name, u.last_name, u.email
        ORDER BY case_count DESC;
    """
    gynae_fu_sql = """
        SELECT u.first_name || ' ' || u.last_name AS user_name,
               COUNT(DISTINCT p.id) AS case_count, u.email
        FROM patients p
        JOIN workflows w ON p.workflow_id = w.id
        JOIN visits_actions va ON va.patient_id = p.id AND va.action_type = 'ip_admission'
        JOIN users u ON p.agent_id = u.id
        WHERE w.workflow_code = 'gynae_workflow'
          AND (
              (p.workflow_status NOT IN ('new', 'not_interested', 'visited'))
              OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                  AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_inquiry'))
          )
          AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
          AND p.workflow_status != 'not_advised'
          AND p.follow_up_date <= %s
          AND p.agent_id IS NOT NULL
          AND p.is_active = TRUE
        GROUP BY u.first_name, u.last_name, u.email
        ORDER BY case_count DESC;
    """
    unassigned_sql_template = """
        SELECT
            %(workflow_label)s AS workflow,
            p.last_visit->>'department' AS department,
            p.last_visit->>'doctor_name' AS doctor,
            SUM(CASE WHEN p.workflow_status = 'new' AND p.workflow_secondary_status != 'couldnt_reach' THEN 1 ELSE 0 END) AS new_pending,
            SUM(CASE WHEN (
                    p.workflow_status NOT IN ('new', 'not_interested', 'visited')
                    OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                        AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_enquiry'))
                ) AND p.follow_up_date <= %(end_date)s THEN 1 ELSE 0 END) AS followup_pending
        FROM patients p
        JOIN workflows w ON p.workflow_id = w.id
        {extra_join}
        WHERE w.workflow_code = %(workflow_code)s
          AND p.agent_id IS NULL
          AND p.is_active = TRUE
        GROUP BY p.last_visit->>'department', p.last_visit->>'doctor_name'
        HAVING SUM(CASE WHEN p.workflow_status = 'new' AND p.workflow_secondary_status != 'couldnt_reach' THEN 1 ELSE 0 END) > 0
            OR SUM(CASE WHEN (
                    p.workflow_status NOT IN ('new', 'not_interested', 'visited')
                    OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                        AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_enquiry'))
                ) AND p.follow_up_date <= %(end_date)s THEN 1 ELSE 0 END) > 0
        ORDER BY 4 DESC, 5 DESC;
    """
    unassigned_ipd_sql   = unassigned_sql_template.format(extra_join='')
    unassigned_gynae_sql = unassigned_sql_template.format(
        extra_join="JOIN visits_actions va ON va.patient_id = p.id AND va.action_type = 'ip_admission'"
    )

    with get_db_connection() as conn:
        cur = conn.cursor()
        cur.execute(ipd_new_sql);                   ipd_new    = cur.fetchall()
        cur.execute(ipd_fu_sql,   (end_date,));     ipd_fu     = cur.fetchall()
        cur.execute(gynae_new_sql);                 gynae_new  = cur.fetchall()
        cur.execute(gynae_fu_sql, (end_date,));     gynae_fu   = cur.fetchall()
        cur.execute(unassigned_ipd_sql,
                    {'workflow_label': 'IPD',    'workflow_code': 'ipd',            'end_date': end_date})
        unassigned_ipd = cur.fetchall()
        cur.execute(unassigned_gynae_sql,
                    {'workflow_label': 'Gynaec', 'workflow_code': 'gynae_workflow', 'end_date': end_date})
        unassigned_gynae = cur.fetchall()
        cur.close()

    # Merge IPD new + fu by email
    from collections import defaultdict
    ipd_merged = defaultdict(lambda: [0, 0, ''])
    for name, cnt, email in ipd_new:
        key = (email or '').strip().lower() or f"__noemail__{name}"
        ipd_merged[key][0] = cnt
        ipd_merged[key][2] = name
    for name, cnt, email in ipd_fu:
        key = (email or '').strip().lower() or f"__noemail__{name}"
        ipd_merged[key][1] = cnt
        if not ipd_merged[key][2]:
            ipd_merged[key][2] = name

    gynae_merged = defaultdict(lambda: [0, 0, ''])
    for name, cnt, email in gynae_new:
        key = (email or '').strip().lower() or f"__noemail__{name}"
        gynae_merged[key][0] = cnt
        gynae_merged[key][2] = name
    for name, cnt, email in gynae_fu:
        key = (email or '').strip().lower() or f"__noemail__{name}"
        gynae_merged[key][1] = cnt
        if not gynae_merged[key][2]:
            gynae_merged[key][2] = name

    combined = []
    for key, (new, fu, name) in ipd_merged.items():
        email = '' if key.startswith('__noemail__') else key
        combined.append((name, email, 'IPD', new, fu))
    for key, (new, fu, name) in gynae_merged.items():
        email = '' if key.startswith('__noemail__') else key
        combined.append((name, email, 'Obstetrics & Gynaecology', new, fu))

    return combined, list(unassigned_ipd) + list(unassigned_gynae)


def build_pa_pending_opportunities_sheet(wb, combined_rows, unassigned_rows):
    """Builds 'IPD Assigned' + 'Unassigned Cases' sheets — same format as
    generate_analytics(1).py output (pending_cases_analytics.xlsx)."""
    from collections import defaultdict
    from itertools import groupby

    # generate_analytics(1).py exact styling
    g_header_font = Font(bold=True, color="FFFFFF", size=11)
    g_header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    g_total_font  = Font(bold=True, size=11)
    g_total_fill  = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
    g_dept_fill   = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    g_dept_font   = Font(bold=True, size=11)
    g_title_font  = Font(bold=True, size=14, color="FFFFFF")
    g_title_fill  = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    thin = Side(style='thin')
    g_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def g_style_header(ws, row, cols):
        for col in range(1, cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = g_header_font
            cell.fill = g_header_fill
            cell.alignment = Alignment(horizontal='center')
            cell.border = g_border

    def g_style_cell(ws, row, cols):
        for col in range(1, cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = g_border
            cell.alignment = Alignment(horizontal='center', vertical='center')

    def g_add_total_row(ws, row, cols, values):
        for col in range(1, cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.value = values[col - 1]
            cell.font = g_total_font
            cell.fill = g_total_fill
            cell.border = g_border
            cell.alignment = Alignment(horizontal='center', vertical='center')

    def g_add_dept_total_row(ws, row, cols, values):
        for col in range(1, cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.value = values[col - 1]
            cell.font = g_dept_font
            cell.fill = g_dept_fill
            cell.border = g_border
            cell.alignment = Alignment(horizontal='center', vertical='center')

    def g_auto_width(ws, cols):
        for col in range(1, cols + 1):
            max_len = 0
            for row in ws.iter_rows(min_col=col, max_col=col, values_only=False):
                for cell in row:
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[get_column_letter(col)].width = max_len + 3

    # ── Sheet 1: IPD Assigned ──────────────────────────────────────────────────
    ws = wb.create_sheet("IPD Assigned")

    title_cell = ws.cell(row=1, column=1, value="PA-wise Pending Opportunities Count")
    title_cell.font = g_title_font
    title_cell.fill = g_title_fill
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(start_row=1, end_row=1, start_column=1, end_column=5)
    ws.row_dimensions[1].height = 28

    headers = ["PA Name", "Email", "New Cases", "Follow-up Pending", "Total Pending"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    g_style_header(ws, 2, 5)

    # Merge IPD + Gynaec rows for the same PA (combined_rows yields one row per
    # workflow per user); then resolve dept via EMAIL_DEPT_MAP. Mirrors
    # generate_analytics.py — one row per user, dept from the hardcoded map.
    by_email = defaultdict(lambda: [0, 0, ''])  # email -> [new, fu, name]
    for name, email, _fallback_dept, new, fu in combined_rows:
        em = (email or '').strip().lower()
        if not em:
            continue
        by_email[em][0] += new
        by_email[em][1] += fu
        if not by_email[em][2]:
            by_email[em][2] = name

    resolved = []
    for em, (new, fu, name) in by_email.items():
        dept = EMAIL_DEPT_MAP.get(em, '')
        if not (dept or '').strip():
            continue
        resolved.append((name, em, dept, new, fu))

    dept_totals = defaultdict(int)
    for _n, _em, d, nw, fu in resolved:
        dept_totals[d] += nw + fu
    resolved.sort(key=lambda x: (-dept_totals[x[2]], x[2].upper(), -(x[3] + x[4])))

    row = 3
    t_new = t_fu = 0
    for dept_name, dept_rows in groupby(resolved, key=lambda x: x[2]):
        dept_rows = list(dept_rows)
        d_new = sum(r[3] for r in dept_rows)
        d_fu  = sum(r[4] for r in dept_rows)
        g_add_dept_total_row(ws, row, 5, [
            f"{dept_name} — TOTAL", "", d_new, d_fu, d_new + d_fu
        ])
        row += 1
        for name, email, _d, new, fu in dept_rows:
            ws.cell(row=row, column=1, value=name)
            ws.cell(row=row, column=2, value=email)
            ws.cell(row=row, column=3, value=new)
            ws.cell(row=row, column=4, value=fu)
            ws.cell(row=row, column=5, value=new + fu)
            g_style_cell(ws, row, 5)
            row += 1
        t_new += d_new
        t_fu  += d_fu

    g_add_total_row(ws, row, 5, ["TOTAL", "", t_new, t_fu, t_new + t_fu])
    g_auto_width(ws, 5)

    # ── Sheet 2: Unassigned Cases ──────────────────────────────────────────────
    ws2 = wb.create_sheet("Unassigned Cases")
    headers2 = ["Workflow", "Department", "Doctor", "New Cases", "Follow-up Pending", "Total"]
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=1, column=c, value=h)
    g_style_header(ws2, 1, 6)

    row = 2
    for workflow, dept, doctor, new_cnt, fu_cnt in unassigned_rows:
        ws2.cell(row=row, column=1, value=workflow)
        ws2.cell(row=row, column=2, value=dept or "Unknown")
        ws2.cell(row=row, column=3, value=doctor or "Unknown")
        ws2.cell(row=row, column=4, value=new_cnt)
        ws2.cell(row=row, column=5, value=fu_cnt)
        ws2.cell(row=row, column=6, value=new_cnt + fu_cnt)
        g_style_cell(ws2, row, 6)
        row += 1

    g_add_total_row(ws2, row, 6, [
        "TOTAL", "", "",
        sum(r[3] for r in unassigned_rows),
        sum(r[4] for r in unassigned_rows),
        sum(r[3] + r[4] for r in unassigned_rows),
    ])
    g_auto_width(ws2, 6)


# ---------------------------------------------------------------------------
# Sheet 3 — Raw Engagement Data
# ---------------------------------------------------------------------------

def fetch_engagement_raw(start_date, end_date):
    """One row per (call × selected task) for ALL call_history rows in the date
    range (no IPD scope filter). Carries patient identifiers + doctor/dept +
    agent + task action_type + visits_actions workflow status fields. Calls
    without any selected_actions still appear (with empty task fields)."""
    sql = """
    SELECT
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        p.phone                                                              AS phone,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        COALESCE(va.action_type, '')                                         AS action_type,
        COALESCE(va.workflow_status, '')                                     AS workflow_status,
        COALESCE(va.workflow_secondary_status, '')                           AS workflow_secondary_status,
        (ch.created_at AT TIME ZONE 'Asia/Kolkata')                          AS call_time_ist
    FROM public.call_history ch
    LEFT JOIN public.patients p ON p.id = ch.patient_id
    LEFT JOIN public.users    u ON u.id = ch.created_by_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))                  AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g'))     AS department
        FROM public.patient_visits
        WHERE patient_id = ch.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    LEFT JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
      AND ch.created_by_id != ALL(%s)
    ORDER BY department, doctor_name, patient_name, action_type, call_time_ist;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, EXCLUDED_IDS))
    return df


def fetch_excluded_patients(start_date, end_date):
    """Patients in date range whose `patients.workflow_type` is NOT 'ipd'
    (complement of the analytics-sheet scope). One row per (call × selected
    task) so user can see what workflow / tasks these patients actually have."""
    sql = """
    SELECT
        p.client_uhid                                                        AS client_uhid,
        p.name                                                               AS patient_name,
        p.phone                                                              AS phone,
        COALESCE(p.workflow_type, '')                                        AS patient_workflow_type,
        COALESCE(p.workflow_status, '')                                      AS patient_workflow_status,
        COALESCE(NULLIF(TRIM(pv.doctor_name), ''), 'Unknown')                AS doctor_name,
        COALESCE(NULLIF(TRIM(pv.department),  ''), 'Unknown')                AS department,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        ch.call_status                                                       AS call_status,
        ch.call_reason                                                       AS call_reason,
        COALESCE(va.action_type, '')                                         AS action_type,
        COALESCE(va.workflow_type, '')                                       AS task_workflow_type,
        COALESCE(va.workflow_status, '')                                     AS workflow_status
    FROM public.call_history ch
    LEFT JOIN public.patients p ON p.id = ch.patient_id
    LEFT JOIN public.users    u ON u.id = ch.created_by_id
    LEFT JOIN LATERAL (
        SELECT
            UPPER(REGEXP_REPLACE(TRIM(doctor_name), '\\s+', ' ', 'g'))                  AS doctor_name,
            UPPER(REGEXP_REPLACE(TRIM(COALESCE(department, '')), '\\s+', ' ', 'g'))     AS department
        FROM public.patient_visits
        WHERE patient_id = ch.patient_id
        ORDER BY visit_date DESC NULLS LAST, created_at DESC
        LIMIT 1
    ) pv ON TRUE
    LEFT JOIN LATERAL (
        SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
    ) sa ON ch.meta_data ? 'selected_actions'
    LEFT JOIN public.visits_actions va ON va.id::text = sa.action_id
    WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %s AND %s
      AND (p.workflow_type IS DISTINCT FROM 'ipd')
      AND ch.created_by_id != ALL(%s)
    ORDER BY patient_workflow_type, department, doctor_name, patient_name, action_type;
    """
    with get_db_connection() as conn:
        df = pd.read_sql(sql, conn, params=(start_date, end_date, EXCLUDED_IDS))
    return df


def build_excluded_patients_sheet(wb, df, start_date, end_date):
    """Sheet 4: patients with NO ip_admission/procedure task in date range."""
    ws = wb.create_sheet("Excluded Patients (Not IPD)")

    headers = ['Client UHID', 'Patient Name', 'Phone',
               'Patient Workflow Type', 'Patient Workflow Status',
               'Doctor', 'Department', 'Agent Name',
               'Call Status', 'Call Reason',
               'Action Type', 'Task Workflow Type', 'Task Workflow Status']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    ws.merge_cells(f'A1:{last_col}1')
    unique_pts = df['client_uhid'].nunique() if not df.empty else 0
    ws['A1'] = (f"Patients with patients.workflow_type != 'ipd'  "
                f"({_date_range_label(start_date, end_date)})  —  "
                f"{unique_pts} unique patients")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 38

    widths = [18, 28, 14, 16, 18, 28, 28, 22, 14, 14, 16, 16, 18]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1,
                      value="All patients in this date range have patients.workflow_type='ipd'."),
              bg=COLORS['peach'], bold=True, ah='center')
        return

    row = 3
    row_toggle = False
    for _, r in df.iterrows():
        bg = COLORS['row_alt'] if row_toggle else COLORS['white']
        row_toggle = not row_toggle

        vals = [
            str(r['client_uhid'])             if r['client_uhid']             else '',
            str(r['patient_name'])            if r['patient_name']            else '',
            str(r['phone'])                   if r['phone']                   else '',
            str(r['patient_workflow_type'])   if r['patient_workflow_type']   else '',
            str(r['patient_workflow_status']) if r['patient_workflow_status'] else '',
            str(r['doctor_name'])             if r['doctor_name']             else '',
            str(r['department'])              if r['department']              else '',
            str(r['agent_name'])              if r['agent_name']              else '',
            str(r['call_status'])             if r['call_status']             else '',
            str(r['call_reason'])             if r['call_reason']             else '',
            str(r['action_type'])             if r['action_type']             else '',
            str(r['task_workflow_type'])      if r['task_workflow_type']      else '',
            str(r['workflow_status'])         if r['workflow_status']         else '',
        ]
        for ci, v in enumerate(vals, 1):
            ah = 'left' if ci in (2, 6, 7, 8) else 'center'
            style(ws.cell(row=row, column=ci, value=v), bg=bg, ah=ah)
        row += 1

    ws.freeze_panes = 'A3'


def build_engagement_raw_sheet(wb, df, start_date, end_date):
    ws = wb.create_sheet("Raw Engagement Data")

    headers = ['Client UHID', 'Patient Name', 'Phone', 'Doctor', 'Department',
               'Agent Name', 'Action Type', 'Workflow Status', 'Workflow Secondary Status']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"Raw Patient Engagement Data — All calls in date range  "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=2, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[2].height = 32

    widths = [18, 28, 14, 28, 28, 22, 18, 18, 24]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if df.empty:
        ws.merge_cells(f'A3:{last_col}3')
        style(ws.cell(row=3, column=1, value="No engagement data found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
        return

    row = 3
    row_toggle = False
    for _, r in df.iterrows():
        bg = COLORS['row_alt'] if row_toggle else COLORS['white']
        row_toggle = not row_toggle

        vals = [
            str(r['client_uhid'])                if r['client_uhid']                else '',
            str(r['patient_name'])               if r['patient_name']               else '',
            str(r['phone'])                      if r['phone']                      else '',
            str(r['doctor_name'])                if r['doctor_name']                else '',
            str(r['department'])                 if r['department']                 else '',
            str(r['agent_name'])                 if r['agent_name']                 else '',
            str(r['action_type'])                if r['action_type']                else '',
            str(r['workflow_status'])            if r['workflow_status']            else '',
            str(r['workflow_secondary_status'])  if r['workflow_secondary_status']  else '',
        ]
        for ci, v in enumerate(vals, 1):
            ah = 'left' if ci in (2, 4, 5, 6) else 'center'
            style(ws.cell(row=row, column=ci, value=v), bg=bg, ah=ah)
        row += 1

    ws.freeze_panes = 'A3'


# ---------------------------------------------------------------------------
# Sheet — IPD Advisory (per-doctor OPD vs IPD-advised)
# Logic ported from ipd_advisory_report.py:
#   - Visits filtered to prescription source ∈ (csv_import, excel_import).
#   - A patient counts as "IPD advised" if any visits_actions row exists with
#     task_types.task_type_code='ip_admission' OR va.workflow_type='ipd'.
#   - Each IPD patient is credited to ONE department:
#       * non-clearance dept (earliest visit) wins;
#       * else earliest clearance-dept visit (CARDIOLOGY / NEUROLOGY).
#   - Doctor names + departments are normalised to merge case/spacing variants.
# ---------------------------------------------------------------------------

ADVISORY_PRESCRIPTION_SOURCES = ('csv_import', 'excel_import')
ADVISORY_CLEARANCE_DEPARTMENTS = ['CARDIOLOGY', 'NEUROLOGY']


def _adv_norm_key(name):
    return re.sub(r'[^a-z0-9]', '', name.lower())


def _adv_norm_dept(dept):
    return re.sub(r'\s+', ' ', dept).strip().upper()


def _adv_canonical_name(names):
    cleaned = [re.sub(r'\s+', ' ', n).strip() for n in names]
    base = min(cleaned, key=lambda n: sum(1 for c in n if c.isupper()))
    out = []
    for w in base.split():
        out.append(w.capitalize() if len(w) > 1 else w.upper())
    return ' '.join(out)


def _adv_normalise_rows(rows):
    from collections import defaultdict
    name_variants = defaultdict(list)
    for r in rows:
        dept = _adv_norm_dept(r['department'] or 'UNKNOWN')
        doc  = (r['doctor_name'] or 'UNKNOWN').strip()
        key  = (dept, _adv_norm_key(doc))
        if doc not in name_variants[key]:
            name_variants[key].append(doc)
    canonical = {k: _adv_canonical_name(v) for k, v in name_variants.items()}
    out = []
    for r in rows:
        dept = _adv_norm_dept(r['department'] or 'UNKNOWN')
        doc  = (r['doctor_name'] or 'UNKNOWN').strip()
        key  = (dept, _adv_norm_key(doc))
        nr = dict(r)
        nr['department']  = dept
        nr['doctor_name'] = canonical[key]
        out.append(nr)
    return out


def fetch_advisory_visits(start_date, end_date):
    """All qualifying visits (csv/excel prescription source) in date range."""
    sql = """
        SELECT
            pv.id          AS visit_id,
            pv.patient_id,
            pv.doctor_name,
            pv.department,
            pv.visit_date
        FROM patient_visits pv
        JOIN prescriptions p ON pv.prescription_id = p.id
        WHERE DATE(pv.visit_date) BETWEEN %s AND %s
          AND p.extraction_method IN %s
    """
    with get_db_connection() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(sql, (start_date, end_date, ADVISORY_PRESCRIPTION_SOURCES))
            return cur.fetchall()


def fetch_advisory_ipd_actions(start_date, end_date):
    """All IPD-qualifying actions (task_type_code='ip_admission' OR workflow_type='ipd')
    for qualifying visits in the date range. One row per (patient, dept, visit_date)."""
    sql = """
        SELECT DISTINCT
            va.patient_id,
            pv.department,
            pv.visit_date
        FROM visits_actions va
        JOIN patient_visits pv  ON va.visit_id  = pv.id
        JOIN prescriptions  p   ON pv.prescription_id = p.id
        LEFT JOIN task_types tt ON va.task_type_id = tt.id
        WHERE DATE(pv.visit_date) BETWEEN %s AND %s
          AND p.extraction_method IN %s
          AND (
                tt.task_type_code = 'ip_admission'
                OR va.workflow_type = 'ipd'
              )
    """
    with get_db_connection() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(sql, (start_date, end_date, ADVISORY_PRESCRIPTION_SOURCES))
            return cur.fetchall()


def _adv_assign_ipd_departments(ipd_rows):
    """patient_id -> single attributed department. Non-clearance dept wins
    (earliest visit); else earliest clearance-dept visit."""
    from collections import defaultdict
    patient_depts = defaultdict(list)
    for r in ipd_rows:
        patient_depts[str(r['patient_id'])].append((r['visit_date'], r['department']))
    clearance = {_adv_norm_dept(d) for d in ADVISORY_CLEARANCE_DEPARTMENTS}
    assigned = {}
    for pid, entries in patient_depts.items():
        entries.sort(key=lambda x: x[0])
        non_clr = [(vd, d) for vd, d in entries if _adv_norm_dept(d or '') not in clearance]
        assigned[pid] = non_clr[0][1] if non_clr else entries[0][1]
    return assigned


def _adv_build_report(visits, ipd_assignment):
    """Returns (dept_rows, total).
    dept_rows: dept -> doctor -> {opd, ipd, patients(set)}.
    total:     {opd, unique_opd, ipd}."""
    from collections import defaultdict
    dept_rows = defaultdict(lambda: defaultdict(lambda: {'opd': 0, 'ipd': 0, 'patients': set()}))
    all_pts     = set()
    all_ipd_pts = set()

    for v in visits:
        dept = v['department'] or 'UNKNOWN'
        doc  = v['doctor_name'] or 'UNKNOWN'
        pid  = str(v['patient_id'])
        dept_rows[dept][doc]['opd'] += 1
        dept_rows[dept][doc]['patients'].add(pid)
        all_pts.add(pid)

    # IPD patients credited to their assigned dept
    dept_ipd_pts = defaultdict(set)
    for pid, dept in ipd_assignment.items():
        dept = dept or 'UNKNOWN'
        dept_ipd_pts[dept].add(pid)
        all_ipd_pts.add(pid)

    # Distribute IPD patients to every doctor they saw within the assigned dept
    visit_map = defaultdict(lambda: defaultdict(set))   # dept -> patient -> {doctors}
    for v in visits:
        dept = v['department'] or 'UNKNOWN'
        doc  = v['doctor_name'] or 'UNKNOWN'
        visit_map[dept][str(v['patient_id'])].add(doc)
    for dept, patients in dept_ipd_pts.items():
        for pid in patients:
            for doc in visit_map[dept].get(pid, set()):
                dept_rows[dept][doc]['ipd'] += 1

    total_opd = sum(dept_rows[d][doc]['opd'] for d in dept_rows for doc in dept_rows[d])
    total = {'opd': total_opd, 'unique_opd': len(all_pts), 'ipd': len(all_ipd_pts)}
    return dict(dept_rows), total


def _adv_pct(ipd, opd):
    if not opd:
        return 0.0
    return round(ipd / opd * 100, 1)


def build_ipd_advisory_sheet(wb, dept_rows, total, start_date, end_date):
    """Sheet: per (department, doctor) Total OPD vs Total IPD Advised + %."""
    ws = wb.create_sheet("IPD Advisory")

    headers = ['Doctor / Department', 'Total OPD', 'Total IPD Advised', 'IP Advised %']
    n_cols = len(headers)
    last_col = get_column_letter(n_cols)

    # Title
    ws.merge_cells(f'A1:{last_col}1')
    ws['A1'] = (f"IPD Advisory Report — Doctor / Department wise OPD vs IPD  "
                f"({_date_range_label(start_date, end_date)})")
    style(ws['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center', size=13)
    ws.row_dimensions[1].height = 32

    # Sub-header (data sources + clearance-dept note)
    ws.merge_cells(f'A2:{last_col}2')
    ws['A2'] = (f"Source: CSV Import & Excel Import   |   "
                f"Clearance Depts (excluded from primary IPD credit): "
                f"{', '.join(ADVISORY_CLEARANCE_DEPARTMENTS)}")
    style(ws['A2'], bg=COLORS['light_blue'], fc=COLORS['black'], bold=False, ah='center', size=10)
    ws.row_dimensions[2].height = 22

    # Column headers
    for ci, h in enumerate(headers, 1):
        style(ws.cell(row=3, column=ci, value=h),
              bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True, ah='center')
    ws.row_dimensions[3].height = 30

    widths = [42, 22, 22, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if not dept_rows:
        ws.merge_cells(f'A4:{last_col}4')
        style(ws.cell(row=4, column=1,
                      value="No qualifying OPD visits found for the selected date range."),
              bg=COLORS['peach'], bold=True, ah='center')
        ws.freeze_panes = 'A4'
        return

    row = 4
    for dept in sorted(dept_rows.keys()):
        doctors = dept_rows[dept]
        d_opd  = sum(d['opd'] for d in doctors.values())
        d_uniq = len(set().union(*[d['patients'] for d in doctors.values()]))
        d_ipd  = sum(d['ipd'] for d in doctors.values())
        d_pct  = _adv_pct(d_ipd, d_opd)

        # Department band
        dept_vals = [
            f"DEPARTMENT: {dept}",
            f"{d_opd}  (Unique: {d_uniq})",
            d_ipd,
            f"{d_pct}%",
        ]
        for ci, val in enumerate(dept_vals, 1):
            style(ws.cell(row=row, column=ci, value=val),
                  bg=COLORS['dept_band'], fc=COLORS['white'], bold=True, ah='center', size=12)
        ws.row_dimensions[row].height = 24
        row += 1

        # Doctor rows
        for i, (doctor, stats) in enumerate(sorted(doctors.items())):
            bg = COLORS['row_alt'] if i % 2 == 0 else COLORS['white']
            pct = _adv_pct(stats['ipd'], stats['opd'])

            style(ws.cell(row=row, column=1, value=doctor), bg=bg, ah='center')
            style(ws.cell(row=row, column=2, value=stats['opd']), bg=bg, ah='center')
            style(ws.cell(row=row, column=3, value=stats['ipd']), bg=bg, ah='center')

            if pct >= 20:
                style(ws.cell(row=row, column=4, value=f"{pct}%"),
                      bg=COLORS['light_green'], fc=COLORS['dark_green'], bold=True, ah='center')
            elif pct >= 10:
                style(ws.cell(row=row, column=4, value=f"{pct}%"),
                      bg=COLORS['peach'], fc=COLORS['black'], bold=True, ah='center')
            else:
                style(ws.cell(row=row, column=4, value=f"{pct}%"), bg=bg, ah='center')
            row += 1

    # Grand total
    total_pct = _adv_pct(total['ipd'], total['unique_opd'])
    total_vals = [
        "TOTAL",
        f"{total['opd']}  (Unique: {total['unique_opd']})",
        total['ipd'],
        f"{total_pct}%",
    ]
    for ci, val in enumerate(total_vals, 1):
        style(ws.cell(row=row, column=ci, value=val),
              bg=COLORS['dark_green'], fc=COLORS['white'], bold=True, ah='center', size=12)
    ws.row_dimensions[row].height = 26

    ws.freeze_panes = 'A4'


def generate_report(start_date, end_date):
    print(f"Fetching Not Interested data from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}...")
    ni_df = fetch_ni_data(start_date, end_date)
    unique_patients = ni_df['patient_id'].nunique() if not ni_df.empty else 0
    print(f"  NI: {len(ni_df)} task rows / {unique_patients} unique patients.")

    print("Fetching agent engagement data (all call_history in date range)...")
    ipd_df = fetch_agent_engagement(start_date, end_date)
    if ipd_df.empty:
        print("  No engagement found.")
    else:
        print(f"  Total: {len(ipd_df)} calls / {ipd_df['patient_id'].nunique()} unique patients / "
              f"{ipd_df['agent_id'].nunique()} agents.")

    print("Fetching pending tasks (visits_actions, ipd workflow)...")
    pending_df = fetch_pending_data()
    print(f"  Pending raw rows: {len(pending_df)}")

    print("Fetching raw engagement data (per call x selected task)...")
    raw_df = fetch_engagement_raw(start_date, end_date)
    print(f"  Raw engagement rows: {len(raw_df)}")

    print("Fetching excluded patients (no ip_admission / procedure task)...")
    excluded_df = fetch_excluded_patients(start_date, end_date)
    excluded_pts = excluded_df['client_uhid'].nunique() if not excluded_df.empty else 0
    print(f"  Excluded rows: {len(excluded_df)} / {excluded_pts} unique patients")

    print("Loading PA → Doctor mapping...")
    pa_doctor_map, pa_dept_map = load_pa_mapping()
    print(f"  Loaded {len(pa_doctor_map)} PA mappings.")

    print("Fetching PA-wise pending opportunities (IPD + Gynaec)...")
    combined_rows, unassigned_rows = fetch_pa_pending_opportunities(end_date)
    print(f"  PA rows: {len(combined_rows)}  Unassigned rows: {len(unassigned_rows)}")

    # Advisory uses the prior day's prescriptions (T-1) — gives prescriptions
    # a full day to be ingested before they show up here.
    adv_start = start_date - timedelta(days=1)
    adv_end   = end_date   - timedelta(days=1)
    print(f"Fetching IPD advisory data (visits + IPD-qualifying actions) "
          f"for {adv_start.strftime('%d-%m-%Y')} to {adv_end.strftime('%d-%m-%Y')}...")
    try:
        adv_visits   = fetch_advisory_visits(adv_start, adv_end)
        adv_ipd_rows = fetch_advisory_ipd_actions(adv_start, adv_end)
        print(f"  Visits: {len(adv_visits)}  IPD actions: {len(adv_ipd_rows)}")
        adv_visits   = _adv_normalise_rows(adv_visits)
        adv_ipd_rows = [dict(r, department=_adv_norm_dept(r['department'] or 'UNKNOWN'))
                        for r in adv_ipd_rows]
        adv_assignment       = _adv_assign_ipd_departments(adv_ipd_rows)
        adv_dept_rows, adv_total = _adv_build_report(adv_visits, adv_assignment)
    except Exception as e:
        print(f"  Warning: advisory data fetch failed: {e}")
        adv_dept_rows, adv_total = {}, {'opd': 0, 'unique_opd': 0, 'ipd': 0}

    wb = Workbook()
    build_report_sheet(wb, ni_df, start_date, end_date)
    build_ip_admission_analytics_sheet(wb, ipd_df, start_date, end_date,
                                       pending_df=pending_df, pa_doctor_map=pa_doctor_map)
    build_pa_pending_opportunities_sheet(wb, combined_rows, unassigned_rows)
    build_ipd_advisory_sheet(wb, adv_dept_rows, adv_total, adv_start, adv_end)
    build_engagement_raw_sheet(wb, raw_df, start_date, end_date)
    build_excluded_patients_sheet(wb, excluded_df, start_date, end_date)

    os.makedirs("reports", exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if start_date == end_date:
        date_tag = start_date.strftime('%d-%m-%Y')
    else:
        date_tag = f"{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}"
    filename = f"reports/Continental_NI_Report_{date_tag}_{timestamp}.xlsx"
    wb.save(filename)
    print(f"Report saved: {filename}")

    # Export PNG screenshots of the key tables.
    # NI + Agent Engagement use the generic renderer (honors xlsx merges, center-aligned).
    # IPD Assigned uses the dedicated renderer that mirrors generate_analytics.py 1:1.
    generic_sheets = [
        ("Not Interested Patients",    "NI_Patients"),
        ("Agent Engagement Analytics", "Agent_Engagement"),
        ("IPD Advisory",               "IPD_Advisory"),
    ]
    for sheet_name, tag in generic_sheets:
        if sheet_name not in wb.sheetnames:
            continue
        png_path = filename.replace('.xlsx', f'_{tag}.png')
        try:
            export_sheet_as_png(wb[sheet_name], png_path)
            print(f"  Screenshot saved: {png_path}")
        except Exception as e:
            print(f"  Warning: PNG export failed for '{sheet_name}': {e}")

    if "IPD Assigned" in wb.sheetnames:
        png_path = filename.replace('.xlsx', '_IPD_Assigned.png')
        try:
            export_ipd_assigned_png(wb["IPD Assigned"], png_path)
            print(f"  Screenshot saved: {png_path}")
        except Exception as e:
            print(f"  Warning: PNG export failed for 'IPD Assigned': {e}")

    return filename


if __name__ == "__main__":
    start_date, end_date = get_date_input()
    generate_report(start_date, end_date)
