import os
import textwrap
import psycopg2
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict
from itertools import groupby

# email → department mapping derived from doctor_department_pairs.xlsx
email_dept_map = {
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

conn = psycopg2.connect(
    host='34.93.65.151', port=5432, dbname='continental-pilot',
    user='postgres', password=')IKS]x2fkTk7Uj6i'
)
cur = conn.cursor()

# QUERY 1: IPD new (assigned) - user wise
cur.execute("""
    SELECT u.first_name || ' ' || u.last_name AS user_name, COUNT(*) AS case_count, u.email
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
""")
ipd_new = cur.fetchall()
print(f"IPD new (assigned): {len(ipd_new)} users, {sum(r[1] for r in ipd_new)} cases")

# QUERY 2: IPD follow-up pending (assigned) - statuses other than new, not_interested, visited; follow_up_date <= today
cur.execute("""
    SELECT u.first_name || ' ' || u.last_name AS user_name, COUNT(*) AS case_count, u.email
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
      AND p.follow_up_date <= CURRENT_DATE
      AND p.agent_id IS NOT NULL
      AND p.is_active = TRUE
    GROUP BY u.first_name, u.last_name, u.email
    ORDER BY case_count DESC;
""")
ipd_followup = cur.fetchall()
print(f"IPD follow-up pending (assigned): {len(ipd_followup)} users, {sum(r[1] for r in ipd_followup)} cases")

# QUERY 3: Gynaec + ip_admission + new (assigned)
cur.execute("""
    SELECT u.first_name || ' ' || u.last_name AS user_name, COUNT(DISTINCT p.id) AS case_count, u.email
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
""")
gynae_new = cur.fetchall()
print(f"Gynaec new (assigned): {len(gynae_new)} users, {sum(r[1] for r in gynae_new)} cases")

# QUERY 4: Gynaec + ip_admission + follow-up pending (assigned)
cur.execute("""
    SELECT u.first_name || ' ' || u.last_name AS user_name, COUNT(DISTINCT p.id) AS case_count, u.email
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
      AND p.follow_up_date <= CURRENT_DATE
      AND p.agent_id IS NOT NULL
      AND p.is_active = TRUE
    GROUP BY u.first_name, u.last_name, u.email
    ORDER BY case_count DESC;
""")
gynae_followup = cur.fetchall()
print(f"Gynaec follow-up pending (assigned): {len(gynae_followup)} users, {sum(r[1] for r in gynae_followup)} cases")

# MERGE IPD (1+2) — key by email so users with identical names don't collide
ipd_merged = defaultdict(lambda: [0, 0, ''])  # [new, fu, name]
for name, cnt, email in ipd_new:
    key = (email or '').strip().lower() or f"__noemail__{name}"
    ipd_merged[key][0] = cnt
    ipd_merged[key][2] = name
for name, cnt, email in ipd_followup:
    key = (email or '').strip().lower() or f"__noemail__{name}"
    ipd_merged[key][1] = cnt
    if not ipd_merged[key][2]:
        ipd_merged[key][2] = name

# MERGE Gynaec (3+4)
gynae_merged = defaultdict(lambda: [0, 0, ''])
for name, cnt, email in gynae_new:
    key = (email or '').strip().lower() or f"__noemail__{name}"
    gynae_merged[key][0] = cnt
    gynae_merged[key][2] = name
for name, cnt, email in gynae_followup:
    key = (email or '').strip().lower() or f"__noemail__{name}"
    gynae_merged[key][1] = cnt
    if not gynae_merged[key][2]:
        gynae_merged[key][2] = name

# QUERY: Unassigned raw cases — IPD + Gynaec pending (agent_id IS NULL)
cur.execute("""
    SELECT
        'IPD'                                   AS workflow_name,
        p.client_uhid,
        p.id::text                              AS patient_id,
        p.last_visit->>'doctor_name'            AS doctor_name,
        p.last_visit->>'department'             AS department,
        p.workflow_status,
        p.workflow_sub_status,
        p.workflow_secondary_sub_status,
        p.follow_up_date
    FROM patients p
    JOIN workflows w ON p.workflow_id = w.id
    WHERE w.workflow_code = 'ipd'
      AND p.is_active = TRUE
      AND p.agent_id IS NULL
      AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
      AND p.workflow_status != 'not_advised'
      AND (
          (p.workflow_status = 'new' AND p.workflow_secondary_status != 'couldnt_reach')
          OR (
              (p.workflow_status NOT IN ('new', 'not_interested', 'visited')
               OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                   AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_inquiry')))
              AND p.follow_up_date <= CURRENT_DATE
          )
      )

    UNION

    SELECT DISTINCT ON (p.id)
        'Gynaec'                                AS workflow_name,
        p.client_uhid,
        p.id::text,
        p.last_visit->>'doctor_name',
        p.last_visit->>'department',
        p.workflow_status,
        p.workflow_sub_status,
        p.workflow_secondary_sub_status,
        p.follow_up_date
    FROM patients p
    JOIN workflows w ON p.workflow_id = w.id
    JOIN visits_actions va ON va.patient_id = p.id AND va.action_type = 'ip_admission'
    WHERE w.workflow_code = 'gynae_workflow'
      AND p.is_active = TRUE
      AND p.agent_id IS NULL
      AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
      AND p.workflow_status != 'not_advised'
      AND (
          (p.workflow_status = 'new' AND p.workflow_secondary_status != 'couldnt_reach')
          OR (
              (p.workflow_status NOT IN ('new', 'not_interested', 'visited')
               OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                   AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_inquiry')))
              AND p.follow_up_date <= CURRENT_DATE
          )
      )

    ORDER BY client_uhid;
""")
unassigned_raw = cur.fetchall()
print(f"\nUnassigned raw cases: {len(unassigned_raw)}")

# QUERY 5: Raw cases — IPD + Gynaec pending (same logic as queries 1-4, dept-mapped agents only)
mapped_emails = list(email_dept_map.keys())
cur.execute("""
    SELECT
        'IPD'                                   AS workflow_name,
        p.client_uhid,
        p.id::text                              AS patient_id,
        u.first_name || ' ' || u.last_name      AS agent_name,
        p.last_visit->>'doctor_name'            AS doctor_name,
        p.last_visit->>'department'             AS department,
        p.workflow_status,
        p.workflow_sub_status,
        p.workflow_secondary_sub_status,
        p.follow_up_date
    FROM patients p
    JOIN workflows w ON p.workflow_id = w.id
    LEFT JOIN users u ON p.agent_id = u.id
    WHERE w.workflow_code = 'ipd'
      AND p.is_active = TRUE
      AND p.agent_id IS NOT NULL
      AND u.email = ANY(%s)
      AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
      AND p.workflow_status != 'not_advised'
      AND (
          (p.workflow_status = 'new' AND p.workflow_secondary_status != 'couldnt_reach')
          OR (
              (p.workflow_status NOT IN ('new', 'not_interested', 'visited')
               OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                   AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_inquiry')))
              AND p.follow_up_date <= CURRENT_DATE
          )
      )

    UNION

    SELECT DISTINCT ON (p.id)
        'Gynaec'                                AS workflow_name,
        p.client_uhid,
        p.id::text,
        u.first_name || ' ' || u.last_name,
        p.last_visit->>'doctor_name',
        p.last_visit->>'department',
        p.workflow_status,
        p.workflow_sub_status,
        p.workflow_secondary_sub_status,
        p.follow_up_date
    FROM patients p
    JOIN workflows w ON p.workflow_id = w.id
    JOIN visits_actions va ON va.patient_id = p.id AND va.action_type = 'ip_admission'
    LEFT JOIN users u ON p.agent_id = u.id
    WHERE w.workflow_code = 'gynae_workflow'
      AND p.is_active = TRUE
      AND p.agent_id IS NOT NULL
      AND u.email = ANY(%s)
      AND (p.workflow_secondary_sub_status IS NULL OR p.workflow_secondary_sub_status NOT IN ('invalid_number', 'wrong_number', 'no_number', 'closed_inquiry'))
      AND p.workflow_status != 'not_advised'
      AND (
          (p.workflow_status = 'new' AND p.workflow_secondary_status != 'couldnt_reach')
          OR (
              (p.workflow_status NOT IN ('new', 'not_interested', 'visited')
               OR (p.workflow_status = 'new' AND p.workflow_secondary_status = 'couldnt_reach'
                   AND p.workflow_secondary_sub_status NOT IN ('no_number', 'wrong_number', 'invalid_number', 'closed_inquiry')))
              AND p.follow_up_date <= CURRENT_DATE
          )
      )

    ORDER BY client_uhid;
""", (mapped_emails, mapped_emails))
raw_cases = cur.fetchall()
print(f"Raw cases: {len(raw_cases)}")

cur.close()
conn.close()

# ============================================================
# BUILD EXCEL
# ============================================================
wb = openpyxl.Workbook()

header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
total_font = Font(bold=True, size=11)
total_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

def style_header(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border

def style_cell(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.border = thin_border
        if col > 1:
            cell.alignment = Alignment(horizontal='center')

def add_total_row(ws, row, cols, values):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.value = values[col - 1]
        cell.font = total_font
        cell.fill = total_fill
        cell.border = thin_border
        if col > 1:
            cell.alignment = Alignment(horizontal='center')

def auto_width(ws, cols):
    for col in range(1, cols + 1):
        max_len = 0
        for row in ws.iter_rows(min_col=col, max_col=col, values_only=False):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col)].width = max_len + 3

# ---- Sheet 1: IPD + Gynaec Assigned (combined) ----
ws1 = wb.active
ws1.title = "IPD Assigned"

# Title row
title_cell = ws1.cell(row=1, column=1, value="PA-wise Pending Opportunities Count")
title_cell.font = Font(bold=True, size=14, color="FFFFFF")
title_cell.fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
title_cell.alignment = Alignment(horizontal='center', vertical='center')
ws1.merge_cells(start_row=1, end_row=1, start_column=1, end_column=5)
ws1.row_dimensions[1].height = 28

headers = ["PA Name", "Email", "New Cases", "Follow-up Pending", "Total Pending"]
for c, h in enumerate(headers, 1):
    ws1.cell(row=2, column=c, value=h)
style_header(ws1, 2, 5)

# Merge IPD + Gynae totals per user, then look up department once from email_dept_map
all_users = defaultdict(lambda: [0, 0, ''])  # [new, fu, name]
for email_key, (new, fu, name) in ipd_merged.items():
    all_users[email_key][0] += new
    all_users[email_key][1] += fu
    if not all_users[email_key][2]:
        all_users[email_key][2] = name
for email_key, (new, fu, name) in gynae_merged.items():
    all_users[email_key][0] += new
    all_users[email_key][1] += fu
    if not all_users[email_key][2]:
        all_users[email_key][2] = name

combined_rows = []
for email_key, (new, fu, name) in all_users.items():
    email = '' if email_key.startswith('__noemail__') else email_key
    dept = email_dept_map.get(email, '') if email else ''
    combined_rows.append((name, email, dept, new, fu))

# Remove rows with blank department
combined_rows = [(n, e, d, nw, fu) for n, e, d, nw, fu in combined_rows if d.strip()]

# Calculate each department's total pending for sorting
dept_totals = defaultdict(int)
for n, e, d, nw, fu in combined_rows:
    dept_totals[d] += nw + fu

# Sort: department total pending DESC, dept name as tiebreaker (keeps same-total depts together),
# then user total pending DESC within each department
combined_rows.sort(key=lambda x: (-dept_totals[x[2]], x[2].upper(), -(x[3] + x[4])))

# Department subtotal style — yellow background, bold
dept_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
dept_font = Font(bold=True, size=11)

def add_dept_total_row(ws, row, cols, values):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.value = values[col - 1]
        cell.font = dept_font
        cell.fill = dept_fill
        cell.border = thin_border
        if col > 1:
            cell.alignment = Alignment(horizontal='center')

row = 3
t_new = t_fu = 0
for dept_name, dept_rows in groupby(combined_rows, key=lambda x: x[2]):
    dept_rows = list(dept_rows)
    d_new = sum(r[3] for r in dept_rows)
    d_fu  = sum(r[4] for r in dept_rows)
    # Department subtotal row FIRST
    add_dept_total_row(ws1, row, 5, [
        f"{dept_name} — TOTAL", "", d_new, d_fu, d_new + d_fu
    ])
    row += 1
    # Individual user rows below
    for name, email, dept, new, fu in dept_rows:
        ws1.cell(row=row, column=1, value=name)
        ws1.cell(row=row, column=2, value=email)
        ws1.cell(row=row, column=3, value=new)
        ws1.cell(row=row, column=4, value=fu)
        ws1.cell(row=row, column=5, value=new + fu)
        style_cell(ws1, row, 5)
        row += 1
    t_new += d_new
    t_fu  += d_fu

add_total_row(ws1, row, 5, ["TOTAL", "", t_new, t_fu, t_new + t_fu])
auto_width(ws1, 5)

# ---- Sheet 2: Unassigned Cases (raw) ----
ws3 = wb.create_sheet("Unassigned Cases")
unassigned_headers = ["Workflow", "Client UHID", "Patient ID", "Doctor Name", "Department",
                      "Workflow Status", "Workflow Sub Status", "Workflow Secondary Sub Status", "Follow Up Date"]
for c, h in enumerate(unassigned_headers, 1):
    ws3.cell(row=1, column=c, value=h)
style_header(ws3, 1, len(unassigned_headers))

for r_idx, row_data in enumerate(unassigned_raw, 2):
    for c_idx, val in enumerate(row_data, 1):
        cell = ws3.cell(row=r_idx, column=c_idx)
        cell.value = str(val) if val is not None else ""
        cell.border = thin_border
        if c_idx > 1:
            cell.alignment = Alignment(horizontal='center')

auto_width(ws3, len(unassigned_headers))

# ---- Sheet 3: Raw Cases ----
ws_raw = wb.create_sheet("Raw Cases")
raw_headers = ["Workflow", "Client UHID", "Patient ID", "Agent Name", "Doctor Name", "Department",
               "Workflow Status", "Workflow Sub Status", "Workflow Secondary Sub Status", "Follow Up Date"]
for c, h in enumerate(raw_headers, 1):
    ws_raw.cell(row=1, column=c, value=h)
style_header(ws_raw, 1, len(raw_headers))

for r_idx, row_data in enumerate(raw_cases, 2):
    for c_idx, val in enumerate(row_data, 1):
        cell = ws_raw.cell(row=r_idx, column=c_idx)
        cell.value = str(val) if val is not None else ""
        cell.border = thin_border
        if c_idx > 1:
            cell.alignment = Alignment(horizontal='center')

auto_width(ws_raw, len(raw_headers))

script_dir = os.path.dirname(os.path.abspath(__file__))
outpath = os.path.join(script_dir, "pending_cases_analytics.xlsx")
wb.save(outpath)
print(f"\nSaved to: {outpath}")

# ============================================================
# SCREENSHOT of IPD Assigned sheet  (Pillow — pixel-perfect)
# ============================================================
from PIL import Image, ImageDraw, ImageFont

# Read all cell values and fill colours directly from ws1
sheet_data  = []
cell_colors = []
for ws_row in ws1.iter_rows():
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

col_headers = sheet_data[1]   # row 2 is the column header (row 1 is the title)
data_rows   = sheet_data[2:]
color_rows  = cell_colors[2:]
n_rows = len(data_rows)
n_cols = len(col_headers)

# ── Fonts ────────────────────────────────────────────────────
FONT_SIZE = 26
PAD_X     = int(FONT_SIZE * 0.8)   # horizontal padding per cell side
PAD_Y     = int(FONT_SIZE * 0.5)   # vertical padding per cell side

def load_font(bold=False):
    candidates = [
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
        "C:/Windows/Fonts/arialbd.ttf"  if bold else "C:/Windows/Fonts/arial.ttf",
    ]
    for path in candidates:
        try:
            return ImageFont.truetype(path, FONT_SIZE)
        except Exception:
            pass
    return ImageFont.load_default()

font      = load_font(bold=False)
font_bold = load_font(bold=True)

# ── Helpers ──────────────────────────────────────────────────
def text_wh(text, fnt):
    """Return (width, height) of a single-line string."""
    dummy = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    bb = dummy.textbbox((0, 0), text, font=fnt)
    return bb[2] - bb[0], bb[3] - bb[1]

def multiline_w(text, fnt):
    """Max line width for a possibly multi-line string."""
    return max(text_wh(line, fnt)[0] for line in text.split('\n'))

def hex2rgb(h):
    h = h.lstrip('#')
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

# ── Wrap last-3 column headers ───────────────────────────────
WRAP_COLS  = set(range(n_cols - 3, n_cols))
WRAP_WIDTH = 10
wrapped_headers = []
for c, h in enumerate(col_headers):
    if c in WRAP_COLS:
        wrapped_headers.append('\n'.join(textwrap.wrap(str(h), WRAP_WIDTH)))
    else:
        wrapped_headers.append(str(h))

# ── Column widths — measured with real font ──────────────────
MERGE_FIRST_N = 2   # dept/grand-total rows merge first N cols — exclude from width calc
col_w = []
for c in range(n_cols):
    # header width (bold, possibly multiline)
    w = multiline_w(wrapped_headers[c], font_bold)
    # data widths — skip merged rows for the first MERGE_FIRST_N columns
    for r_idx, row in enumerate(data_rows):
        is_merged_row = color_rows[r_idx][0] in ("#FFF2CC", "#D6E4F0")
        if is_merged_row and c < MERGE_FIRST_N:
            continue   # this cell will be merged — don't let it inflate column width
        is_bold = is_merged_row
        w = max(w, text_wh(str(row[c]), font_bold if is_bold else font)[0])
    col_w.append(w + 2 * PAD_X)

# ── Row heights ───────────────────────────────────────────────
line_h      = text_wh("Ag", font_bold)[1]
hdr_lines   = max(wh.count('\n') + 1 for wh in wrapped_headers)
TITLE_H     = line_h + 2 * PAD_Y + 8   # slightly taller for the title
HDR_H       = hdr_lines * line_h + 2 * PAD_Y
DATA_ROW_H  = line_h + 2 * PAD_Y

img_w = sum(col_w)
img_h = TITLE_H + HDR_H + n_rows * DATA_ROW_H

# ── Draw ─────────────────────────────────────────────────────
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

# Title row (full-width merged)
font_title = load_font(bold=True)
draw_cell(0, 0, img_w, TITLE_H, "#1F3864", "PA-wise Pending Opportunities Count", font_title, fg=(255, 255, 255))

# Column header row
x = 0
for c, hdr in enumerate(wrapped_headers):
    draw_cell(x, TITLE_H, col_w[c], HDR_H, "#4472C4", hdr, font_bold, fg=(255, 255, 255))
    x += col_w[c]

# Data rows
for r_idx, (row_vals, row_colors) in enumerate(zip(data_rows, color_rows)):
    y       = TITLE_H + HDR_H + r_idx * DATA_ROW_H
    bg0     = row_colors[0]
    is_dept = bg0 == "#FFF2CC"
    is_grand = bg0 == "#D6E4F0"
    is_bold = is_dept or is_grand
    fnt     = font_bold if is_bold else font
    x       = 0

    if is_dept or is_grand:
        # Merge first MERGE_FIRST_N columns into one wide cell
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

screenshot_path = outpath.replace('.xlsx', '_IPD_Assigned.png')
img.save(screenshot_path)
print(f"Screenshot saved to: {screenshot_path}")
