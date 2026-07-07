"""
Month-on-Month Patient Engagement Performance Report
Dec 2025 – Jun 2026 | Continental Pilot DB

One sheet, columns = months, rows = engagement metrics
(mirrors daily_analytics.py Patient Engagement Performance table structure)
"""

from datetime import date, datetime

import psycopg2
import psycopg2.extras
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PARMANAND_DB = dict(
    host='34.93.65.151',
    port=5432,
    database='parmanand',
    user='postgres',
    password=')IKS]x2fkTk7Uj6i',
)

# ── Constants ──────────────────────────────────────────────────────────────────

MONTHS = [
    (date(2025, 12, 1), date(2025, 12, 31), "Dec '25"),
    (date(2026,  1, 1), date(2026,  1, 31), "Jan '26"),
    (date(2026,  2, 1), date(2026,  2, 28), "Feb '26"),
    (date(2026,  3, 1), date(2026,  3, 31), "Mar '26"),
    (date(2026,  4, 1), date(2026,  4, 30), "Apr '26"),
    (date(2026,  5, 1), date(2026,  5, 31), "May '26"),
    (date(2026,  6, 1), date(2026,  6, 30), "Jun '26"),
]

ACTION_ORDER = [
    ('ip_admission',   'Admission'),
    ('procedure',      'Procedure'),
    ('follow_up',      'Follow Up'),
    ('lab_test',       'Lab Test'),
    ('radiology_test', 'Radiology'),
    ('vaccination',    'Vaccination'),
    ('obstetrics',     'Obstetrics'),
    ('physiotherapy',  'Physiotherapy'),
]

EXCLUDED_IDS = [
    'msyX8YtBvBeHsXqRWxGwOBx2rQU2',
    'SYSTEM_TRANSFERS_AGENT_001',
    'CdJs2fBjXkYaX1dE1yA4tDKypgN2',
]

# colours
C_DARK_BLUE  = '1F3864'
C_MID_BLUE   = '2E75B6'
C_LIGHT_BLUE = 'D6E4F5'
C_LIGHT_BLUE2= 'BDD7EE'
C_GREEN      = '70AD47'
C_LIGHT_GREEN= 'C6E0B4'
C_DARK_GREEN = '375623'
C_RED        = 'C00000'
C_ORANGE     = 'FFC000'
C_PEACH      = 'FCE4D6'
C_WHITE      = 'FFFFFF'
C_GRAY_LIGHT = 'F2F2F2'
C_GRAY       = 'D9D9D9'
C_YELLOW     = 'FFFF00'
C_BLACK      = '000000'


# ── DB ─────────────────────────────────────────────────────────────────────────

def get_conn():
    return psycopg2.connect(**PARMANAND_DB)


# ── Queries ────────────────────────────────────────────────────────────────────

TOPLINE_SQL = """
SELECT
    COUNT(DISTINCT ch.patient_id)                                               AS outreached,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' THEN ch.patient_id END) AS connected,
    COUNT(DISTINCT CASE WHEN ch.call_reason = 'visited'   THEN ch.patient_id END) AS completed,
    COUNT(DISTINCT CASE WHEN ch.call_reason = 'booking'   THEN ch.patient_id END) AS bookings,
    COUNT(DISTINCT CASE WHEN ch.call_reason IN ('not_interested','notinterested')
                        THEN ch.patient_id END)                                AS not_interested
FROM public.call_history ch
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %(start)s AND %(end)s
  AND ch.created_by_id != ALL(%(excl)s::text[])
"""

ACTION_SQL = """
SELECT
    va.action_type,
    COUNT(DISTINCT ch.patient_id)                                                        AS outreached,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected' THEN ch.patient_id END)        AS connected,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected'
                         AND va.workflow_status = 'visited'  THEN ch.patient_id END)     AS completed,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected'
                         AND va.workflow_status = 'booking'  THEN ch.patient_id END)     AS bookings,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected'
                         AND (va.workflow_status IN ('not_interested','notinterested')
                              OR va.workflow_secondary_status IN ('not_interested','notinterested'))
                        THEN ch.patient_id END)                                          AS not_interested,
    COUNT(DISTINCT CASE WHEN ch.call_status = 'connected'
                         AND va.workflow_status NOT IN ('visited','booking','not_interested','notinterested')
                         AND COALESCE(va.workflow_secondary_status,'') NOT IN ('not_interested','notinterested')
                        THEN ch.patient_id END)                                          AS follow_up
FROM public.call_history ch
JOIN LATERAL (
    SELECT jsonb_array_elements_text(ch.meta_data->'selected_actions') AS action_id
) sa ON ch.meta_data ? 'selected_actions'
JOIN public.visits_actions va ON va.id::text = sa.action_id
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN %(start)s AND %(end)s
  AND ch.created_by_id != ALL(%(excl)s::text[])
  AND va.action_type IS NOT NULL
GROUP BY va.action_type
"""


def fetch_month(conn, start, end):
    excl = EXCLUDED_IDS
    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        cur.execute(TOPLINE_SQL, {'start': start, 'end': end, 'excl': excl})
        top = cur.fetchone()
        cur.execute(ACTION_SQL,  {'start': start, 'end': end, 'excl': excl})
        actions = {r['action_type']: r for r in cur.fetchall()}
    return top, actions


def pct(num, denom):
    return round(num / denom * 100) if denom else 0


def care_impact(completed, bookings, connected):
    return round((completed + bookings) / connected * 100) if connected else 0


# ── Excel helpers ──────────────────────────────────────────────────────────────

def _border(color='B0B0B0'):
    s = Side(style='thin', color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _fill(hex_color):
    return PatternFill('solid', fgColor=hex_color)


def sc(cell, value=None, bg=None, fc=C_BLACK, bold=False,
       halign='center', valign='center', wrap=True, size=10, italic=False,
       border=True, num_fmt=None):
    """Style cell helper."""
    if value is not None:
        cell.value = value
    if bg:
        cell.fill = _fill(bg)
    cell.font = Font(name='Calibri', size=size, bold=bold, color=fc, italic=italic)
    cell.alignment = Alignment(horizontal=halign, vertical=valign, wrap_text=wrap)
    if border:
        cell.border = _border()
    if num_fmt:
        cell.number_format = num_fmt


# ── Build sheet ────────────────────────────────────────────────────────────────

def build_sheet(ws, month_data, present_actions):
    """
    Layout (rows):
      R1  : Title
      R2  : Sub-header (Generated)
      R3  : Column headers  (Metric | Dec '25 | Jan '26 | ... | Jun '26 | TOTAL)
      R4  : Unique Patient Outreach
      R5  : Patient Educated (Connected)  %
      R6  : Not Connected                 %
      R7  : ── separator ──
      R8  : [section] Connected Opportunities header
      R9  : Completed
      R10 : Bookings
      R11 : Care Impact Rate
      R12 : Follow Up (among connected)
      R13 : Not Interested
      R14 : ── separator ──
      R15 : Action-type header
      R16+: per-action block (Outreach / Connected / Completed / Bookings / Care Impact / Follow Up / NI)
      Rn  : Total Pending Opportunities  (skipped – not reliable across historical months)
    """

    n_months = len(MONTHS)
    # col layout: col1=metric label, col2..n_months+1=months, last=TOTAL
    LABEL_COL = 1
    MONTH_COLS = list(range(2, 2 + n_months))       # 2..8
    TOTAL_COL  = 2 + n_months                        # 9

    total_cols = TOTAL_COL

    # ── Row 1: Title ────────────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    sc(ws['A1'],
       value="Patient Engagement Performance — Month on Month (Dec 2025 – Jun 2026)",
       bg=C_DARK_BLUE, fc=C_WHITE, bold=True, size=13)
    ws.row_dimensions[1].height = 30

    # ── Row 2: Sub-header ───────────────────────────────────────────────────────
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
    sc(ws['A2'],
       value=f"Parmanand  |  Generated: {datetime.now().strftime('%d %b %Y %H:%M')}",
       bg=C_LIGHT_BLUE2, fc='595959', size=10, italic=True)
    ws.row_dimensions[2].height = 18

    # ── Row 3: Column headers ───────────────────────────────────────────────────
    sc(ws.cell(3, LABEL_COL), value="Metric", bg=C_MID_BLUE, fc=C_WHITE, bold=True, size=11)
    for i, (_, _, label) in enumerate(MONTHS):
        sc(ws.cell(3, MONTH_COLS[i]), value=label, bg=C_MID_BLUE, fc=C_WHITE, bold=True, size=11)
    sc(ws.cell(3, TOTAL_COL), value="Total", bg=C_DARK_BLUE, fc=C_WHITE, bold=True, size=11)
    ws.row_dimensions[3].height = 22

    # ── Helper: write a metric row ──────────────────────────────────────────────
    def row_values(month_key, action_key=None):
        """Return list of values for each month column, then total."""
        vals = []
        running = 0
        for md in month_data:
            top, actions = md
            if action_key is None:
                v = int(top.get(month_key, 0) or 0)
            else:
                v = int((actions.get(action_key) or {}).get(month_key, 0) or 0)
            vals.append(v)
            running += v
        vals.append(running)
        return vals

    def write_row(row_num, label, vals, bg, fc=C_BLACK, bold=False,
                  label_col_bg=None, fmt_fn=None):
        sc(ws.cell(row_num, LABEL_COL), value=label,
           bg=label_col_bg or bg, fc=fc, bold=bold, halign='left')
        for i, v in enumerate(vals[:-1]):
            display = fmt_fn(v) if fmt_fn else v
            sc(ws.cell(row_num, MONTH_COLS[i]), value=display,
               bg=bg, fc=fc, bold=bold)
        # Total col
        total_v = vals[-1]
        display_total = fmt_fn(total_v) if fmt_fn else total_v
        sc(ws.cell(row_num, TOTAL_COL), value=display_total,
           bg=C_DARK_BLUE if bg == C_MID_BLUE else bg,
           fc=C_WHITE if bg in (C_MID_BLUE, C_DARK_BLUE) else fc,
           bold=True)
        ws.row_dimensions[row_num].height = 18

    # ── Topline section ─────────────────────────────────────────────────────────
    row = 4

    # Outreach
    outreach_vals = row_values('outreached')
    write_row(row, "Unique Patient Outreach", outreach_vals,
              bg=C_GRAY_LIGHT, bold=True)
    row += 1

    # Connected
    connected_vals = row_values('connected')
    def connected_fmt(v): return v
    write_row(row, "Patient Educated (Connected)", connected_vals,
              bg=C_LIGHT_BLUE, bold=True)
    # Overlay % in same cells
    for i, (v, o) in enumerate(zip(connected_vals[:-1], outreach_vals[:-1])):
        p = pct(v, o)
        ws.cell(row, MONTH_COLS[i]).value = f"{v}  ({p}%)"
    total_conn = connected_vals[-1]; total_out = outreach_vals[-1]
    ws.cell(row, TOTAL_COL).value = f"{total_conn}  ({pct(total_conn, total_out)}%)"
    row += 1

    # Not Connected
    not_conn_vals = [o - c for o, c in zip(outreach_vals[:-1], connected_vals[:-1])]
    not_conn_vals.append(sum(not_conn_vals))
    write_row(row, "Not Connected", not_conn_vals, bg=C_PEACH)
    for i, (v, o) in enumerate(zip(not_conn_vals[:-1], outreach_vals[:-1])):
        p = pct(v, o)
        ws.cell(row, MONTH_COLS[i]).value = f"{v}  ({p}%)"
    nc_total = not_conn_vals[-1]
    ws.cell(row, TOTAL_COL).value = f"{nc_total}  ({pct(nc_total, total_out)}%)"
    row += 1

    # ── Separator ───────────────────────────────────────────────────────────────
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_cols)
    sc(ws['A' + str(row)], value="Connected Opportunities Breakup",
       bg=C_DARK_BLUE, fc=C_WHITE, bold=True, size=10)
    ws.row_dimensions[row].height = 16
    row += 1

    # Completed
    completed_vals = row_values('completed')
    write_row(row, "  Completed (Visited)", completed_vals, bg=C_LIGHT_GREEN, bold=False)
    row += 1

    # Bookings
    bookings_vals = row_values('bookings')
    write_row(row, "  Bookings", bookings_vals, bg=C_LIGHT_GREEN)
    row += 1

    # Care Impact Rate
    care_vals = []
    for md in month_data:
        top, _ = md
        c = int(top.get('connected', 0) or 0)
        comp = int(top.get('completed', 0) or 0)
        book = int(top.get('bookings', 0) or 0)
        care_vals.append(care_impact(comp, book, c))
    # total
    tc = total_conn
    tcomp = sum(row_values('completed')[:-1])
    tbook = sum(row_values('bookings')[:-1])
    care_vals.append(care_impact(tcomp, tbook, tc))
    write_row(row, "  Care Impact Rate", care_vals,
              bg=C_GREEN, fc=C_WHITE, bold=True,
              fmt_fn=lambda v: f"{v}%")
    row += 1

    # Follow Up (connected)
    follow_vals = row_values('not_interested')   # placeholder – compute follow_up below
    # follow_up = connected - completed - bookings - not_interested
    follow_up_vals = []
    for md in month_data:
        top, _ = md
        c    = int(top.get('connected', 0) or 0)
        comp = int(top.get('completed', 0) or 0)
        book = int(top.get('bookings', 0) or 0)
        ni   = int(top.get('not_interested', 0) or 0)
        follow_up_vals.append(max(0, c - comp - book - ni))
    follow_up_vals.append(sum(follow_up_vals))
    write_row(row, "  Follow Up", follow_up_vals, bg=C_LIGHT_BLUE2)
    row += 1

    # Not Interested
    ni_vals = row_values('not_interested')
    write_row(row, "  Not Interested", ni_vals,
              bg=C_RED, fc=C_WHITE, bold=True)
    row += 1

    # ── Per-action section ──────────────────────────────────────────────────────
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_cols)
    sc(ws['A' + str(row)], value="Action-Type Wise Breakup",
       bg=C_DARK_BLUE, fc=C_WHITE, bold=True, size=10)
    ws.row_dimensions[row].height = 16
    row += 1

    # Sub-header for action section
    sc(ws.cell(row, LABEL_COL), value="Action Type", bg=C_MID_BLUE, fc=C_WHITE, bold=True)
    for i, (_, __, label) in enumerate(MONTHS):
        sc(ws.cell(row, MONTH_COLS[i]), value=label, bg=C_MID_BLUE, fc=C_WHITE, bold=True)
    sc(ws.cell(row, TOTAL_COL), value="Total", bg=C_DARK_BLUE, fc=C_WHITE, bold=True)
    ws.row_dimensions[row].height = 20
    row += 1

    for action_key, action_label in ACTION_ORDER:
        # check if this action appears in any month
        has_data = any(
            (md[1].get(action_key) is not None)
            for md in month_data
        )
        if not has_data:
            continue

        # Action header row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_cols)
        sc(ws['A' + str(row)], value=f"▸  {action_label}",
           bg=C_LIGHT_BLUE2, fc=C_DARK_BLUE, bold=True, halign='left')
        ws.row_dimensions[row].height = 18
        row += 1

        def av(key):
            vals = []
            for md in month_data:
                _, actions = md
                v = int((actions.get(action_key) or {}).get(key, 0) or 0)
                vals.append(v)
            vals.append(sum(vals))
            return vals

        # Outreach
        a_out = av('outreached')
        write_row(row, "  Unique Outreach", a_out, bg=C_GRAY_LIGHT)
        row += 1

        # Connected
        a_conn = av('connected')
        write_row(row, "  Connected", a_conn, bg=C_LIGHT_BLUE)
        for i, (v, o) in enumerate(zip(a_conn[:-1], a_out[:-1])):
            ws.cell(row, MONTH_COLS[i]).value = f"{v}  ({pct(v, o)}%)"
        ws.cell(row, TOTAL_COL).value = f"{a_conn[-1]}  ({pct(a_conn[-1], a_out[-1])}%)"
        row += 1

        # Completed
        a_comp = av('completed')
        write_row(row, "  Completed", a_comp, bg=C_LIGHT_GREEN)
        row += 1

        # Bookings
        a_book = av('bookings')
        write_row(row, "  Bookings", a_book, bg=C_LIGHT_GREEN)
        row += 1

        # Care Impact
        a_care = []
        for i, md in enumerate(month_data):
            c = a_conn[i]; comp = a_comp[i]; book = a_book[i]
            a_care.append(care_impact(comp, book, c))
        tc_a = a_conn[-1]; tcomp_a = a_comp[-1]; tbook_a = a_book[-1]
        a_care.append(care_impact(tcomp_a, tbook_a, tc_a))
        write_row(row, "  Care Impact Rate", a_care,
                  bg=C_GREEN, fc=C_WHITE, bold=True,
                  fmt_fn=lambda v: f"{v}%")
        row += 1

        # Follow Up
        a_fu = av('follow_up')
        write_row(row, "  Follow Up", a_fu, bg=C_LIGHT_BLUE2)
        row += 1

        # Not Interested
        a_ni = av('not_interested')
        write_row(row, "  Not Interested", a_ni, bg=C_PEACH)
        row += 1

    # ── Column widths ───────────────────────────────────────────────────────────
    ws.column_dimensions[get_column_letter(LABEL_COL)].width = 32
    for mc in MONTH_COLS:
        ws.column_dimensions[get_column_letter(mc)].width = 16
    ws.column_dimensions[get_column_letter(TOTAL_COL)].width = 18

    ws.freeze_panes = 'B4'
    print(f"Sheet built: {row - 1} rows written.")


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    print("Connecting to DB…")
    conn = get_conn()

    month_data = []
    try:
        for start, end, label in MONTHS:
            print(f"  Fetching {label}…", end=' ', flush=True)
            top, actions = fetch_month(conn, start, end)
            month_data.append((top, actions))
            print(f"outreach={top['outreached']}  connected={top['connected']}")
    finally:
        conn.close()

    # which action types are actually present
    present = set()
    for _, actions in month_data:
        present.update(actions.keys())

    wb = Workbook()
    ws = wb.active
    ws.title = "MoM Engagement"

    build_sheet(ws, month_data, present)

    out = f"Parmanand_MoM_{datetime.now().strftime('%d-%b-%Y_%H%M%S')}.xlsx"
    wb.save(out)
    print(f"\nSaved: {out}")


if __name__ == '__main__':
    main()
