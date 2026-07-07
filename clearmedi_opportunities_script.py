# clearmedi_opportunities_script.py
#
# Center-wise (and IHO-wise) OPPORTUNITY report for Clearmedi.
#
# For each center / journey it reports, over a reporting window:
#   - Total Opportunities (Uploaded) : all active patients (all-time backlog)
#   - Uploaded (in window)           : patients created_at within the window
#   - Pending Opportunities (New/New): active patients still in status=New / secondary_status=New
#   - Worked Opportunities           : Total Opportunities - Pending
#   - % Achieved (Worked / Total)    : share of opportunities that have been worked
#
# Structure, styling and IHO mapping mirror clearmedi_script.py.

import os
import json
import logging
from datetime import datetime
import pandas as pd
import pymongo
from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

logger = logging.getLogger(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUTPUT_DIR = os.path.join(BASE_DIR, "Files")

# -------------------------
# Config helpers (mirrors clearmedi_script.py)
# -------------------------
def get_output_dir(output_dir=None):
    return output_dir or os.environ.get("CLEARMEDI_OUTPUT_DIR") or DEFAULT_OUTPUT_DIR


# -------------------------
# Metrics
# -------------------------
METRIC_HEADERS = [
    'Total Opportunities \n (Uploaded)',
    'Uploaded (in period)',
    'Pending Opportunities \n (New/New)',
    'Worked Opportunities',
    '% Achieved \n (Worked / Total)',
]

# Row indices
ROW_TOTAL_OPP   = 0
ROW_UPLOADED    = 1
ROW_PENDING     = 2
ROW_WORKED      = 3
ROW_ACHIEVED    = 4

NUMERIC_ROWS = {0, 1, 2, 3}
PCT_ROWS = {4}


def safe_pct(numer, denom):
    if denom:
        return f"{int(round((numer * 100) / denom))}%"
    return "0%"


# -------------------------
# Data fetch — opportunity counts per center, per journey
# -------------------------
def get_opportunity_counts(db, start_dt, end_dt):
    """
    Return, per journey, per center, the four base counts:
      total_opp  : is_active=True                         (all-time active backlog)
      uploaded   : created_at within [start_dt, end_dt]   (datasets uploaded in the window)
      pending    : is_active=True, status='New', secondary_status='New'
      worked     : total_opp - pending
    Returns: {journey: {center: {'total_opp':..,'uploaded':..,'pending':..,'worked':..}}}
    """
    result = {'camp': {}, 'ip': {}}

    def _bump(journey, center, key, n=1):
        center = str(center or '').strip()
        if not center:
            return
        d = result[journey].setdefault(center, {'total_opp': 0, 'uploaded': 0, 'pending': 0, 'worked': 0})
        d[key] += n

    for journey in ('camp', 'ip'):
        # Total opportunities (all active) — grouped in Mongo for speed
        for r in db['patients'].aggregate([
            {'$match': {'journey': journey, 'is_active': True}},
            {'$group': {'_id': '$center', 'n': {'$sum': 1}}},
        ]):
            _bump(journey, r['_id'], 'total_opp', r['n'])

        # Uploaded in window
        for r in db['patients'].aggregate([
            {'$match': {'journey': journey,
                        'created_at': {'$gte': start_dt, '$lte': end_dt}}},
            {'$group': {'_id': '$center', 'n': {'$sum': 1}}},
        ]):
            _bump(journey, r['_id'], 'uploaded', r['n'])

        # Pending (New / New)
        for r in db['patients'].aggregate([
            {'$match': {'journey': journey, 'is_active': True,
                        'status': 'New', 'secondary_status': 'New'}},
            {'$group': {'_id': '$center', 'n': {'$sum': 1}}},
        ]):
            _bump(journey, r['_id'], 'pending', r['n'])

    # Derive worked
    for journey in ('camp', 'ip'):
        for center, d in result[journey].items():
            d['worked'] = d['total_opp'] - d['pending']

    return result


def _metric_list(counts):
    """Turn a {'total_opp','uploaded','pending','worked'} dict into the METRIC_HEADERS-ordered list."""
    total = counts.get('total_opp', 0)
    uploaded = counts.get('uploaded', 0)
    pending = counts.get('pending', 0)
    worked = counts.get('worked', total - pending)
    return [
        total,
        uploaded,
        pending,
        worked,
        safe_pct(worked, total),
    ]


def _sum_counts(list_of_counts):
    agg = {'total_opp': 0, 'uploaded': 0, 'pending': 0, 'worked': 0}
    for c in list_of_counts:
        for k in agg:
            agg[k] += c.get(k, 0)
    return agg


def build_center_df(journey_counts, centers):
    """journey_counts: {center: counts}. centers: ordered center list.
    Returns DataFrame: Metrics + one column per center + Total."""
    data = {'Metrics': METRIC_HEADERS}
    for c in centers:
        data[c] = _metric_list(journey_counts.get(c, {}))
    total_counts = _sum_counts([journey_counts.get(c, {}) for c in centers])
    data['Total'] = _metric_list(total_counts)
    cols = ['Metrics'] + list(centers) + ['Total']
    return pd.DataFrame(data, columns=cols)


# -------------------------
# IHO roll-up (mirrors clearmedi_script.py mapping; Sushmita renamed to Yamuna)
# -------------------------
IHO_ORDER = ['Yamuna', 'Anjana', 'Anushka', 'Sharon', 'Lovely']
IHO_SOURCE_CENTERS = {
    'Yamuna':  ['CMMH', 'CMRH'],
    'Anjana':  ['CBMH'],
    'Anushka': ['CDMH'],
    'Sharon':  ['Gwalior'],
    'Lovely':  ['PCMH'],
}


def _combine_journeys_for_centers(camp_counts, ip_counts, center_names):
    """Sum raw counts across camp+ip for the given source centers."""
    picks = []
    for name in center_names:
        picks.append(camp_counts.get(name, {}))
        picks.append(ip_counts.get(name, {}))
    return _sum_counts(picks)


def build_iho_df(camp_counts, ip_counts):
    """IHO-wise combined (Camp + PDCM) opportunity table."""
    data = {'Metrics': METRIC_HEADERS}
    for iho in IHO_ORDER:
        combined = _combine_journeys_for_centers(camp_counts, ip_counts, IHO_SOURCE_CENTERS[iho])
        data[iho] = _metric_list(combined)
    all_sources = [c for iho in IHO_ORDER for c in IHO_SOURCE_CENTERS[iho]]
    total = _combine_journeys_for_centers(camp_counts, ip_counts, all_sources)
    data['Total'] = _metric_list(total)
    cols = ['Metrics'] + IHO_ORDER + ['Total']
    return pd.DataFrame(data, columns=cols)


# -------------------------
# Excel styling (mirrors clearmedi_script.py write_and_style_table)
# -------------------------
def write_and_style_table(ws, df_out, today, section_label, start_row,
                          start_date=None, end_date=None):
    """Write a single-section table (Metrics | <centers...> | Total)."""
    start_col = 3  # Column C
    n_cols = df_out.shape[1]

    if start_date is not None and end_date is not None and start_date != end_date:
        date_label = f"{start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')}"
    else:
        date_label = today.strftime('%d-%b-%Y')
    header_title = f"{section_label} - {date_label}"

    title_row = start_row
    group_header_row = start_row + 1
    subheader_row = start_row + 2
    data_start_row = start_row + 3

    title_fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
    group_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    metrics_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")
    subheader_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")
    total_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000'),
    )

    # 1. TITLE ROW
    ws.merge_cells(start_row=title_row, start_column=start_col,
                   end_row=title_row, end_column=start_col + n_cols - 1)
    tcell = ws.cell(row=title_row, column=start_col)
    tcell.value = header_title
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    tcell.font = Font(bold=True, color="FFFFFF", size=12)
    tcell.fill = title_fill
    tcell.border = border
    ws.row_dimensions[title_row].height = 24
    for c in range(start_col, start_col + n_cols):
        cell = ws.cell(row=title_row, column=c)
        cell.fill = title_fill
        cell.border = border

    # 2. GROUP HEADER ROW — Metrics (merged down) | <section spanning centers>
    ws.merge_cells(start_row=group_header_row, start_column=start_col,
                   end_row=subheader_row, end_column=start_col)
    mcell = ws.cell(row=group_header_row, column=start_col)
    mcell.value = "Metrics"
    mcell.alignment = Alignment(horizontal="center", vertical="center")
    mcell.font = Font(bold=True, color="FFFFFF")
    mcell.fill = group_fill
    mcell.border = border

    sec_start = start_col + 1
    sec_end = start_col + n_cols - 1
    ws.merge_cells(start_row=group_header_row, start_column=sec_start,
                   end_row=group_header_row, end_column=sec_end)
    scell = ws.cell(row=group_header_row, column=sec_start)
    scell.value = section_label.replace(' Opportunity Report', '')
    scell.alignment = Alignment(horizontal="center", vertical="center")
    scell.font = Font(bold=True, color="FFFFFF")
    scell.fill = group_fill
    scell.border = border
    for c in range(sec_start, sec_end + 1):
        cell = ws.cell(row=group_header_row, column=c)
        cell.fill = group_fill
        cell.border = border

    # 3. SUBHEADER ROW — center/IHO names
    for col_idx, col_name in enumerate(df_out.columns):
        if col_idx == 0:
            continue
        cell = ws.cell(row=subheader_row, column=start_col + col_idx)
        display_name = str(col_name).replace('\n', '')
        if display_name == 'Gwalior':
            display_name = 'CPMH'
        cell.value = display_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(bold=True)
        cell.border = border
        cell.fill = total_fill if display_name == 'Total' else subheader_fill

    # 4. DATA ROWS
    for row_idx, row_data in enumerate(df_out.values):
        excel_row = data_start_row + row_idx
        for col_idx, value in enumerate(row_data):
            cell = ws.cell(row=excel_row, column=start_col + col_idx)
            cell.value = value
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
            if col_idx == 0:
                cell.fill = metrics_fill
            elif col_idx == n_cols - 1:  # Total column
                cell.fill = total_fill
                cell.font = Font(bold=True)

    # Column widths
    ws.column_dimensions[chr(ord('A') + start_col - 1)].width = 32
    for i in range(1, n_cols):
        ws.column_dimensions[chr(ord('A') + start_col + i - 1)].width = 13

    # Return the row after the table's last data row
    return data_start_row + len(df_out)


# -------------------------
# Main report
# -------------------------
def create_opportunity_report(uri, today=None, output_dir=None,
                              start_date=None, end_date=None):
    """
    Generate the Clearmedi opportunity report.

    Pass either `today` (window becomes [first-of-month .. today]),
    or `start_date` and `end_date` (explicit window).
    """
    if start_date is not None and end_date is not None:
        start_dt = start_date if isinstance(start_date, datetime) else datetime.combine(start_date, datetime.min.time())
        end_dt = end_date if isinstance(end_date, datetime) else datetime.combine(end_date, datetime.max.time())
        if end_dt < start_dt:
            raise ValueError("end_date must be on or after start_date")
        today = end_dt
    else:
        if today is None:
            today = datetime.today()
        start_dt = today.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
        end_dt = today

    # Normalise window bounds to full days
    start_dt = datetime.combine(start_dt.date(), datetime.min.time())
    end_dt = datetime.combine(end_dt.date(), datetime.max.time())

    client = pymongo.MongoClient(uri, tlsAllowInvalidCertificates=True)
    db = client['clear_medi_prod']

    counts = get_opportunity_counts(db, start_dt, end_dt)

    # All-time distinct centers per journey so 0-value centers still appear
    camp_centers = sorted({
        str(c).strip() for c in db['patients'].distinct('center', {'journey': 'camp'})
        if c and str(c).strip()
    })
    ip_centers = sorted({
        str(c).strip() for c in db['patients'].distinct('center', {'journey': 'ip'})
        if c and str(c).strip()
    })
    client.close()

    camp_df = build_center_df(counts['camp'], camp_centers)
    ip_df = build_center_df(counts['ip'], ip_centers)
    iho_df = build_iho_df(counts['camp'], counts['ip'])

    start_d = start_dt.date()
    end_d = end_dt.date()

    outdir = get_output_dir(output_dir)
    os.makedirs(outdir, exist_ok=True)
    if start_d == end_d:
        file_path = f"{outdir}/Clearmedi_Opportunity_report_{end_dt:%d_%b_%Y}.xlsx"
    else:
        file_path = f"{outdir}/Clearmedi_Opportunity_report_{start_dt:%d_%b_%Y}_to_{end_dt:%d_%b_%Y}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Opportunities"

    spacing = 3
    row = 3
    row = write_and_style_table(ws, camp_df, today, "Camp Opportunity Report",
                                start_row=row, start_date=start_d, end_date=end_d)
    row += spacing
    row = write_and_style_table(ws, ip_df, today, "Post-Discharge (PDCM) Opportunity Report",
                                start_row=row, start_date=start_d, end_date=end_d)
    row += spacing
    row = write_and_style_table(ws, iho_df, today, "IHO-wise Opportunity Report",
                                start_row=row, start_date=start_d, end_date=end_d)

    wb.save(file_path)
    wb.close()
    return file_path


# -------------------------
# Example usage
# -------------------------
if __name__ == "__main__":
    start_input = input("Enter START date (DD/MM/YYYY) or press Enter for today: ").strip()
    end_input = input("Enter END date (DD/MM/YYYY) or press Enter to use START date: ").strip()

    if start_input:
        start_dt = datetime.strptime(start_input, "%d/%m/%Y")
    else:
        start_dt = datetime.today()
    if end_input:
        end_dt = datetime.strptime(end_input, "%d/%m/%Y")
    else:
        end_dt = start_dt
    if end_dt < start_dt:
        raise SystemExit("END date must be on or after START date.")

    print(f"Generating opportunity report for {start_dt:%d-%b-%Y} to {end_dt:%d-%b-%Y} ...")
    path = create_opportunity_report(
        "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0",
        start_date=start_dt,
        end_date=end_dt,
    )
    print("Report saved to:", path)
