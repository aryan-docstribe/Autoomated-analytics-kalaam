# clearmedi_deck.py
import os
import json
import logging
import calendar
from datetime import datetime
import pandas as pd
import pymongo
from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUTPUT_DIR = os.path.join(BASE_DIR, "Files")

MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
               'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
MONTH_FULL_NAMES = ['January', 'February', 'March', 'April', 'May', 'June',
                    'July', 'August', 'September', 'October', 'November', 'December']

# -------------------------
# Config helpers
# -------------------------
def load_config(config_path: str = None, config_dict: dict = None):
    if config_dict:
        cfg = config_dict
    elif config_path:
        with open(config_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
    else:
        cfg = {}

    active_units = cfg.get("active_units", [])
    journeys = cfg.get("journeys", {})

    def dedup(seq):
        seen, out = set(), []
        for x in seq:
            if x not in seen:
                seen.add(x)
                out.append(x)
        return out

    camp_units = dedup(journeys.get("camp", active_units))
    ip_units   = dedup(journeys.get("ip",   active_units))
    return {"camp_units": camp_units, "ip_units": ip_units}


def get_output_dir(output_dir=None):
    return output_dir or os.environ.get("CLEARMEDI_OUTPUT_DIR") or DEFAULT_OUTPUT_DIR


def derive_units_from_data(df: pd.DataFrame):
    if df.empty:
        return {"camp_units": [], "ip_units": []}

    def unique_sorted_centers(journey_name):
        centers = (
            df.loc[df["Journey"] == journey_name, "Center"]
            .dropna()
            .astype(str)
            .str.strip()
        )
        centers = centers[centers != ""]
        return sorted(centers.unique().tolist())

    return {
        "camp_units": unique_sorted_centers("camp"),
        "ip_units": unique_sorted_centers("ip")
    }


# -------------------------
# Metrics (new format matching Outreach Performance Report)
# -------------------------
METRIC_HEADERS = [
    'Total Call Attempts',
    'Unique Patients Outreached',
    'Connected Calls',
    'Patients Educated (Unique Connected)',
    'Connectivity %',
    'Appointments',
    'Visits',
    'Conversion %'
]

# Row indices
IDX_TOTAL_ATTEMPTS = 0
IDX_UNIQUE_OUTREACHED = 1
IDX_CONNECTED_CALLS = 2
IDX_PATIENTS_EDUCATED = 3
IDX_CONNECTIVITY_PCT = 4
IDX_APPOINTMENTS = 5
IDX_VISITS = 6
IDX_CONVERSION_PCT = 7

NUMERIC_ROWS = {0, 1, 2, 3, 5, 6}
PCT_ROWS = {4, 7}


def safe_pct(numer, denom):
    if denom:
        return f"{int(round((numer * 100) / denom))}%"
    return "0%"


def _compute_core(df_slice: pd.DataFrame):
    """Given a df slice (already masked), compute the 7 metric values."""
    total_attempts = len(df_slice)
    unique_outreached = df_slice['Patient ID'].nunique()
    connected_calls = len(df_slice[df_slice['Call Status'] == 'Connected'])
    patients_educated = df_slice.loc[df_slice['Call Status'] == 'Connected', 'Patient ID'].nunique()
    appointments = len(df_slice[df_slice['Call Reason'] == 'Appointment'])
    visits = df_slice.loc[df_slice['Call Reason'] == 'Visited', 'Patient ID'].nunique()
    # Conversion % = Appointments / Patients Educated (Unique Connected)
    conversion_pct = safe_pct(appointments, patients_educated)
    # Connectivity % = Patients Educated (Unique Connected) / Unique Patients Outreached
    connectivity_pct = safe_pct(patients_educated, unique_outreached)

    return [
        total_attempts,
        unique_outreached,
        connected_calls,
        patients_educated,
        connectivity_pct,
        appointments,
        visits,
        conversion_pct
    ]


def compute_center_metrics_month(df: pd.DataFrame, center: str, month_num: int, year: int):
    month_mask = (df['Call Date'].dt.month == month_num) & (df['Call Date'].dt.year == year)
    if center is not None:
        base_mask = month_mask & (df['Center'] == center)
    else:
        base_mask = month_mask
    return _compute_core(df.loc[base_mask])


def compute_block_month(df: pd.DataFrame, centers: list, month_num: int, year: int):
    cols = list(centers) + ['Total']
    out = {c: compute_center_metrics_month(df, c, month_num, year) for c in centers}
    out['Total'] = compute_center_metrics_month(df, None, month_num, year)
    return cols, out


def compute_center_metrics_range(df: pd.DataFrame, center: str, year: int, month_num: int, start_day: int, end_day: int):
    dt = df['Call Date']
    range_mask = (
        (dt.dt.year == year) &
        (dt.dt.month == month_num) &
        (dt.dt.day >= start_day) &
        (dt.dt.day <= end_day)
    )
    if center is not None:
        base_mask = range_mask & (df['Center'] == center)
    else:
        base_mask = range_mask
    return _compute_core(df.loc[base_mask])


def compute_block_range(df: pd.DataFrame, centers: list, year: int, month_num: int, start_day: int, end_day: int):
    cols = list(centers) + ['Total']
    out = {c: compute_center_metrics_range(df, c, year, month_num, start_day, end_day) for c in centers}
    out['Total'] = compute_center_metrics_range(df, None, year, month_num, start_day, end_day)
    return cols, out


def _iter_month_slices(start_date, end_date):
    """Yield (year, month, start_day, end_day) for each calendar month
    touched by [start_date, end_date]. Same slicing the MoM loop uses."""
    sd = start_date.date() if isinstance(start_date, datetime) else start_date
    ed = end_date.date()   if isinstance(end_date,   datetime) else end_date
    y, mo = sd.year, sd.month
    while (y, mo) <= (ed.year, ed.month):
        last_day = calendar.monthrange(y, mo)[1]
        s_day = sd.day if (y, mo) == (sd.year, sd.month) else 1
        e_day = ed.day if (y, mo) == (ed.year, ed.month) else last_day
        yield y, mo, s_day, e_day
        if mo == 12:
            y, mo = y + 1, 1
        else:
            mo += 1


def compute_center_metrics_full_range(df: pd.DataFrame, center, start_date, end_date):
    """Aggregate per-center metrics across the full date range as the SUM of
    per-month metrics (matches the MoM blocks). % rows are recomputed from
    the summed counts."""
    totals = [0] * len(METRIC_HEADERS)
    for y, mo, s_day, e_day in _iter_month_slices(start_date, end_date):
        monthly = compute_center_metrics_range(df, center, y, mo, s_day, e_day)
        for idx in NUMERIC_ROWS:
            totals[idx] += monthly[idx]
    totals[IDX_CONVERSION_PCT] = safe_pct(
        totals[IDX_APPOINTMENTS],
        totals[IDX_PATIENTS_EDUCATED]
    )
    totals[IDX_CONNECTIVITY_PCT] = safe_pct(
        totals[IDX_PATIENTS_EDUCATED],
        totals[IDX_UNIQUE_OUTREACHED]
    )
    return totals


def compute_block_full_range(df: pd.DataFrame, centers: list, start_date, end_date):
    cols = list(centers) + ['Total']
    out = {c: compute_center_metrics_full_range(df, c, start_date, end_date) for c in centers}
    out['Total'] = compute_center_metrics_full_range(df, None, start_date, end_date)
    return cols, out


# -------------------------
# IHO Table (Camps + Post-Discharge combined)
# -------------------------
def create_iho_table(center_df):
    center_mapping = {
        'CBMH': 'Anjana',
        'CDMH': 'Anushka',
        'Gwalior': 'Sharon',
        'PCMH': 'Lovely'
    }

    def _default_metric_values():
        vals = []
        for idx in range(len(METRIC_HEADERS)):
            vals.append(0 if idx in NUMERIC_ROWS else "0%")
        return vals

    def _get_vals(col_name):
        if col_name in center_df.columns:
            return center_df[col_name].tolist()
        return _default_metric_values()

    def _recompute_pct(combined):
        # Conversion % = Appointments / Patients Educated (Unique Connected)
        combined[IDX_CONVERSION_PCT] = safe_pct(
            combined[IDX_APPOINTMENTS],
            combined[IDX_PATIENTS_EDUCATED]
        )
        # Connectivity % = Patients Educated (Unique Connected) / Unique Patients Outreached
        combined[IDX_CONNECTIVITY_PCT] = safe_pct(
            combined[IDX_PATIENTS_EDUCATED],
            combined[IDX_UNIQUE_OUTREACHED]
        )
        return combined

    iho_data = {'Metrics': METRIC_HEADERS}

    for center in ['Sushmita', 'Anjana', 'Anushka', 'Sharon', 'Lovely', 'Total']:
        if center == 'Sushmita':
            cmmh_camp = _get_vals('CMMH')
            cmrh_camp = _get_vals('CMRH')
            cmmh_pd = _get_vals('\nCMMH')
            cmrh_pd = _get_vals('\nCMRH')

            combined = []
            for i in range(len(METRIC_HEADERS)):
                if i in NUMERIC_ROWS:
                    combined.append(cmmh_camp[i] + cmrh_camp[i] + cmmh_pd[i] + cmrh_pd[i])
                else:
                    combined.append("0%")  # placeholder, recomputed below
            iho_data[center] = _recompute_pct(combined)

        elif center == 'Total':
            camp_total = _get_vals('Total')
            pd_total = _get_vals('\nTotal')

            combined = []
            for i in range(len(METRIC_HEADERS)):
                if i in NUMERIC_ROWS:
                    combined.append(camp_total[i] + pd_total[i])
                else:
                    combined.append("0%")
            iho_data[center] = _recompute_pct(combined)

        else:
            original_name = [k for k, v in center_mapping.items() if v == center][0]
            camp_vals = _get_vals(original_name)
            pd_vals = _get_vals(f'\n{original_name}')

            combined = []
            for i in range(len(METRIC_HEADERS)):
                if i in NUMERIC_ROWS:
                    combined.append(camp_vals[i] + pd_vals[i])
                else:
                    combined.append("0%")
            iho_data[center] = _recompute_pct(combined)

    iho_cols = ['Metrics', 'Sushmita', 'Anjana', 'Anushka', 'Sharon', 'Lovely', 'Total']
    return pd.DataFrame(iho_data, columns=iho_cols)


# -------------------------
# Excel styling
# -------------------------
def write_and_style_table(ws, df_out, month_label, n_camp_cols, n_pdcm_cols, start_row, table_num=1):
    start_col = 3  # Column C
    n_cols = df_out.shape[1]

    if table_num == 1:
        header_title = f"{month_label} Outreach Performance Report"
    else:
        header_title = f"{month_label} IHO-wise Outreach Performance Report"

    title_row = start_row
    group_header_row = start_row + 1
    subheader_row = start_row + 2
    data_start_row = start_row + 3

    title_fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
    group_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    metrics_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")
    subheader_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")
    total_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    conversion_fill = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")

    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    # Title row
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

    # Group header row
    if table_num == 1:
        ws.merge_cells(start_row=group_header_row, start_column=start_col,
                       end_row=subheader_row, end_column=start_col)
        mcell = ws.cell(row=group_header_row, column=start_col)
        mcell.value = "Metrics"
        mcell.alignment = Alignment(horizontal="center", vertical="center")
        mcell.font = Font(bold=True, color="FFFFFF")
        mcell.fill = group_fill
        mcell.border = border

        # Post-Discharge first (matches screenshot)
        pdcm_start_col = start_col + 1
        pdcm_end_col = pdcm_start_col + n_pdcm_cols - 1
        ws.merge_cells(start_row=group_header_row, start_column=pdcm_start_col,
                       end_row=group_header_row, end_column=pdcm_end_col)
        pcell = ws.cell(row=group_header_row, column=pdcm_start_col)
        pcell.value = "Post Discharge"
        pcell.alignment = Alignment(horizontal="center", vertical="center")
        pcell.font = Font(bold=True, color="FFFFFF")
        pcell.fill = group_fill
        pcell.border = border

        # Camps second
        camp_start_col = pdcm_end_col + 1
        camp_end_col = camp_start_col + n_camp_cols - 1
        ws.merge_cells(start_row=group_header_row, start_column=camp_start_col,
                       end_row=group_header_row, end_column=camp_end_col)
        ccell = ws.cell(row=group_header_row, column=camp_start_col)
        ccell.value = "Camps"
        ccell.alignment = Alignment(horizontal="center", vertical="center")
        ccell.font = Font(bold=True, color="FFFFFF")
        ccell.fill = group_fill
        ccell.border = border
    else:
        ws.merge_cells(start_row=group_header_row, start_column=start_col,
                       end_row=subheader_row, end_column=start_col)
        mcell = ws.cell(row=group_header_row, column=start_col)
        mcell.value = "Metrics"
        mcell.alignment = Alignment(horizontal="center", vertical="center")
        mcell.font = Font(bold=True, color="FFFFFF")
        mcell.fill = group_fill
        mcell.border = border

        combined_start_col = start_col + 1
        combined_end_col = start_col + n_cols - 1
        ws.merge_cells(start_row=group_header_row, start_column=combined_start_col,
                       end_row=group_header_row, end_column=combined_end_col)
        ccell = ws.cell(row=group_header_row, column=combined_start_col)
        ccell.value = "Camps + Post-Discharge"
        ccell.alignment = Alignment(horizontal="center", vertical="center")
        ccell.font = Font(bold=True, color="FFFFFF")
        ccell.fill = group_fill
        ccell.border = border

    for c in range(start_col, start_col + n_cols):
        cell = ws.cell(row=group_header_row, column=c)
        cell.fill = group_fill
        cell.border = border

    # Subheader row
    for col_idx, col_name in enumerate(df_out.columns):
        if col_idx == 0:
            continue
        cell = ws.cell(row=subheader_row, column=start_col + col_idx)
        display_name = col_name.replace('\n', '')
        cell.value = display_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(bold=True)
        cell.border = border
        if display_name == 'Total':
            cell.fill = total_fill
        else:
            cell.fill = subheader_fill

    # Data rows
    # For table 1: Post-Discharge Total is at col_idx = n_pdcm_cols ; Camps Total is at col_idx = n_pdcm_cols + n_camp_cols
    for row_idx, row_data in enumerate(df_out.values):
        excel_row = data_start_row + row_idx
        is_conversion_row = (row_idx == IDX_CONVERSION_PCT)
        is_connectivity_row = (row_idx == IDX_CONNECTIVITY_PCT)
        for col_idx, value in enumerate(row_data):
            cell = ws.cell(row=excel_row, column=start_col + col_idx)
            cell.value = value
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

            if col_idx == 0:
                # Metrics name column
                if is_conversion_row:
                    cell.fill = conversion_fill
                    cell.font = Font(bold=True)
                elif is_connectivity_row:
                    cell.fill = total_fill
                    cell.font = Font(bold=True)
                else:
                    cell.fill = metrics_fill
            else:
                is_total_col = False
                if table_num == 1 and (col_idx == n_pdcm_cols or col_idx == n_pdcm_cols + n_camp_cols):
                    is_total_col = True
                elif table_num == 2 and col_idx == n_cols - 1:
                    is_total_col = True

                if is_conversion_row:
                    cell.fill = conversion_fill
                    cell.font = Font(bold=True, color="1F4E1A")
                elif is_connectivity_row:
                    cell.fill = total_fill
                    cell.font = Font(bold=True)
                elif is_total_col:
                    cell.fill = total_fill
                    cell.font = Font(bold=True)

    ws.column_dimensions[get_column_letter(start_col)].width = 35
    for i in range(1, n_cols):
        ws.column_dimensions[get_column_letter(start_col + i)].width = 14


# -------------------------
# Build month block (center-wise + IHO-wise DataFrames)
# -------------------------
def build_month_block(df: pd.DataFrame, camp_units, ip_units, month_num, year):
    df_camp = df[df['Journey'] == 'camp'].copy()
    df_pdcm = df[df['Journey'] == 'ip'].copy()

    camp_cols, camp_metrics = compute_block_month(df_camp, camp_units, month_num, year)
    pdcm_cols_raw, pdcm_metrics = compute_block_month(df_pdcm, ip_units, month_num, year)

    # PDCM comes first — prefix with \n to make column names unique from Camp cols
    pdcm_cols = [f"\n{c}" for c in pdcm_cols_raw]

    all_columns = ['Metrics'] + pdcm_cols + camp_cols
    data_dict = {'Metrics': METRIC_HEADERS}
    for raw_name, disp_name in zip(pdcm_cols_raw, pdcm_cols):
        data_dict[disp_name] = pdcm_metrics[raw_name]
    for c in camp_cols:
        data_dict[c] = camp_metrics[c]

    center_df = pd.DataFrame(data_dict, columns=all_columns)
    iho_df = create_iho_table(center_df)
    return center_df, iho_df, len(camp_cols), len(pdcm_cols)


def build_month_block_range(df: pd.DataFrame, camp_units, ip_units, year, month_num, start_day, end_day):
    """Same as build_month_block but limited to a day-range within the month."""
    df_camp = df[df['Journey'] == 'camp'].copy()
    df_pdcm = df[df['Journey'] == 'ip'].copy()

    camp_cols, camp_metrics = compute_block_range(df_camp, camp_units, year, month_num, start_day, end_day)
    pdcm_cols_raw, pdcm_metrics = compute_block_range(df_pdcm, ip_units, year, month_num, start_day, end_day)

    pdcm_cols = [f"\n{c}" for c in pdcm_cols_raw]

    all_columns = ['Metrics'] + pdcm_cols + camp_cols
    data_dict = {'Metrics': METRIC_HEADERS}
    for raw_name, disp_name in zip(pdcm_cols_raw, pdcm_cols):
        data_dict[disp_name] = pdcm_metrics[raw_name]
    for c in camp_cols:
        data_dict[c] = camp_metrics[c]

    center_df = pd.DataFrame(data_dict, columns=all_columns)
    iho_df = create_iho_table(center_df)
    return center_df, iho_df, len(camp_cols), len(pdcm_cols)


def build_full_range_block(df: pd.DataFrame, camp_units, ip_units, start_date, end_date):
    """Single block over the full [start_date, end_date] range — values are
    the SUM of the per-month metrics (same shape/style as build_month_block_range)."""
    df_camp = df[df['Journey'] == 'camp'].copy()
    df_pdcm = df[df['Journey'] == 'ip'].copy()

    camp_cols, camp_metrics = compute_block_full_range(df_camp, camp_units, start_date, end_date)
    pdcm_cols_raw, pdcm_metrics = compute_block_full_range(df_pdcm, ip_units, start_date, end_date)

    pdcm_cols = [f"\n{c}" for c in pdcm_cols_raw]

    all_columns = ['Metrics'] + pdcm_cols + camp_cols
    data_dict = {'Metrics': METRIC_HEADERS}
    for raw_name, disp_name in zip(pdcm_cols_raw, pdcm_cols):
        data_dict[disp_name] = pdcm_metrics[raw_name]
    for c in camp_cols:
        data_dict[c] = camp_metrics[c]

    center_df = pd.DataFrame(data_dict, columns=all_columns)
    iho_df = create_iho_table(center_df)
    return center_df, iho_df, len(camp_cols), len(pdcm_cols)


# -------------------------
# Opportunities tables (month-wise × center)
# -------------------------
def build_opportunities_data(db, journey: str, centers: list, month_blocks: list):
    """
    Count opportunities per center per month block.
    Source: timeline.visit_date (filtered by visit_type) joined to camp_visits/ip_visits for center.
    month_blocks: list of (year, month, start_day, end_day)
    Returns a DataFrame: rows = centers + Total, columns = Center + month labels + Total
    """
    import calendar as _cal
    from collections import defaultdict

    visit_col = 'camp_visits' if journey == 'camp' else 'ip_visits'
    visit_type = 'camp' if journey == 'camp' else 'ip'

    col_labels = []
    for (yr, m, s_day, e_day) in month_blocks:
        last_day = _cal.monthrange(yr, m)[1]
        if s_day == 1 and e_day == last_day:
            label = f"{MONTH_NAMES[m-1]}-{yr % 100:02d}"
        else:
            label = f"{MONTH_NAMES[m-1]}-{yr % 100:02d} ({s_day}-{e_day})"
        col_labels.append(label)

    # Pre-fetch all visit_id -> center mappings for this journey (one query)
    visit_to_center = {}
    for v in db[visit_col].find({}, {'_id': 1, 'center': 1}):
        cname = v['center'].get('name', '') if isinstance(v.get('center'), dict) else v.get('center', '')
        visit_to_center[str(v['_id'])] = cname

    # Build per-label counts: label -> center -> count
    label_center_counts = {}
    for (yr, m, s_day, e_day), label in zip(month_blocks, col_labels):
        period_start = datetime(yr, m, s_day)
        period_end = datetime(yr, m, e_day, 23, 59, 59)

        timelines = db['timeline'].find({
            'visit.visit_type': visit_type,
            'visit.visit_date': {'$gte': period_start, '$lte': period_end}
        }, {'visit.visit_id': 1, '_id': 0})

        counts = defaultdict(int)
        for t in timelines:
            vid = str(t.get('visit', {}).get('visit_id', ''))
            center = visit_to_center.get(vid, 'Unknown')
            counts[center] += 1
        label_center_counts[label] = counts

    # Determine all centers found in data (union across all months + passed centers)
    all_centers_in_data = set(centers)
    for counts in label_center_counts.values():
        all_centers_in_data.update(counts.keys())
    all_centers_in_data.discard('Unknown')
    all_centers_in_data.discard('')
    # Use passed centers list order, append any extras
    ordered_centers = list(centers)
    for c in sorted(all_centers_in_data):
        if c not in ordered_centers:
            ordered_centers.append(c)

    rows = []
    for center in ordered_centers:
        row = {'Center': center}
        for label in col_labels:
            row[label] = label_center_counts[label].get(center, 0)
        rows.append(row)

    total_row = {'Center': 'Total'}
    for label in col_labels:
        total_row[label] = sum(r[label] for r in rows)
    rows.append(total_row)

    result_df = pd.DataFrame(rows, columns=['Center'] + col_labels)
    result_df['Total'] = result_df[col_labels].sum(axis=1)
    return result_df


def write_opportunities_table(ws, opp_df, title: str, start_row: int, start_col: int = 3):
    """Write a month-wise opportunities table (matching the image style)."""
    n_rows, n_cols = opp_df.shape  # includes Center + month cols + Total

    title_fill   = PatternFill(start_color="1A3F6B", end_color="1A3F6B", fill_type="solid")
    header_fill  = PatternFill(start_color="1A3F6B", end_color="1A3F6B", fill_type="solid")
    total_col_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    total_row_fill = PatternFill(start_color="1A3F6B", end_color="1A3F6B", fill_type="solid")
    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    title_row  = start_row
    header_row = start_row + 1
    data_start = start_row + 2

    # Title row (merged across all columns)
    ws.merge_cells(start_row=title_row, start_column=start_col,
                   end_row=title_row, end_column=start_col + n_cols - 1)
    tcell = ws.cell(row=title_row, column=start_col)
    tcell.value = title
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    tcell.font = Font(bold=True, color="FFFFFF", size=12)
    tcell.fill = title_fill
    tcell.border = border
    ws.row_dimensions[title_row].height = 26
    for c in range(start_col + 1, start_col + n_cols):
        ws.cell(row=title_row, column=c).fill = title_fill
        ws.cell(row=title_row, column=c).border = border

    # Header row
    for col_idx, col_name in enumerate(opp_df.columns):
        cell = ws.cell(row=header_row, column=start_col + col_idx)
        cell.value = col_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        if col_name == 'Total':
            cell.font = Font(bold=True, color="000000")
            cell.fill = total_col_fill
        elif col_name == 'Center':
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
        else:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
    ws.row_dimensions[header_row].height = 20

    # Data rows
    for r_idx, row_data in enumerate(opp_df.itertuples(index=False)):
        excel_row = data_start + r_idx
        is_total_row = (row_data[0] == 'Total')
        for col_idx, value in enumerate(row_data):
            cell = ws.cell(row=excel_row, column=start_col + col_idx)
            cell.value = value
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            col_name = opp_df.columns[col_idx]
            if is_total_row:
                cell.fill = total_row_fill
                cell.font = Font(bold=True, color="FFFFFF")
            elif col_name == 'Total':
                cell.fill = total_col_fill
                cell.font = Font(bold=True)
        ws.row_dimensions[excel_row].height = 18

    # Column widths
    ws.column_dimensions[get_column_letter(start_col)].width = 10
    for i in range(1, n_cols):
        ws.column_dimensions[get_column_letter(start_col + i)].width = 12

    return data_start + n_rows  # next available row after this table


def build_pending_data(db, journey: str, centers: list):
    """
    Current snapshot of pending cases (New + Follow Up + Appointment) per center.
    Returns a DataFrame: rows = centers + Total, columns = Center | New | Follow Up | Appointment | Total
    """
    from collections import defaultdict

    PENDING_STATUSES = ['Follow Up', 'Appointment']

    # center -> status -> count
    counts = {c: {s: 0 for s in PENDING_STATUSES} for c in centers}
    extra_centers = defaultdict(lambda: {s: 0 for s in PENDING_STATUSES})

    for status in PENDING_STATUSES:
        for p in db['patients'].find({'journey': journey, 'status': status}, {'center': 1}):
            center = p.get('center', '')
            if not center:
                continue
            if center in counts:
                counts[center][status] += 1
            else:
                extra_centers[center][status] += 1

    ordered = list(centers)
    for c in sorted(extra_centers):
        ordered.append(c)
        counts[c] = extra_centers[c]

    rows = []
    for center in ordered:
        row = {'Center': center}
        row.update(counts[center])
        row['Total'] = sum(counts[center].values())
        rows.append(row)

    total_row = {'Center': 'Total'}
    for s in PENDING_STATUSES:
        total_row[s] = sum(counts[c][s] for c in ordered)
    total_row['Total'] = sum(total_row[s] for s in PENDING_STATUSES)
    rows.append(total_row)

    return pd.DataFrame(rows, columns=['Center'] + PENDING_STATUSES + ['Total'])


# -------------------------
# Not-Interested sheet writer
# -------------------------
def write_not_interested_sheet(wb, df_all: pd.DataFrame):
    ws = wb.create_sheet("Not Interested Remarks")

    cols = ['Month', 'Patient ID', 'Center', 'Journey', 'Call Date', 'Agent Name', 'Remarks']
    ni_df = df_all[df_all['Call Reason'] == 'Not Interested'].copy()

    if not ni_df.empty:
        ni_df['Month'] = ni_df['Call Date'].dt.strftime('%b-%Y')
        ni_df = ni_df[['Month', 'Patient ID', 'Center', 'Journey', 'Call Date', 'Agent Name', 'Remarks']]
        ni_df = ni_df.sort_values(by=['Call Date'], ascending=True).reset_index(drop=True)
    else:
        ni_df = pd.DataFrame(columns=cols)

    # Title
    title_fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    start_col = 2
    title_row = 2
    header_row = 3

    n_cols = len(cols)
    ws.merge_cells(start_row=title_row, start_column=start_col,
                   end_row=title_row, end_column=start_col + n_cols - 1)
    tcell = ws.cell(row=title_row, column=start_col)
    tcell.value = "Not Interested Patients - Remarks"
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    tcell.font = Font(bold=True, color="FFFFFF", size=13)
    tcell.fill = title_fill
    for c in range(start_col, start_col + n_cols):
        ws.cell(row=title_row, column=c).fill = title_fill
    ws.row_dimensions[title_row].height = 26

    # Header row
    for i, col_name in enumerate(cols):
        cell = ws.cell(row=header_row, column=start_col + i)
        cell.value = col_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.border = border

    # Data rows
    for r_idx, row in enumerate(ni_df.itertuples(index=False), start=header_row + 1):
        for c_idx, value in enumerate(row):
            cell = ws.cell(row=r_idx, column=start_col + c_idx)
            if isinstance(value, pd.Timestamp):
                cell.value = value.strftime('%d-%b-%Y %H:%M')
            else:
                cell.value = value
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = border

    # Column widths
    widths = {0: 12, 1: 28, 2: 12, 3: 10, 4: 18, 5: 18, 6: 60}
    for i, w in widths.items():
        ws.column_dimensions[get_column_letter(start_col + i)].width = w


# -------------------------
# Main report
# -------------------------
def create_deck_report(uri, start_date, end_date, config_path=None, config_dict=None, output_dir=None):
    """
    Month-on-month Clearmedi deck report between start_date and end_date (inclusive).
    Builds one block per calendar month that the range touches.
    """
    print(f"[1/9] Connecting to MongoDB...")
    client = pymongo.MongoClient(uri, tlsAllowInvalidCertificates=True)
    db = client['clear_medi_prod']
    col = db['call_history']

    date_min = datetime.combine(start_date.date() if isinstance(start_date, datetime) else start_date, datetime.min.time())
    date_max = datetime.combine(end_date.date() if isinstance(end_date, datetime) else end_date, datetime.max.time())

    print(f"[2/9] Fetching call history ({date_min.date()} to {date_max.date()})...")
    data = []
    for call in col.find({'updated_at': {'$gte': date_min, '$lte': date_max}}):
        data.append({
            'Call Status': call.get('call_status', ''),
            'Call Reason': call.get('call_reason', ''),
            'Call Date': call.get('updated_at'),
            'Follow Up Date': call.get('follow_up_date', ''),
            'Remarks': call.get('remarks', ''),
            'Patient ID': call.get('patient_id', ''),
            'Center': call.get('center', ''),
            'Agent Name': call.get('updated_by', {}).get('name', ''),
            'Journey': call.get('journey', '')
        })
    print(f"        {len(data)} call records fetched.")

    df = pd.DataFrame(data)
    if not df.empty:
        df['Call Date'] = pd.to_datetime(df['Call Date'], errors='coerce', utc=True).dt.tz_convert('Asia/Kolkata').dt.tz_localize(None)
        df['Follow Up Date'] = pd.to_datetime(df['Follow Up Date'], errors='coerce', utc=True)
        df['Follow Up Date'] = df['Follow Up Date'].dt.tz_convert('Asia/Kolkata').dt.tz_localize(None)
        df = df.sort_values(by=['Patient ID', 'Call Date'], ascending=[True, True]).reset_index(drop=True)

    try:
        cfg = load_config(config_path=config_path, config_dict=config_dict)
    except FileNotFoundError:
        logger.warning("Config file not found at %s. Falling back to centers derived from report data.", config_path)
        cfg = {}

    derived_cfg = derive_units_from_data(df)
    camp_units = cfg.get("camp_units") or derived_cfg["camp_units"]
    ip_units = cfg.get("ip_units") or derived_cfg["ip_units"]
    print(f"        Camp centers: {camp_units}")
    print(f"        IP centers:   {ip_units}")

    outdir = get_output_dir(output_dir)
    os.makedirs(outdir, exist_ok=True)
    sd = start_date.date() if isinstance(start_date, datetime) else start_date
    ed = end_date.date() if isinstance(end_date, datetime) else end_date
    file_path = f"{outdir}/Clearmedi_MoM_Deck_{sd:%d-%b-%Y}_to_{ed:%d-%b-%Y}.xlsx"

    wb = Workbook()
    ws_report = wb.active
    ws_report.title = "MoM Report"

    current_row = 3

    month_blocks = []
    cur_year, cur_month = sd.year, sd.month
    while (cur_year < ed.year) or (cur_year == ed.year and cur_month <= ed.month):
        last_day_of_month = calendar.monthrange(cur_year, cur_month)[1]
        if cur_year == sd.year and cur_month == sd.month:
            period_start_day = sd.day
        else:
            period_start_day = 1
        if cur_year == ed.year and cur_month == ed.month:
            period_end_day = ed.day
        else:
            period_end_day = last_day_of_month

        month_blocks.append((cur_year, cur_month, period_start_day, period_end_day))

        if cur_month == 12:
            cur_year += 1
            cur_month = 1
        else:
            cur_month += 1

    print(f"[3/9] Building MoM report sheet ({len(month_blocks)} month block(s))...")
    for i, (yr, m, p_start, p_end) in enumerate(month_blocks, 1):
        last_day_of_month = calendar.monthrange(yr, m)[1]
        if p_start == 1 and p_end == last_day_of_month:
            month_label = f"{MONTH_FULL_NAMES[m-1]}-{yr % 100:02d}"
        else:
            month_label = f"{MONTH_FULL_NAMES[m-1]}-{yr % 100:02d} ({p_start}-{p_end})"

        print(f"        [{i}/{len(month_blocks)}] {month_label}...")
        center_df, iho_df, n_camp_cols, n_pdcm_cols = build_month_block_range(
            df, camp_units, ip_units, yr, m, p_start, p_end
        )

        write_and_style_table(ws_report, center_df, month_label, n_camp_cols, n_pdcm_cols,
                              start_row=current_row, table_num=1)
        table1_rows = 3 + len(METRIC_HEADERS)
        current_row += table1_rows + 2

        iho_n_cols = len(iho_df.columns) - 1
        write_and_style_table(ws_report, iho_df, month_label, iho_n_cols, 0,
                              start_row=current_row, table_num=2)
        table2_rows = 3 + len(METRIC_HEADERS)
        current_row += table2_rows + 5

    print(f"[4/9] Building consolidated total block...")
    total_label = f"{sd:%d-%b-%Y} to {ed:%d-%b-%Y} Total"
    total_center_df, total_iho_df, total_n_camp, total_n_pdcm = build_full_range_block(
        df, camp_units, ip_units, sd, ed
    )
    write_and_style_table(ws_report, total_center_df, total_label, total_n_camp, total_n_pdcm,
                          start_row=current_row, table_num=1)
    current_row += (3 + len(METRIC_HEADERS)) + 2

    total_iho_n_cols = len(total_iho_df.columns) - 1
    write_and_style_table(ws_report, total_iho_df, total_label, total_iho_n_cols, 0,
                          start_row=current_row, table_num=2)

    print(f"[5/9] Fetching opportunities data (camp visits)...")
    opp_client = pymongo.MongoClient(uri, tlsAllowInvalidCertificates=True)
    opp_db = opp_client['clear_medi_prod']

    camp_opp_df = build_opportunities_data(opp_db, 'camp', camp_units, month_blocks)
    print(f"        Camp opportunities done. Total: {camp_opp_df.loc[camp_opp_df['Center']=='Total', 'Total'].values[0]}")

    print(f"[6/9] Fetching opportunities data (IP/post-discharge visits)...")
    ip_opp_df = build_opportunities_data(opp_db, 'ip', ip_units, month_blocks)
    print(f"        IP opportunities done. Total: {ip_opp_df.loc[ip_opp_df['Center']=='Total', 'Total'].values[0]}")

    print(f"[7/9] Fetching pending cases (camp)...")
    camp_pending_df = build_pending_data(opp_db, 'camp', camp_units)
    print(f"        Camp pending done. Total: {camp_pending_df.loc[camp_pending_df['Center']=='Total', 'Total'].values[0]}")

    print(f"[8/9] Fetching pending cases (IP/post-discharge)...")
    ip_pending_df = build_pending_data(opp_db, 'ip', ip_units)
    print(f"        IP pending done. Total: {ip_pending_df.loc[ip_pending_df['Center']=='Total', 'Total'].values[0]}")

    opp_client.close()

    ws_opp = wb.create_sheet("Opportunities")
    opp_row = 3
    opp_start_col = 3

    opp_row = write_opportunities_table(
        ws_opp, camp_opp_df,
        "Month-wise Camp Opportunities Created",
        start_row=opp_row, start_col=opp_start_col
    )
    opp_row += 3

    opp_row = write_opportunities_table(
        ws_opp, ip_opp_df,
        "Month-wise Post Discharge Opportunities Created",
        start_row=opp_row, start_col=opp_start_col
    )
    opp_row += 3

    opp_row = write_opportunities_table(
        ws_opp, camp_pending_df,
        "Camp Pending Cases",
        start_row=opp_row, start_col=opp_start_col
    )
    opp_row += 3

    write_opportunities_table(
        ws_opp, ip_pending_df,
        "Post Discharge Pending Cases",
        start_row=opp_row, start_col=opp_start_col
    )

    write_not_interested_sheet(wb, df)

    ws_data = wb.create_sheet("Raw Data")
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            ws_data.cell(row=r_idx, column=c_idx, value=value)

    print(f"[9/9] Saving workbook to {file_path}...")
    wb.save(file_path)
    wb.close()
    print(f"      Done! Report saved to: {file_path}")

    return df, file_path


# -------------------------
# Example usage
# -------------------------
if __name__ == "__main__":
    start_input = input("Enter START date (DD/MM/YYYY): ").strip()
    end_input = input("Enter END date (DD/MM/YYYY): ").strip()

    start_date = datetime.strptime(start_input, "%d/%m/%Y")
    end_date = datetime.strptime(end_input, "%d/%m/%Y")

    if end_date < start_date:
        raise ValueError("END date must be on or after START date")

    _, path = create_deck_report(
        "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0",
        start_date,
        end_date
    )
    print("Deck report saved to:", path)


# Wrapper class
class ClearmediDeckReportGenerator:
    """Wrapper for Clearmedi Month-on-Month deck report"""

    def __init__(self, mongo_uri=None, config_path=None, config_dict=None, **kwargs):
        self.mongo_uri = mongo_uri
        self.config_path = config_path
        self.config_dict = config_dict
        for key, value in kwargs.items():
            setattr(self, key, value)

    def generate_report(self, start_date=None, end_date=None, output_dir=None, **kwargs):
        if start_date is None or end_date is None:
            raise ValueError("Both start_date and end_date are required for Clearmedi deck report")

        mongo_uri = kwargs.get('mongo_uri', self.mongo_uri)
        config_path = kwargs.get('config_path', self.config_path)
        config_dict = kwargs.get('config_dict', self.config_dict)

        if not mongo_uri:
            raise ValueError("MongoDB URI is required for Clearmedi deck report")

        try:
            return create_deck_report(
                mongo_uri,
                start_date,
                end_date,
                config_path=config_path,
                config_dict=config_dict,
                output_dir=output_dir
            )
        except Exception as e:
            logger.error(f"Clearmedi deck report generation failed: {e}")
            raise
	