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
    """Given a df slice (already masked), compute the 8 metric values."""
    total_attempts = len(df_slice)
    unique_outreached = df_slice['Patient ID'].nunique()
    connected_calls = len(df_slice[df_slice['Call Status'] == 'Connected'])
    patients_educated = df_slice.loc[df_slice['Call Status'] == 'Connected', 'Patient ID'].nunique()
    connectivity_pct = safe_pct(connected_calls, total_attempts)
    appointments = df_slice.loc[df_slice['Call Reason'] == 'Appointment', 'Patient ID'].nunique()
    visits = df_slice.loc[df_slice['Call Reason'] == 'Visited', 'Patient ID'].nunique()
    # Conversion % = (Appointments + Visits) / Patients Educated
    conversion_pct = safe_pct(appointments + visits, patients_educated)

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
    totals[IDX_CONNECTIVITY_PCT] = safe_pct(
        totals[IDX_CONNECTED_CALLS], totals[IDX_TOTAL_ATTEMPTS]
    )
    totals[IDX_CONVERSION_PCT] = safe_pct(
        totals[IDX_APPOINTMENTS] + totals[IDX_VISITS],
        totals[IDX_PATIENTS_EDUCATED]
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
        # Connectivity % = Connected Calls / Total Call Attempts
        combined[IDX_CONNECTIVITY_PCT] = safe_pct(combined[IDX_CONNECTED_CALLS], combined[IDX_TOTAL_ATTEMPTS])
        # Conversion % = (Appointments + Visits) / Patients Educated
        combined[IDX_CONVERSION_PCT] = safe_pct(
            combined[IDX_APPOINTMENTS] + combined[IDX_VISITS],
            combined[IDX_PATIENTS_EDUCATED]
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
                elif is_total_col:
                    cell.fill = total_fill
                    cell.font = Font(bold=True)

    ws.column_dimensions[chr(ord('A') + start_col - 1)].width = 35
    for i in range(1, n_cols):
        ws.column_dimensions[chr(ord('A') + start_col + i - 1)].width = 14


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
        ws.column_dimensions[chr(ord('A') + start_col + i - 1)].width = w


# -------------------------
# Main report
# -------------------------
def create_deck_report(uri, start_date, end_date, config_path=None, config_dict=None, output_dir=None):
    """
    Month-on-month Clearmedi deck report between start_date and end_date (inclusive).
    Builds one block per calendar month that the range touches.
    """
    client = pymongo.MongoClient(uri, tlsAllowInvalidCertificates=True)
    db = client['clear_medi_prod']
    col = db['call_history']

    # Fetch from start_date 00:00 to end_date 23:59:59
    date_min = datetime.combine(start_date.date() if isinstance(start_date, datetime) else start_date, datetime.min.time())
    date_max = datetime.combine(end_date.date() if isinstance(end_date, datetime) else end_date, datetime.max.time())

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
    client.close()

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

    # Output
    outdir = get_output_dir(output_dir)
    os.makedirs(outdir, exist_ok=True)
    sd = start_date.date() if isinstance(start_date, datetime) else start_date
    ed = end_date.date() if isinstance(end_date, datetime) else end_date
    file_path = f"{outdir}/Clearmedi_MoM_Deck_{sd:%d-%b-%Y}_to_{ed:%d-%b-%Y}.xlsx"

    wb = Workbook()
    ws_report = wb.active
    ws_report.title = "MoM Report"

    current_row = 3  # start row

    # Build list of (year, month, period_start_day, period_end_day) blocks
    # from start_date to end_date, slicing per calendar month
    month_blocks = []
    cur_year, cur_month = sd.year, sd.month
    while (cur_year < ed.year) or (cur_year == ed.year and cur_month <= ed.month):
        last_day_of_month = calendar.monthrange(cur_year, cur_month)[1]
        # Period start
        if cur_year == sd.year and cur_month == sd.month:
            period_start_day = sd.day
        else:
            period_start_day = 1
        # Period end
        if cur_year == ed.year and cur_month == ed.month:
            period_end_day = ed.day
        else:
            period_end_day = last_day_of_month

        month_blocks.append((cur_year, cur_month, period_start_day, period_end_day))

        # Advance to next month
        if cur_month == 12:
            cur_year += 1
            cur_month = 1
        else:
            cur_month += 1

    # Iterate month blocks
    for (yr, m, p_start, p_end) in month_blocks:
        last_day_of_month = calendar.monthrange(yr, m)[1]
        if p_start == 1 and p_end == last_day_of_month:
            month_label = f"{MONTH_FULL_NAMES[m-1]}-{yr % 100:02d}"
        else:
            month_label = f"{MONTH_FULL_NAMES[m-1]}-{yr % 100:02d} ({p_start}-{p_end})"

        center_df, iho_df, n_camp_cols, n_pdcm_cols = build_month_block_range(
            df, camp_units, ip_units, yr, m, p_start, p_end
        )

        # Table 1: Center-wise
        write_and_style_table(ws_report, center_df, month_label, n_camp_cols, n_pdcm_cols,
                              start_row=current_row, table_num=1)
        table1_rows = 3 + len(METRIC_HEADERS)  # title + group + subheader + data
        current_row += table1_rows + 2

        # Table 2: IHO-wise
        iho_n_cols = len(iho_df.columns) - 1
        write_and_style_table(ws_report, iho_df, month_label, iho_n_cols, 0,
                              start_row=current_row, table_num=2)
        table2_rows = 3 + len(METRIC_HEADERS)
        current_row += table2_rows + 5  # extra spacing between months

    # ── Final consolidated block: total for the user's full date range ──────
    # Values = SUM of the per-month metrics above (same style/format).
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

    # Sheet 2: Not Interested Remarks
    write_not_interested_sheet(wb, df)

    # Sheet 3: Raw data
    ws_data = wb.create_sheet("Raw Data")
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            ws_data.cell(row=r_idx, column=c_idx, value=value)

    wb.save(file_path)
    wb.close()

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
