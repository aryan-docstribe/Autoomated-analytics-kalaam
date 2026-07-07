# clearmedi_script.py
import os
import json
import logging
from datetime import datetime
import pandas as pd
import pymongo
import pytz
from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

logger = logging.getLogger(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUTPUT_DIR = os.path.join(BASE_DIR, "Files")

# Optimized MongoDB connection function
def get_optimized_mongo_client(uri):
    """Create MongoDB client with optimized settings"""
    return pymongo.MongoClient(
        uri,
        tlsAllowInvalidCertificates=True,
        connectTimeoutMS=10000,
        serverSelectionTimeoutMS=10000,
        socketTimeoutMS=15000,
        maxPoolSize=50
    )

# -------------------------
# Config helpers
# -------------------------
def load_config(config_path: str = None, config_dict: dict = None):
    """
    Load config from file path OR directly from dictionary
    """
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
# Metrics
# -------------------------
METRIC_HEADERS = [
    'Total Calls Attempted',
    'Calls Connected',
    'Calls Connected % \n (from Attempted)',
    'Appointments',
    'Appointments % \n (from Patients Educated)',
    'Visits',
    'MTD Appointments',
    'MTD Visits',
    'Care Impact Rate'
]

def safe_pct(numer, denom):
    if denom:
        return f"{int(round((numer * 100) / denom))}%"
    return "0%"

def compute_center_metrics(df: pd.DataFrame, center: str, start_date, end_date, month_num: int, year: int):
    """Compute metrics for one center (or TOTAL when center=None) over [start_date, end_date]."""
    in_range = (df['Call Date'].dt.date >= start_date) & (df['Call Date'].dt.date <= end_date)

    if center is not None:
        mask_range_center = (df['Center'] == center) & in_range
        total_attempts = len(df.loc[mask_range_center])
        connected = len(df.loc[(df['Call Status'] == 'Connected') & mask_range_center, 'Patient ID'])
        appointments = len(df.loc[(df['Call Reason'] == 'Appointment') & mask_range_center, 'Patient ID'])
        visits = len(df.loc[(df['Call Reason'] == 'Visited') & mask_range_center, 'Patient ID'])
        mtd_appts = len(df.loc[(df['Call Reason'] == 'Appointment') &
                               (df['Call Date'].dt.month == month_num) &
                               (df['Call Date'].dt.year == year) &
                               (df['Center'] == center), 'Patient ID'])
        mtd_visits = len(df.loc[(df['Call Reason'] == 'Visited') &
                                (df['Call Date'].dt.month == month_num) &
                                (df['Call Date'].dt.year == year) &
                                (df['Center'] == center), 'Patient ID'])
    else:
        df_range = df[in_range]
        total_attempts = len(df_range)
        connected = len(df.loc[(df['Call Status'] == 'Connected') & in_range, 'Patient ID'])
        appointments = len(df.loc[(df['Call Reason'] == 'Appointment') & in_range, 'Patient ID'])
        visits = len(df.loc[(df['Call Reason'] == 'Visited') & in_range, 'Patient ID'])
        mtd_appts = len(df.loc[(df['Call Reason'] == 'Appointment') &
                               (df['Call Date'].dt.month == month_num) &
                               (df['Call Date'].dt.year == year), 'Patient ID'])
        mtd_visits = len(df.loc[(df['Call Reason'] == 'Visited') &
                                (df['Call Date'].dt.month == month_num) &
                                (df['Call Date'].dt.year == year), 'Patient ID'])

    return [
        total_attempts,
        connected,
        safe_pct(connected, total_attempts),
        appointments,
        safe_pct(appointments, connected),
        visits,
        mtd_appts,
        mtd_visits,
        safe_pct(visits + appointments, connected)
    ]

def compute_block(df: pd.DataFrame, centers: list, start_date, end_date, month_num: int, year: int):
    """Return (ordered_center_cols_including_Total, metrics_dict)."""
    cols = list(centers) + ['Total']
    out = {c: compute_center_metrics(df, c, start_date, end_date, month_num, year) for c in centers}
    out['Total'] = compute_center_metrics(df, None, start_date, end_date, month_num, year)
    return cols, out


def get_pending_opportunities(db, end_date=None):
    """
    Return total pending opportunities per center per journey (as of end_date).

    Counts patients where is_active=True and:
      - status='New', secondary_status='New'                              (no date filter)
      - status='Follow Up'   with follow_up.follow_up_date <= end_date   (due on/before end date)
      - status='Appointment' with follow_up.follow_up_date <= end_date   (due on/before end date)

    end_date: datetime or date. Defaults to today.
    Returns: {journey: {center: count, ..., 'Total': count}}
    """
    if end_date is None:
        end_date = datetime.today()
    if not isinstance(end_date, datetime):
        end_date = datetime.combine(end_date, datetime.max.time())

    result = {}
    for journey in ['camp', 'ip']:
        center_counts = {}
        query = {
            'journey': journey,
            'is_active': True,
            '$or': [
                {'status': 'New', 'secondary_status': 'New'},
                {'status': 'Follow Up',   'follow_up.follow_up_date': {'$lte': end_date}},
                {'status': 'Appointment', 'follow_up.follow_up_date': {'$lte': end_date}},
            ],
        }
        for p in db['patients'].find(query, {'center': 1}):
            center = str(p.get('center', '') or '').strip()
            if center:
                center_counts[center] = center_counts.get(center, 0) + 1
        center_counts['Total'] = sum(center_counts.values())
        result[journey] = center_counts
    return result


def get_created_opportunities(db, start_date, end_date):
    """
    Count opportunities CREATED per center per journey, where created_at falls
    within [start_date, end_date].

    Returns: {journey: {center: count, ..., 'Total': count}}
    """
    if not isinstance(start_date, datetime):
        start_date = datetime.combine(start_date, datetime.min.time())
    if not isinstance(end_date, datetime):
        end_date = datetime.combine(end_date, datetime.max.time())

    result = {}
    for journey in ['camp', 'ip']:
        center_counts = {}
        query = {
            'journey': journey,
            'created_at': {'$gte': start_date, '$lte': end_date},
        }
        for p in db['patients'].find(query, {'center': 1}):
            center = str(p.get('center', '') or '').strip()
            if center:
                center_counts[center] = center_counts.get(center, 0) + 1
        center_counts['Total'] = sum(center_counts.values())
        result[journey] = center_counts
    return result

# -------------------------
# MODIFIED: Create IHO-wise table with combined Camps + Post-Discharge
# -------------------------
def create_iho_table(center_df):
    """
    Create IHO-wise table with combined Camps + Post-Discharge values
    """
    center_mapping = {
        'CBMH': 'Anjana',
        'CDMH': 'Anushka',
        'Gwalior': 'Sharon',
        'PCMH': 'Lovely'   # ✅ NEW IHO
    }

    numeric_rows = {0, 1, 3, 5, 6, 7}
    pct_rows = {2, 4, 8}

    def _default_metric_values():
        vals = []
        for idx in range(len(METRIC_HEADERS)):
            vals.append(0 if idx in numeric_rows else "0%")
        return vals

    def _get_vals(col_name):
        if col_name in center_df.columns:
            return center_df[col_name].tolist()
        return _default_metric_values()

    iho_data = {'Metrics': METRIC_HEADERS}
    
    # Process combined Camps + Post-Discharge for each IHO
    for center in ['Yamuna', 'Anjana', 'Anushka', 'Sharon', 'Lovely', 'Total']:
        if center == 'Yamuna':
            # Combine CMMH + CMRH from both Camps and Post-Discharge
            cmmh_camp = _get_vals('CMMH')
            cmrh_camp = _get_vals('CMRH')
            cmmh_pd = _get_vals('\nCMMH')
            cmrh_pd = _get_vals('\nCMRH')
            
            combined = []
            for i in range(len(cmmh_camp)):
                if i in [0, 1, 3, 5, 6, 7]:  # Numeric rows - add all four
                    combined.append(cmmh_camp[i] + cmrh_camp[i] + cmmh_pd[i] + cmrh_pd[i])
                elif i in [2, 4, 8]:  # Percentage rows - recalculate
                    if i == 2:  # Calls Connected %
                        combined.append(safe_pct(combined[1], combined[0]))
                    elif i == 4:  # Appointments %
                        combined.append(safe_pct(combined[3], combined[1]))
                    elif i == 8:  # Care Impact Rate
                        combined.append(safe_pct(combined[3] + combined[5], combined[1]))
            iho_data[center] = combined
            
        elif center == 'Total':
            # Combine Camps Total + Post-Discharge Total
            camp_total = _get_vals('Total')
            pd_total = _get_vals('\nTotal')
            
            combined = []
            for i in range(len(camp_total)):
                if i in [0, 1, 3, 5, 6, 7]:  # Numeric rows
                    combined.append(camp_total[i] + pd_total[i])
                elif i in [2, 4, 8]:  # Percentage rows - recalculate
                    if i == 2:  # Calls Connected %
                        combined.append(safe_pct(combined[1], combined[0]))
                    elif i == 4:  # Appointments %
                        combined.append(safe_pct(combined[3], combined[1]))
                    elif i == 8:  # Care Impact Rate
                        combined.append(safe_pct(combined[3] + combined[5], combined[1]))
            iho_data[center] = combined
            
        else:
            original_name = [k for k, v in center_mapping.items() if v == center][0]
            camp_vals = _get_vals(original_name)
            pd_vals = _get_vals(f'\n{original_name}')

            
            combined = []
            for i in range(len(camp_vals)):
                if i in [0, 1, 3, 5, 6, 7]:  # Numeric rows
                    combined.append(camp_vals[i] + pd_vals[i])
                elif i in [2, 4, 8]:  # Percentage rows - recalculate
                    if i == 2:  # Calls Connected %
                        combined.append(safe_pct(combined[1], combined[0]))
                    elif i == 4:  # Appointments %
                        combined.append(safe_pct(combined[3], combined[1]))
                    elif i == 8:  # Care Impact Rate
                        combined.append(safe_pct(combined[3] + combined[5], combined[1]))
            iho_data[center] = combined
    
    # Create IHO DataFrame with combined columns
    iho_cols = ['Metrics', 'Yamuna', 'Anjana', 'Anushka', 'Sharon', 'Lovely', 'Total']

    iho_df = pd.DataFrame(iho_data, columns=iho_cols)
    return iho_df

# -------------------------
# MODIFIED: Excel styling for IHO table
# -------------------------
def write_and_style_table(ws, df_out, today, n_camp_cols, n_pdcm_cols, start_row, table_num=1,
                          start_date=None, end_date=None,
                          camp_pending=None, pdcm_pending=None):
    """
    Write data and style a table in one go.
    camp_pending / pdcm_pending: dict {center_name: count} for the
    'Total Pending Opportunities' row (table_num == 1 only).
    """
    start_col = 3  # Column C
    n_cols = df_out.shape[1]

    # Date label: range if given and different, else single day
    if start_date is not None and end_date is not None and start_date != end_date:
        date_label = f"{start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')}"
    else:
        date_label = today.strftime('%d-%b-%Y')

    # Table title
    if table_num == 1:
        header_title = f"Center-wise Clearmedi Performance Report - {date_label}"
    else:
        header_title = f"IHO-wise Clearmedi Performance Report - {date_label}"
    
    # Row positions
    title_row = start_row
    group_header_row = start_row + 1
    subheader_row = start_row + 2
    data_start_row = start_row + 3
    
    # Color definitions
    title_fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
    group_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    metrics_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")
    subheader_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")
    total_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    
    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    # 1. WRITE TITLE ROW
    ws.merge_cells(start_row=title_row, start_column=start_col, 
                   end_row=title_row, end_column=start_col + n_cols - 1)
    tcell = ws.cell(row=title_row, column=start_col)
    tcell.value = header_title
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    tcell.font = Font(bold=True, color="FFFFFF", size=12)
    tcell.fill = title_fill
    tcell.border = border
    ws.row_dimensions[title_row].height = 24
    
    # Paint all title cells
    for c in range(start_col, start_col + n_cols):
        cell = ws.cell(row=title_row, column=c)
        cell.fill = title_fill
        cell.border = border
    
    # 2. WRITE GROUP HEADER ROW
    if table_num == 1:
        # Table 1: Metrics | Camps | Post-Discharge
        # Metrics cell
        ws.merge_cells(start_row=group_header_row, start_column=start_col,
                       end_row=subheader_row, end_column=start_col)
        mcell = ws.cell(row=group_header_row, column=start_col)
        mcell.value = "Metrics"
        mcell.alignment = Alignment(horizontal="center", vertical="center")
        mcell.font = Font(bold=True, color="FFFFFF")
        mcell.fill = group_fill
        mcell.border = border
        
        # Camps header
        camp_start_col = start_col + 1
        camp_end_col = camp_start_col + n_camp_cols - 1
        ws.merge_cells(start_row=group_header_row, start_column=camp_start_col,
                       end_row=group_header_row, end_column=camp_end_col)
        ccell = ws.cell(row=group_header_row, column=camp_start_col)
        ccell.value = "Camps"
        ccell.alignment = Alignment(horizontal="center", vertical="center")
        ccell.font = Font(bold=True, color="FFFFFF")
        ccell.fill = group_fill
        ccell.border = border
        
        # Post-Discharge header
        pdcm_start_col = camp_end_col + 1
        pdcm_end_col = pdcm_start_col + n_pdcm_cols - 1
        ws.merge_cells(start_row=group_header_row, start_column=pdcm_start_col,
                       end_row=group_header_row, end_column=pdcm_end_col)
        pcell = ws.cell(row=group_header_row, column=pdcm_start_col)
        pcell.value = "Post-Discharge"
        pcell.alignment = Alignment(horizontal="center", vertical="center")
        pcell.font = Font(bold=True, color="FFFFFF")
        pcell.fill = group_fill
        pcell.border = border
        
    else:
        # Table 2: Metrics | Camps + Post-Discharge (combined)
        # Metrics cell
        ws.merge_cells(start_row=group_header_row, start_column=start_col,
                       end_row=subheader_row, end_column=start_col)
        mcell = ws.cell(row=group_header_row, column=start_col)
        mcell.value = "Metrics"
        mcell.alignment = Alignment(horizontal="center", vertical="center")
        mcell.font = Font(bold=True, color="FFFFFF")
        mcell.fill = group_fill
        mcell.border = border
        
        # Camps + Post-Discharge header (spans all remaining columns)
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
    
    # Fill all group header cells
    for c in range(start_col, start_col + n_cols):
        cell = ws.cell(row=group_header_row, column=c)
        cell.fill = group_fill
        cell.border = border
    
    # 3. WRITE SUBHEADER ROW (Center/IHO names)
    for col_idx, col_name in enumerate(df_out.columns):
        # Skip the Metrics column (already merged)
        if col_idx == 0:
            continue
            
        cell = ws.cell(row=subheader_row, column=start_col + col_idx)
        # Clean up the column name (remove \n prefix for display)
        display_name = col_name.replace('\n', '')
        # Rename Gwalior -> CPMH for display
        if display_name == 'Gwalior':
            display_name = 'CPMH'
        cell.value = display_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(bold=True)
        cell.border = border
        
        # Color Total columns in yellow
        if display_name == 'Total':
            cell.fill = total_fill
        else:
            cell.fill = subheader_fill

    # 3b. WRITE TOTAL PENDING OPPORTUNITIES ROW (table_num == 1 only)
    if table_num == 1 and (camp_pending or pdcm_pending):
        pend_row = data_start_row
        label_cell = ws.cell(row=pend_row, column=start_col)
        label_cell.value = "Total Pending Opportunities"
        label_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        label_cell.font = Font(bold=True)
        label_cell.fill = metrics_fill
        label_cell.border = border

        # Camp center columns then PDCM center columns
        for col_idx in range(1, n_camp_cols + 1):
            lookup = df_out.columns[col_idx].strip()
            cell = ws.cell(row=pend_row, column=start_col + col_idx)
            cell.value = (camp_pending or {}).get(lookup, 0)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            cell.font = Font(bold=True)
            if lookup == 'Total':
                cell.fill = total_fill
        for col_idx in range(n_camp_cols + 1, n_camp_cols + n_pdcm_cols + 1):
            lookup = df_out.columns[col_idx].strip()
            cell = ws.cell(row=pend_row, column=start_col + col_idx)
            cell.value = (pdcm_pending or {}).get(lookup, 0)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            cell.font = Font(bold=True)
            if lookup == 'Total':
                cell.fill = total_fill

        ws.row_dimensions[pend_row].height = 20
        data_start_row += 1  # push metric rows down by one

    # 4. WRITE DATA ROWS
    for row_idx, row_data in enumerate(df_out.values):
        excel_row = data_start_row + row_idx
        for col_idx, value in enumerate(row_data):
            cell = ws.cell(row=excel_row, column=start_col + col_idx)
            cell.value = value
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
            
            # Color Metrics column (first column)
            if col_idx == 0:
                cell.fill = metrics_fill
            # Color Total column (last column)
            elif table_num == 1 and (col_idx == n_camp_cols or col_idx == n_camp_cols + n_pdcm_cols):
                cell.fill = total_fill
                cell.font = Font(bold=True)
            elif table_num == 2 and col_idx == n_cols - 1:
                cell.fill = total_fill
                cell.font = Font(bold=True)
    
    # Set column widths
    ws.column_dimensions[chr(ord('A') + start_col - 1)].width = 35  # Metrics column
    for i in range(1, n_cols):
        ws.column_dimensions[chr(ord('A') + start_col + i - 1)].width = 12


# -------------------------
# NEW: Per-center sheet (one table per center: Metrics | Camp | PDCM | Total)
# -------------------------
_NUMERIC_ROWS = {0, 1, 3, 5, 6, 7}
_PCT_ROWS = {2, 4, 8}


def _center_col_vals(center_df, col_name):
    """Return the metric list for a center column, or zeros if the column is absent."""
    if col_name in center_df.columns:
        return list(center_df[col_name].tolist())
    vals = []
    for idx in range(len(METRIC_HEADERS)):
        vals.append(0 if idx in _NUMERIC_ROWS else "0%")
    return vals


def _combine_camp_pdcm(camp_vals, pdcm_vals):
    """Add numeric rows of two metric lists and recompute percentage rows."""
    combined = [0] * len(METRIC_HEADERS)
    for i in _NUMERIC_ROWS:
        combined[i] = camp_vals[i] + pdcm_vals[i]
    for i in _PCT_ROWS:
        if i == 2:      # Calls Connected % (Connected / Attempted)
            combined[i] = safe_pct(combined[1], combined[0])
        elif i == 4:    # Appointments % (Appointments / Connected)
            combined[i] = safe_pct(combined[3], combined[1])
        elif i == 8:    # Care Impact Rate ((Appointments + Visits) / Connected)
            combined[i] = safe_pct(combined[3] + combined[5], combined[1])
    return combined


def create_single_center_table(center_df, center, created=None, pending=None):
    """
    One-center table with three value columns: Camp | PDCM | Total.
    `center` is the raw camp center name (e.g. 'CBMH', 'Gwalior'); camp cols are
    plain, PD cols are '\\n'-prefixed in center_df.

    created / pending: {'Camp': n, 'PDCM': n, 'Total': n} for this center.
    These become the top two rows. MTD Appointments/Visits rows are dropped.
    """
    camp_vals = _center_col_vals(center_df, center)
    pdcm_vals = _center_col_vals(center_df, f'\n{center}')
    total_vals = _combine_camp_pdcm(camp_vals, pdcm_vals)

    created = created or {}
    pending = pending or {}

    metrics = list(METRIC_HEADERS)
    camp_col = list(camp_vals)
    pdcm_col = list(pdcm_vals)
    total_col = list(total_vals)

    # Drop MTD Appointments (6) and MTD Visits (7)
    for i in sorted((6, 7), reverse=True):
        del metrics[i]; del camp_col[i]; del pdcm_col[i]; del total_col[i]

    # Prepend Created / Pending rows
    metrics = ['Opportunities Created', 'Total Pending Opportunities'] + metrics
    camp_col = [created.get('Camp', 0), pending.get('Camp', 0)] + camp_col
    pdcm_col = [created.get('PDCM', 0), pending.get('PDCM', 0)] + pdcm_col
    total_col = [created.get('Total', 0), pending.get('Total', 0)] + total_col

    return pd.DataFrame(
        {'Metrics': metrics, 'Camp': camp_col, 'PDCM': pdcm_col, 'Total': total_col},
        columns=['Metrics', 'Camp', 'PDCM', 'Total'],
    )


def write_and_style_center_table(ws, df_out, center_display, today, start_row,
                                 start_date=None, end_date=None):
    """Render a single-center table (Metrics | Camp | PDCM | Total). Returns next free row."""
    start_col = 3  # Column C
    n_cols = df_out.shape[1]  # 4

    if start_date is not None and end_date is not None and start_date != end_date:
        date_label = f"{start_date.strftime('%d-%b-%Y')} to {end_date.strftime('%d-%b-%Y')}"
    else:
        date_label = today.strftime('%d-%b-%Y')
    header_title = f"{center_display} - {date_label}"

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

    # 2. GROUP HEADER ROW — Metrics (merged down) | <center> spanning value cols
    ws.merge_cells(start_row=group_header_row, start_column=start_col,
                   end_row=subheader_row, end_column=start_col)
    mcell = ws.cell(row=group_header_row, column=start_col)
    mcell.value = "Metrics"
    mcell.alignment = Alignment(horizontal="center", vertical="center")
    mcell.font = Font(bold=True, color="FFFFFF")
    mcell.fill = group_fill
    mcell.border = border

    grp_start = start_col + 1
    grp_end = start_col + n_cols - 1
    ws.merge_cells(start_row=group_header_row, start_column=grp_start,
                   end_row=group_header_row, end_column=grp_end)
    gcell = ws.cell(row=group_header_row, column=grp_start)
    gcell.value = center_display
    gcell.alignment = Alignment(horizontal="center", vertical="center")
    gcell.font = Font(bold=True, color="FFFFFF")
    gcell.fill = group_fill
    gcell.border = border
    for c in range(grp_start, grp_end + 1):
        cell = ws.cell(row=group_header_row, column=c)
        cell.fill = group_fill
        cell.border = border

    # 3. SUBHEADER ROW — Camp | PDCM | Total
    for col_idx, col_name in enumerate(df_out.columns):
        if col_idx == 0:
            continue
        cell = ws.cell(row=subheader_row, column=start_col + col_idx)
        cell.value = col_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(bold=True)
        cell.border = border
        cell.fill = total_fill if col_name == 'Total' else subheader_fill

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

    ws.column_dimensions[chr(ord('A') + start_col - 1)].width = 35
    for i in range(1, n_cols):
        ws.column_dimensions[chr(ord('A') + start_col + i - 1)].width = 12

    return data_start_row + len(df_out)


def write_center_sheet(wb, center_df, camp_cols, pdcm_cols_raw, today,
                       start_date=None, end_date=None,
                       created=None, pending=None):
    """
    Create a 'Center-wise' sheet: one table per center (Camp | PDCM | Total),
    each with 'Opportunities Created' + 'Total Pending Opportunities' rows on top.
    """
    ws = wb.create_sheet("Center-wise")

    created = created or {}
    pending = pending or {}

    def _counts(src, center):
        camp = (src.get('camp') or {}).get(center, 0)
        pdcm = (src.get('ip') or {}).get(center, 0)
        return {'Camp': camp, 'PDCM': pdcm, 'Total': camp + pdcm}

    # Ordered unique real centers (skip 'Total')
    centers = []
    for c in list(camp_cols) + list(pdcm_cols_raw):
        if c and c != 'Total' and c not in centers:
            centers.append(c)

    spacing = 3
    row = 3
    for center in centers:
        display = 'CPMH' if center == 'Gwalior' else center
        table = create_single_center_table(
            center_df, center,
            created=_counts(created, center),
            pending=_counts(pending, center),
        )
        row = write_and_style_center_table(ws, table, display, today,
                                           start_row=row,
                                           start_date=start_date, end_date=end_date)
        row += spacing
    return ws


# -------------------------
# Main report
# -------------------------
def create_report_clearmedi(uri, today=None, config_path=None, config_dict=None, output_dir=None,
                            start_date=None, end_date=None):
    """
    Generate the Clearmedi report.

    Pass either:
      - `today` (single day; range becomes [first-of-month .. today]), OR
      - `start_date` and `end_date` (explicit range; MTD anchored on end_date's month).
    """
    # Resolve the reporting window
    if start_date is not None and end_date is not None:
        if isinstance(start_date, datetime):
            start_dt = start_date
        else:
            start_dt = datetime.combine(start_date, datetime.min.time())
        if isinstance(end_date, datetime):
            end_dt = end_date
        else:
            end_dt = datetime.combine(end_date, datetime.min.time())
        if end_dt < start_dt:
            raise ValueError("end_date must be on or after start_date")
        # Anchor MTD on the end date's month
        today = end_dt
    else:
        if today is None:
            today = datetime.today()
        start_dt = today.replace(day=1)
        end_dt = today

    client = pymongo.MongoClient(uri, tlsAllowInvalidCertificates=True)
    db = client['clear_medi_prod']
    col = db['call_history']

    # Total pending opportunities as of the end date (New/New + Follow Up/Appointment due)
    pending_opportunities = get_pending_opportunities(db, end_date=end_dt)
    # Opportunities created within the reporting window (created_at based)
    created_opportunities = get_created_opportunities(db, start_date=start_dt, end_date=end_dt)

    # Mongo fetch window: covers the MTD anchor month AND the user's range
    fetch_min_anchor = datetime.combine(today.replace(day=1), datetime.min.time())
    fetch_min_range = datetime.combine(start_dt.date(), datetime.min.time())
    date_min = min(fetch_min_anchor, fetch_min_range)
    date_max = datetime.combine(end_dt.date(), datetime.max.time())

    # All-time distinct centers per journey, so 0-value centers still appear in the report
    all_camp_centers = sorted({
        str(c).strip() for c in col.distinct("center", {"journey": "camp"})
        if c and str(c).strip()
    })
    all_ip_centers = sorted({
        str(c).strip() for c in col.distinct("center", {"journey": "ip"})
        if c and str(c).strip()
    })

    data = []
    for call in col.find({'updated_at': {'$gte': date_min, '$lte': date_max}}):
        data.append({
            'Call Status': call.get('call_status', ''),
            'Call Reason': call.get('call_reason', ''),
            'Call Date': call.get('updated_at'),
            'Follow Up Date': call.get('follow_up_date', ''),
            'Remarks': call.get('remarks', ''),
            'Appointment Count': call.get('call_meta', {}).get('appointment_info', {}).get('appointment_count', ''),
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

    def _union_preserve_order(primary, secondary):
        seen, out = set(), []
        for x in list(primary or []) + list(secondary or []):
            if x and x not in seen:
                seen.add(x)
                out.append(x)
        return out

    camp_units = _union_preserve_order(
        _union_preserve_order(cfg.get("camp_units"), derived_cfg["camp_units"]),
        all_camp_centers,
    )
    ip_units = _union_preserve_order(
        _union_preserve_order(cfg.get("ip_units"), derived_cfg["ip_units"]),
        all_ip_centers,
    )

    # Split journeys
    df_camp = df[df['Journey'] == 'camp'].copy()
    df_pdcm = df[df['Journey'] == 'ip'].copy()

    month_num, year = today.month, today.year
    start_d = start_dt.date()
    end_d = end_dt.date()

    # Compute camp & pdcm blocks over the [start_d, end_d] range
    camp_cols, camp_metrics = compute_block(df_camp, camp_units, start_d, end_d, month_num, year)
    pdcm_cols_raw, pdcm_metrics = compute_block(df_pdcm, ip_units, start_d, end_d, month_num, year)

    # Give PDCM columns DISTINCT names
    pdcm_cols = [f"\n{c}" for c in pdcm_cols_raw]

    # Build combined CENTER-WISE table
    all_columns = ['Metrics'] + camp_cols + pdcm_cols
    data_dict = {'Metrics': METRIC_HEADERS}
    for c in camp_cols:
        data_dict[c] = camp_metrics[c]
    for raw_name, disp_name in zip(pdcm_cols_raw, pdcm_cols):
        data_dict[disp_name] = pdcm_metrics[raw_name]

    center_df = pd.DataFrame(data_dict, columns=all_columns)
    
    # Create IHO-WISE table (now with combined Camps + Post-Discharge)
    iho_df = create_iho_table(center_df)

    # Create Excel file
    outdir = get_output_dir(output_dir)
    os.makedirs(outdir, exist_ok=True)
    if start_d == end_d:
        file_path = f"{outdir}/Clearmedi_Camp_PD_report_{end_dt:%d_%b_%Y}_test1.xlsx"
    else:
        file_path = f"{outdir}/Clearmedi_Camp_PD_report_{start_dt:%d_%b_%Y}_to_{end_dt:%d_%b_%Y}_test1.xlsx"

    from openpyxl import Workbook
    wb = Workbook()
    
    # Sheet 1: Report with both tables
    ws_report = wb.active
    ws_report.title = "Report"
    
    # Write and style Table 1 (Center-wise)
    n_camp_cols = len(camp_cols)
    n_pdcm_cols = len(pdcm_cols)
    write_and_style_table(ws_report, center_df, today, n_camp_cols, n_pdcm_cols,
                         start_row=3, table_num=1,
                         start_date=start_d, end_date=end_d,
                         camp_pending=pending_opportunities.get('camp', {}),
                         pdcm_pending=pending_opportunities.get('ip', {}))

    # Calculate position for Table 2
    # title + group + subheader + pending_row(1) + data
    table1_rows = 3 + 1 + len(METRIC_HEADERS)
    spacing = 4
    table2_start_row = 3 + table1_rows + spacing

    # Write and style Table 2 (IHO-wise with combined data)
    # For IHO table, we only have one section (combined), so pass n_cols - 1 as camp_cols
    iho_n_cols = len(iho_df.columns) - 1  # Exclude Metrics column
    write_and_style_table(ws_report, iho_df, today, iho_n_cols, 0,
                         start_row=table2_start_row, table_num=2,
                         start_date=start_d, end_date=end_d)

    # Sheet: Center-wise — one table per center (Metrics | Camp | PDCM | Total)
    write_center_sheet(wb, center_df, camp_cols, pdcm_cols_raw, today,
                       start_date=start_d, end_date=end_d,
                       created=created_opportunities, pending=pending_opportunities)

    # Sheet 2: Raw data
    ws_data = wb.create_sheet("Data")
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
    from datetime import date

    # Prompt for a date range. Both blank => today's data only.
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

    print(f"Generating report for {start_dt:%d-%b-%Y} to {end_dt:%d-%b-%Y} ...")

    #uri = "mongodb+srv://<user>:<pass>@<cluster-host>/?retryWrites=true&w=majority"
    _, path = create_report_clearmedi(
        "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0",
        start_date=start_dt,
        end_date=end_dt,
    )
    print("Report saved to:", path)


# Wrapper class for unified report system
class ClearmediReportGenerator:
    """Optimized wrapper class for Clearmedi report generation"""
    
    def __init__(self, mongo_uri=None, config_path=None, config_dict=None, cookies=None, headers=None, **kwargs):
        self.mongo_uri = mongo_uri
        self.config_path = config_path
        self.config_dict = config_dict
        self.cookies = cookies
        self.headers = headers
        for key, value in kwargs.items():
            setattr(self, key, value)
    
    def generate_report(self, target_date=None, output_dir=None,
                        start_date=None, end_date=None, **kwargs):
        """Generate Clearmedi report with optimized performance.

        Pass either `target_date` (single day) or `start_date`/`end_date` (range).
        """
        mongo_uri = kwargs.get('mongo_uri', self.mongo_uri)
        config_path = kwargs.get('config_path', self.config_path)
        config_dict = kwargs.get('config_dict', self.config_dict)

        if not mongo_uri:
            raise ValueError("MongoDB URI is required for Clearmedi report")

        try:
            if start_date is not None or end_date is not None:
                if start_date is None or end_date is None:
                    raise ValueError("Both start_date and end_date are required for a range report")
                return create_report_clearmedi(
                    mongo_uri,
                    config_path=config_path,
                    config_dict=config_dict,
                    output_dir=output_dir,
                    start_date=start_date,
                    end_date=end_date,
                )

            if target_date is None:
                target_date = datetime.today()
            return create_report_clearmedi(
                mongo_uri,
                target_date,
                config_path=config_path,
                config_dict=config_dict,
                output_dir=output_dir,
            )
        except Exception as e:
            logger.error(f"Clearmedi report generation failed: {e}")
            raise
