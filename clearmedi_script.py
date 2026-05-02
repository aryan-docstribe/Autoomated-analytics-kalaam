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

def compute_center_metrics(df: pd.DataFrame, center: str, today_date, month_num: int, year: int):
    """Compute metrics for one center (or TOTAL when center=None)."""
    if center is not None:
        mask_today_center = (df['Center'] == center) & (df['Call Date'].dt.date == today_date)
        total_attempts = len(df.loc[mask_today_center])
        connected = len(df.loc[(df['Call Status'] == 'Connected') & mask_today_center, 'Patient ID'])
        appointments = len(df.loc[(df['Call Reason'] == 'Appointment') & mask_today_center, 'Patient ID'])
        visits = len(df.loc[(df['Call Reason'] == 'Visited') & mask_today_center, 'Patient ID'])
        mtd_appts = len(df.loc[(df['Call Reason'] == 'Appointment') &
                               (df['Call Date'].dt.month == month_num) &
                               (df['Call Date'].dt.year == year) &
                               (df['Center'] == center), 'Patient ID'])
        mtd_visits = len(df.loc[(df['Call Reason'] == 'Visited') &
                                (df['Call Date'].dt.month == month_num) &
                                (df['Call Date'].dt.year == year) &
                                (df['Center'] == center), 'Patient ID'])
    else:
        df_today = df[df['Call Date'].dt.date == today_date]
        total_attempts = len(df_today)
        connected = len(df.loc[(df['Call Status'] == 'Connected') & (df['Call Date'].dt.date == today_date), 'Patient ID'])
        appointments = len(df.loc[(df['Call Reason'] == 'Appointment') & (df['Call Date'].dt.date == today_date), 'Patient ID'])
        visits = len(df.loc[(df['Call Reason'] == 'Visited') & (df['Call Date'].dt.date == today_date), 'Patient ID'])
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

def compute_block(df: pd.DataFrame, centers: list, today_date, month_num: int, year: int):
    """Return (ordered_center_cols_including_Total, metrics_dict)."""
    cols = list(centers) + ['Total']
    out = {c: compute_center_metrics(df, c, today_date, month_num, year) for c in centers}
    out['Total'] = compute_center_metrics(df, None, today_date, month_num, year)
    return cols, out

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
    for center in ['Sushmita', 'Anjana', 'Anushka', 'Sharon', 'Lovely', 'Total']:
        if center == 'Sushmita':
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
    iho_cols = ['Metrics', 'Sushmita', 'Anjana', 'Anushka', 'Sharon', 'Lovely', 'Total']

    iho_df = pd.DataFrame(iho_data, columns=iho_cols)
    return iho_df

# -------------------------
# MODIFIED: Excel styling for IHO table
# -------------------------
def write_and_style_table(ws, df_out, today, n_camp_cols, n_pdcm_cols, start_row, table_num=1):
    """
    Write data and style a table in one go
    """
    start_col = 3  # Column C
    n_cols = df_out.shape[1]
    
    # Table title
    if table_num == 1:
        header_title = f"Center-wise Clearmedi Performance Report - {today.strftime('%d-%b-%Y')}"
    else:
        header_title = f"IHO-wise Clearmedi Performance Report - {today.strftime('%d-%b-%Y')}"
    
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
# Main report
# -------------------------
def create_report_clearmedi(uri, today, config_path=None, config_dict=None, output_dir=None):
    client = pymongo.MongoClient(uri, tlsAllowInvalidCertificates=True)
    db = client['clear_medi_prod']
    col = db['call_history']

    # Month-to-date window up to 'today'
    date_min = datetime.combine(today.replace(day=1), datetime.min.time())
    date_max = datetime.combine(today, datetime.max.time())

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
    today_date = today.date()

    # Compute camp & pdcm blocks
    camp_cols, camp_metrics = compute_block(df_camp, camp_units, today_date, month_num, year)
    pdcm_cols_raw, pdcm_metrics = compute_block(df_pdcm, ip_units, today_date, month_num, year)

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
    file_path = f"{outdir}/Clearmedi_Camp_PD_report_{today:%d_%b_%Y}_test1.xlsx"

    from openpyxl import Workbook
    wb = Workbook()
    
    # Sheet 1: Report with both tables
    ws_report = wb.active
    ws_report.title = "Report"
    
    # Write and style Table 1 (Center-wise)
    n_camp_cols = len(camp_cols)
    n_pdcm_cols = len(pdcm_cols)
    write_and_style_table(ws_report, center_df, today, n_camp_cols, n_pdcm_cols, 
                         start_row=3, table_num=1)
    
    # Calculate position for Table 2
    table1_rows = 3 + len(METRIC_HEADERS)  # title + group + subheader + data
    spacing = 4
    table2_start_row = 3 + table1_rows + spacing
    
    # Write and style Table 2 (IHO-wise with combined data)
    # For IHO table, we only have one section (combined), so pass n_cols - 1 as camp_cols
    iho_n_cols = len(iho_df.columns) - 1  # Exclude Metrics column
    write_and_style_table(ws_report, iho_df, today, iho_n_cols, 0,
                         start_row=table2_start_row, table_num=2)
    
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
    
    # UNCOMMENT BELOW BLOCK FOR MANUAL DATE INPUT (for testing)
    user_input = input("Enter date (DD/MM/YYYY) or press Enter for today: ").strip()
    if user_input:
      today = datetime.strptime(user_input, "%d/%m/%Y")
    else:
      today = datetime.today()
    
    # DEFAULT: Use today's date
    #today = datetime.today()
    
    #uri = "mongodb+srv://<user>:<pass>@<cluster-host>/?retryWrites=true&w=majority"
    _, path = create_report_clearmedi("mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0", today)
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
    
    def generate_report(self, target_date=None, output_dir=None, **kwargs):
        """Generate Clearmedi report with optimized performance"""
        if target_date is None:
            target_date = datetime.today()
        
        mongo_uri = kwargs.get('mongo_uri', self.mongo_uri)
        config_path = kwargs.get('config_path', self.config_path)
        config_dict = kwargs.get('config_dict', self.config_dict)
        
        if not mongo_uri:
            raise ValueError("MongoDB URI is required for Clearmedi report")
        
        try:
            return create_report_clearmedi(
                mongo_uri,
                target_date,
                config_path=config_path,
                config_dict=config_dict,
                output_dir=output_dir
            )
        except Exception as e:
            logger.error(f"Clearmedi report generation failed: {e}")
            raise
