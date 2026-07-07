
import pandas as pd
import numpy as np
import datetime
import re
import csv
pd.set_option('display.max_columns', None)
pd.set_option('display.max_rows', None)
month_to_filter = 2
# Get today's date
today = datetime.date.today()
# Extract the day, month, and year
day = today.day
month = today.strftime("%b")
year = today.year
lab_path = ""
med_path = ""
pres_path = r"/home/azurevm/sarthak/Max/blk_ip_june.xlsx"
radio_path = ""
try:
    lab = pd.read_excel(lab_path, engine="pyxlsb",header=1)
except Exception as e:
    lab = None
    print(f"Error reading file : {e}")
try:
    med = pd.read_excel(med_path, engine="pyxlsb")
except Exception as e:
    med = None
    print(f"Error reading file : {e}")
try:
    pres = pd.read_excel(pres_path,header=0)
except Exception as e:
    pres = None
    print(f"Error reading file : {e}")
try:
    radio = pd.read_excel(radio_path, engine="pyxlsb",header=1)
except Exception as e:
    radio = None
    print(f"Error reading file : {e}")
def convert_age(age):
    age = str(age).strip().lower()

    match = re.findall(r'\d+', age)
    value = int(match[0]) if match else None

    if 'y' in age or 'year' in age:
        return value

    elif 'm' in age or 'month' in age:
        return 1

    elif 'd' in age or 'day' in age:
        return 1

    # plain numeric age with no unit suffix (e.g. "25") — treat as years
    elif value is not None:
        return value

    else: return None

def clean_mobile_number(num):
    if pd.isna(num):
        return np.nan
    digits = re.sub(r'\D','',str(num))
    if len(digits)==10:
        return digits
    return np.nan

def fill_doctor_department(g):
    g = g.copy()
    if g.empty:
        return g
    has_doc = g['Doctor_Name'].astype(str).str.strip().ne('') & g['Doctor_Name'].notna()
    has_dept = g['Department'].astype(str).str.strip().ne('') & g['Department'].notna()
    mask_both = has_doc & has_dept

    if mask_both.any():
        row = g.loc[mask_both].iloc[0]
        #row = g.loc[completeness.idxmax()]
    else:
        completeness = g[['Doctor_Name','Department']].notna().sum(axis=1)
        if completeness.empty or completeness.max() == 0:
            return g
        pos = int(completeness.values.argmax())
        row = g.iloc[pos]

    doc = row['Doctor_Name']
    dept = row['Department']

    #g['Doctor_Name'] = g['Doctor_Name'].where(has_doc, doc)
    #g['Department'] = g['Department'].where(has_dept, dept)
    g.loc[~has_doc, 'Doctor_Name'] = doc
    g.loc[~has_dept,'Department'] = dept
    return g

def merge_numbers(m1, m2):
    m1 = str(m1).strip() if pd.notna(m1) else ''
    m2 = str(m2).strip() if pd.notna(m2) else ''
    # Case 1: both same and not blank
    if m1 and m2 and m1 == m2:
        return m1
    # Case 2: one blank
    elif m1 and not m2:
        return m1
    elif m2 and not m1:
        return m2
    # Case 3: both different and not blank
    elif m1 and m2:
        return f"{m1}, {m2}"
    # Case 4: both blank
    else:
        return None
if lab is not None:
    print("Lab Shape before cleaning:", lab.shape)
    lab.rename({"Test Name":"Panel_Name","Parameter Name":"Test_Name","Result":"Test_Value","Age On Varify":"Patient_Age","UHid":"Patient_ID","Billed Datetime":"Visit_Date"},axis=1,inplace=True)
    lab['Center'] = np.where(lab['hsplocationid'] == 12, 'Max Gurgaon',np.where(lab['hsplocationid'] == 67, 'BLK Hospital', None))
    lab_columns = ["Center","Patient_ID","Patient_Age","Visit_Date","Panel_Name","Test_Name","Test_Value"]
    lab = lab[lab_columns]
    # Convert Visit_Date safely, handling mixed formats
    def convert_excel_date(val):
        if pd.isna(val):
            return np.nan
        try:
            if isinstance(val,(int,float)):
                return pd.to_datetime('1899-12-30') + pd.to_timedelta(val, 'D')
            return pd.to_datetime(val,errors='coerce')
        except Exception:
            return np.nan
    lab['Visit_Date'] = lab['Visit_Date'].apply(convert_excel_date)
    #lab['Visit_Date'] = pd.to_datetime(lab['Visit_Date'], format='mixed', errors='coerce')
    lab = lab[lab['Visit_Date'].dt.month == month_to_filter]
    print("\n Sample lab dates:",lab['Visit_Date'].head(10))
    print("\n Date Type:",lab['Visit_Date'].dtype)

    # Now format to dd/mm/yyyy
    lab['Visit_Date'] = lab['Visit_Date'].dt.date
    lab['Patient_Age'] = lab['Patient_Age'].apply(convert_age)
    print("\nLab Shape after cleaning:",lab.shape)
if med is not None:
    print("Med shape before cleaning:",med.shape)
    med.rename({"CompanyTypeName":"Customer_Type","address3":"Center","DoctorName":"Doctor_Name","BillDate":"Visit_Date","PatientName":"Patient_Name","MAXID":"Patient_ID","itemname":"Medications","Specialisation":"Department"},axis=1,inplace=True)
    med["Center"] = med["Center"].replace({"Gurgaon":"Max Gurgaon"})
    med_columns = ["Center","Patient_ID","Patient_Name","Visit_Date","Doctor_Name","Department","Medications","Customer_Type"]
    med = med[med_columns]
    # Convert Visit_Date safely, handling mixed formats
    #med['Visit_Date'] = pd.to_datetime(med['Visit_Date'], format='mixed', errors='coerce')
    def convert_excel_date(val):
        if pd.isna(val):
            return np.nan
        try:
            if isinstance(val,(int,float)):
                return pd.to_datetime('1899-12-30') + pd.to_timedelta(val, 'D')
            return pd.to_datetime(val,errors='coerce')
        except Exception:
            return np.nan
    med['Visit_Date'] = med['Visit_Date'].apply(convert_excel_date)
    med = med[med['Visit_Date'].dt.month == month_to_filter]
    # Now format to dd/mm/yyyy
    med['Visit_Date'] = med['Visit_Date'].dt.date
    def clean_med_series(s: pd.Series) -> pd.Series:
        """Trim, remove empty strings and normalize spaces."""
        s = s.dropna().astype(str).str.strip()
        s = s[s != ""]
        s = s.str.replace(r'\s+', ' ', regex=True)
        return s
    def dept_med_block(group: pd.DataFrame) -> str:
        """Return the department-wise medication block for a single (Patient_ID, Visit_Date) group."""
        blocks = []
        # iterate departments in appearance order
        for dept in group['Department'].dropna().astype(str).unique():
            sub = group[group['Department'] == dept]
            meds = clean_med_series(sub['Medications'])
            if meds.empty:
                continue
            # keep unique meds in original order
            uniques = list(dict.fromkeys(meds.tolist()))
            block = f"{dept}:\n" + ", ".join(uniques)
            blocks.append(block)
        # separate departments by a blank line
        return "\n\n".join(blocks)
    # aggregate dataframe
    agg_funcs = {
        'Center': lambda x: x.dropna().astype(str).iloc[0] if len(x.dropna()) > 0 else np.nan,
        'Patient_Name': lambda x: x.dropna().astype(str).iloc[0] if len(x.dropna()) > 0 else np.nan,
        'Doctor_Name': lambda x: x.dropna().astype(str).iloc[0] if len(x.dropna()) > 0 else np.nan,
        'Department': lambda x: x.dropna().astype(str).iloc[0] if len(x.dropna()) > 0 else np.nan,
        'Customer_Type': lambda x: x.dropna().astype(str).iloc[0] if len(x.dropna()) > 0 else np.nan
    }
    # first group to create the medication blocks
    #med_blocks = med.groupby(['Patient_ID', 'Visit_Date']).apply(dept_med_block).reset_index()
    #med_blocks = med.groupby(['Patient_ID','Visit_Date'], group_keys=False).apply(lambda g: pd.Series({'Medications_By_Department':dept_med_block(g)})).reset_index()
    #med_blocks = med_blocks.rename(columns={0: 'Medications_By_Department'})
    print("med.columns:", med.columns.tolist())
    print("Departments (unique):", med['Department'].dropna().astype(str).unique()[:10])
    groups = med.groupby(['Patient_ID','Visit_Date'])
    rows = []
    for (pid, vdate), g in groups:
        block_text = dept_med_block(g)
        rows.append({
            'Patient_ID':pid,
            'Visit_Date':vdate,
            'Medications_By_Department':block_text
        })
    med_blocks = pd.DataFrame(rows)
    # keep unique meds in original order
    # then produce one-row-per-(Patient_ID,Visit_Date) with chosen aggregations
    base = med.groupby(['Patient_ID', 'Visit_Date']).agg(agg_funcs).reset_index()
    # merge the blocks in
    result = base.merge(med_blocks, on=['Patient_ID', 'Visit_Date'], how='left')
    # rename or reorder columns as needed
    cols_order = ['Center', 'Patient_ID', 'Patient_Name', 'Visit_Date', 'Doctor_Name',
                'Department', 'Medications_By_Department','Customer_Type']
    med = result[[c for c in cols_order if c in result.columns]]
    med.rename({"Medications_By_Department":"Medications"},axis=1,inplace=True)
    print("Med shape after cleaning:",med.shape)
if radio is not None:
    print("Radio shape before cleaning:",radio.shape)
    radio.rename({"Test Name":"Test_Name","Parameter Name":"Result_Type","Result2":"Test_Value","Age On Varify":"Patient_Age","UHid":"Patient_ID","Billed Datetime":"Visit_Date"},axis=1,inplace=True)
    radio['Center'] = np.where(radio['hsplocationid'] == 12, 'Max Gurgaon',np.where(radio['hsplocationid'] == 67, 'BLK Hospital', None))
    radio_columns = ["Center","Patient_ID","Patient_Age","Visit_Date","Test_Name","Result_Type","Test_Value"]
    radio = radio[radio_columns]
    # Convert Visit_Date safely, handling mixed formats
    #radio['Visit_Date'] = pd.to_datetime(radio['Visit_Date'], format='mixed', errors='coerce')
    def convert_excel_date(val):
        if pd.isna(val):
            return np.nan
        try:
            if isinstance(val,(int,float)):
                return pd.to_datetime('1899-12-30') + pd.to_timedelta(val, 'D')
            return pd.to_datetime(val,errors='coerce')
        except Exception:
            return np.nan
    radio['Visit_Date'] = radio['Visit_Date'].apply(convert_excel_date)
    radio = radio[radio['Visit_Date'].dt.month == month_to_filter]
    print("\n Sample radio dates:",radio['Visit_Date'].head(10))
    print("\n Date Type:",radio['Visit_Date'].dtype)
    radio = radio[radio['Visit_Date'].dt.month == month_to_filter]
    # Now format to dd/mm/yyyy
    radio['Visit_Date'] = radio['Visit_Date'].dt.date
    radio['Patient_Age'] = radio['Patient_Age'].apply(convert_age)
    cols_for_json = ['Visit_Date', 'Test_Name', 'Result_Type', 'Test_Value']
    def make_lowercase_records(df, cols):
        """Convert dataframe subset to list of dicts with lowercase keys."""
        records = df[cols].to_dict('records')
        return [{k.lower(): v for k, v in rec.items()} for rec in records]
    radio_grouped = (
        radio.groupby('Patient_ID', as_index=False)
        .apply(
            lambda g: pd.Series({
                'Center': g['Center'].iloc[0],
                'Patient_Age': g['Patient_Age'].iloc[0],
                'Imaging_Results': make_lowercase_records(g, cols_for_json)
            })
        )
    )
    radio = radio_grouped
    print("Radio shape after cleaning:",radio.shape)

if pres is not None:
    print("Pres shape before cleaning:",pres.shape)
    print(pres.columns)
    if 'Consult Date' in pres.columns and 'date' in pres.columns:
        pres = pres.drop(columns=['Consult Date'])
    pres.rename({"Patient Name":"Patient_Name","PatientName":"Patient_Name","age":"Patient_Age","Age":"Patient_Age","sex":"Patient_Gender","Gender":"Patient_Gender","registrationno":"Patient_ID","PPhone":"Secondary_Mobile_Number","Pcellno":"Mobile_Number","Consult Date":"Visit_Date","date":"Visit_Date","Specialisation":"Department","Doctor Name":"Doctor_Name","DoctorName":"Doctor_Name","Channel Name":"Customer_Type","ChannelName":"Customer_Type"},axis=1,inplace=True)
    print(pres.columns)
    for col in ['Mobile_Number','Secondary_Mobile_Number']:
        pres[col] = pres[col].astype(str).str.extract(r'(\d+)',expand=False).replace('',np.nan)
        pres[col] = pd.to_numeric(pres[col],errors='coerce').dropna().astype('Int64').astype(str)
        #pres[col] = pres[col].apply(clean_mobile_number)

    pres['Combined_Number'] = pres.apply(lambda x: merge_numbers(x['Mobile_Number'], x['Secondary_Mobile_Number']), axis=1)
    pres = pres.drop(['Mobile_Number', 'Secondary_Mobile_Number'], axis=1)
    pres.rename({"Combined_Number":"Mobile_Number"},axis=1,inplace=True)
    pres = pres[pres['EPStatus']=='EP']
    print("Pres shape after EP filter:",pres.shape)
    #print("Pres Columns:",pres.columns.tolist())
    #print("Sample Pres:",pres['Isadmission'].head(30).apply(lambda x: repr(x)).tolist())
    #print("Value Counts (raw):\n", pres['Isadmission'].value_counts(dropna=False).head(50))
    #pres['Isadmission'] = pres['Isadmission'].astype(str)
    #print("Value Counts (after conversion):\n", pres['Isadmission'].astype(str).str.strip().value_counts(dropna=False).head(50))
    #pres['Isadmission'] = pres['Isadmission'].astype(str).str.replace('\u00A0',' ',regex=False).str.replace('\u200B','',regex=False).str.strip()
    #pres['Isadmission'] = pd.to_numeric(pres['Isadmission'],errors='coerce')
    #pres = pres[(pres['Isadmission']==1) | (pres['Isadmission']==3)]
    #pres = pres[(pres['Isadmission']==1)]
    pres['Patient_Age'] = pres['Patient_Age'].apply(convert_age)
    if 'Admit Date Time' in pres.columns:
        pres = pres[pres['Admit Date Time'].isna() | (pres['Admit Date Time'].astype(str).str.strip() == "")]
    # make sure Visit_Date is parsed to datetime first
    #pres['Visit_Date'] = pd.to_datetime(pres['Visit_Date'], errors='coerce')
    def convert_excel_date(val):
        if pd.isna(val):
            return np.nan
        try:
            if isinstance(val,(int,float)):
                return pd.to_datetime('1899-12-30') + pd.to_timedelta(val, 'D')
            return pd.to_datetime(val,errors='coerce')
        except Exception:
            return np.nan
    pres['Visit_Date'] = pres['Visit_Date'].apply(convert_excel_date)
    #pres = pres[pres['Visit_Date'].dt.month == month_to_filter]
    print("\n Sample lab dates:",pres['Visit_Date'].head(10))
    print("\n Date Type:",pres['Visit_Date'].dtype)
    print(pres.shape)
    #pres = pres[pres['Visit_Date'].dt.month == month_to_filter]
    print(pres.shape)
    # normalize to date only (so grouping is by day)
    pres['Visit_Date_date'] = pres['Visit_Date'].dt.date
    # --- identify the columns to merge into Clinical_Note ---
    # these column names are inclusive start->end as per your list
    start_col = 'otheradvice'
    end_col = 'Other_Medication_freetext'
    cols = list(pres.columns)
    try:
        i1 = cols.index(start_col)
        i2 = cols.index(end_col)
    except ValueError as e:
        raise ValueError(f"Could not find start/end columns: {e}")
    merge_cols = cols[i1:i2+1]  # inclusive slice
    # helper to create a single block text for a row
    def create_block(row):
        parts = []
        # optional: include department header per-row (if you want department name as section header)
        dept = row.get('Department') if 'Department' in row else None
        if dept and pd.notna(dept):
            parts.append(f"Department_Name: {dept}")
        for c in merge_cols:
            val = row.get(c)
            # skip empty / NaN
            if pd.isna(val) or (isinstance(val, str) and val.strip() == ''):
                continue
            # include the column name and its value
            parts.append(f"{c}: {val}")
        # join with two newlines so sections are readable
        return "\n".join(parts).strip()
    # create a column that stores that row's clinical block
    pres['_clinical_block'] = pres.apply(create_block, axis=1)
    # group by Patient_ID and Visit_Date_date
    group_cols = ['Patient_ID', 'Visit_Date_date']
    agg_first_cols = [
        'Patient_Name',"Patient_Age","Patient_Gender", 'hsplocationid', 'Visit_Date', 'Doctor_Name', 'Customer_Type',
        'Mobile_Number'  # add any other columns you'd like to keep a representative value for
    ]
    # ensure these exist (filter)
    agg_first_cols = [c for c in agg_first_cols if c in pres.columns]
    def agg_group(g):
        # Combine clinical blocks from all rows in the group, preserving order of appearance
        blocks = [b for b in g['_clinical_block'].tolist() if b and str(b).strip() != '']
        clinical_note = "\n\n".join(blocks).strip() if blocks else np.nan
        # choose one department (first non-null)
        departments = g['Department'].dropna().astype(str).str.strip()
        department_val = departments.iloc[0] if len(departments) > 0 else np.nan
        # take first non-null for the "first" columns we want to keep
        first_vals = {c: (g[c].dropna().iloc[0] if g[c].dropna().shape[0] > 0 else np.nan) for c in agg_first_cols}
        # Build the result row
        out = {
            'Patient_ID': g.name[0],
            'Visit_Date_date': g.name[1],
            'Department': department_val,
            'Clinical_Note': clinical_note
        }
        out.update(first_vals)
        return pd.Series(out)
    merged = pres.groupby(group_cols, sort=False).apply(agg_group).reset_index(drop=True)
    # If you want Visit_Date as dd/mm/YYYY for the output date column:
    merged['Visit_Date'] = pd.to_datetime(merged['Visit_Date'])  # convert if not already
    # many rows may have NaT for visit_date if first one was NaT; fallback: use Visit_Date_date to produce string
    merged['Visit_Date_final'] = merged['Visit_Date'].dt.date
    merged.loc[merged['Visit_Date_final'].isna(), 'Visit_Date_final'] = pd.to_datetime(merged['Visit_Date_date']).dt.strftime('%d/%m/%Y')
    # final tidy up: drop intermediate cols and rename
    merged = merged.drop(columns=['Visit_Date', 'Visit_Date_date'])
    merged = merged.rename(columns={'Visit_Date_final': 'Visit_Date'})
    # reorder columns for readability
    cols_order = ['Patient_ID', 'Patient_Name', 'Visit_Date', 'Department', 'Clinical_Note'] + [c for c in agg_first_cols if c not in ['Patient_Name','Visit_Date']]
    cols_order = [c for c in cols_order if c in merged.columns]
    merged = merged[cols_order]
    pres = merged
    pres['Center'] = np.where(pres['hsplocationid'] == 12, 'Max Gurgaon',np.where(pres['hsplocationid'] == 67, 'BLK Hospital', None))
    # merged is your final dataframe: one row per patient_id + date with Clinical_Note merged
    if med is not None:
        df_med = med[~med['Patient_ID'].isin(pres['Patient_ID'])]
        med = med[med['Patient_ID'].isin(pres['Patient_ID'])]
        df_med.reset_index(drop=True,inplace=True)
        med.reset_index(drop=True,inplace=True)
        df_pres = pres.merge(med[['Patient_ID','Visit_Date','Medications','Department','Doctor_Name','Patient_Name','Customer_Type']],on = ['Patient_ID','Visit_Date'],how='outer')
        df_pres['Patient_Name'] = df_pres['Patient_Name_x'].combine_first(df_pres['Patient_Name_y'])
        df_pres['Doctor_Name'] = df_pres['Doctor_Name_x'].combine_first(df_pres['Doctor_Name_y'])
        df_pres['Department'] = df_pres['Department_x'].combine_first(df_pres['Department_y'])
        df_pres['Customer_Type'] = df_pres['Customer_Type_x'].combine_first(df_pres['Customer_Type_y'])
        df_pres = df_pres.drop(columns=[
            'Patient_Name_x', 'Patient_Name_y',
            'Doctor_Name_x', 'Doctor_Name_y',
            'Department_x', 'Department_y',
            'Customer_Type_x', 'Customer_Type_y'
        ], errors='ignore')
    else:
        df_med = None
        df_pres = pres
        df_pres['Medications'] = ''
    if lab is not None:
        df_lab = lab[~lab['Patient_ID'].isin(df_pres['Patient_ID'])]
        lab = lab[lab['Patient_ID'].isin(df_pres['Patient_ID'])]
        df_lab.reset_index(drop=True,inplace=True)
        lab.reset_index(drop=True,inplace=True)
        df_pres = df_pres.merge(lab[['Patient_ID','Patient_Age','Visit_Date','Panel_Name','Test_Name','Test_Value']],on = ['Patient_ID','Visit_Date'],how='outer')
    else:
        df_lab = None
        df_pres['Panel_Name'] = 'No Test'
        df_pres['Test_Name'] = 'No Test'
        df_pres['Test_Value'] = '-'
    if radio is not None:
        df_radio = radio[~radio['Patient_ID'].isin(df_pres['Patient_ID'])]
        radio = radio[radio['Patient_ID'].isin(df_pres['Patient_ID'])]
        df_radio.reset_index(drop=True,inplace=True)
        radio.reset_index(drop=True,inplace=True)
        df_pres = df_pres.merge(radio[['Patient_ID','Patient_Age','Imaging_Results']],on = ['Patient_ID'],how='outer')
        df_pres['Patient_Age'] = df_pres['Patient_Age_x'].combine_first(df_pres['Patient_Age_y'])
        df_pres.drop(columns=['Patient_Age_x','Patient_Age_y'],inplace=True)
    else:
        df_radio = None
        #df_pres['Imaging_Results'] == '[]'
    #cols_to_fill = ['Mobile_Number', 'Patient_Name', 'Doctor_Name', 'Department', 'Customer_Type', 'Patient_Age','Center','Patient_Gender']
    #df_pres[cols_to_fill] = df_pres.groupby('Patient_ID')[cols_to_fill].transform(lambda x: x.ffill().bfill())
    stable_cols = ['Mobile_Number', 'Patient_Name', 'Customer_Type', 'Patient_Age','Center']
    df_pres[stable_cols] = df_pres.groupby('Patient_ID', group_keys=False)[stable_cols].apply(lambda g: g.ffill().bfill())
    #df_pres = df_pres.groupby(['Patient_ID','Visit_Date'], group_keys=False, dropna=False).apply(fill_doctor_department, include_groups=False)
    #df_pres['Patient_Gender'] = 'other'
    df_pres['Patient_Age'] = df_pres['Patient_Age'].fillna('').apply(lambda x: str(int(float(x))) if str(x).replace('.', '', 1).isdigit() else str(x))
    print("Df Pres shape after cleaning:",df_pres.shape)
    columns_required = ['Center','Patient_ID','Patient_Name','Patient_Age','Patient_Gender','Mobile_Number','Visit_Date','Doctor_Name','Department','Clinical_Note','Customer_Type']
    df_pres = df_pres[columns_required]
    df_pres['Visit_Date'] = pd.to_datetime(df_pres['Visit_Date'],errors='coerce',dayfirst=True)
    df_pres = df_pres.sort_values(['Patient_ID','Visit_Date'])
    #mask_valid = (df_pres['Doctor_Name'].astype(str).str.strip().ne('') & df_pres['Doctor_Name'].notna() & df_pres['Department'].astype(str).str.strip().ne('') & df_pres['Department'].notna())
    #df_pres[['Doctor_Name','Department']] = df_pres.groupby('Patient_ID',group_keys=False).apply(lambda g: g.assign(Doctor_Name = g.loc[mask_valid[mask_valid.index.isin(g.index)],'Doctor_Name'].ffill().reindex(g.index,method='ffill'),Department = g.loc[mask_valid[mask_valid.index.isin(g.index)],'Department'].ffill().reindex(g.index,method='ffill')))
    valid_pair = df_pres['Doctor_Name'].notna() & df_pres['Doctor_Name'].astype(str).str.strip().ne('') & df_pres['Department'].notna() & df_pres['Department'].astype(str).str.strip().ne('')
    df_pres['DocDept_Pair'] = None
    df_pres.loc[valid_pair, 'DocDept_Pair'] = (df_pres.loc[valid_pair, 'Doctor_Name'].astype(str).str.strip() + '||'  + df_pres.loc[valid_pair,'Department'].astype(str).str.strip())
    df_pres['DocDept_Pair'] = df_pres.groupby('Patient_ID')['DocDept_Pair'].ffill()
    mask_missing_doc = df_pres['Doctor_Name'].isna() | (df_pres['Doctor_Name'].astype(str).str.strip() == '')
    mask_missing_dept = df_pres['Department'].isna() | (df_pres['Department'].astype(str).str.strip() == '')
    src = df_pres['DocDept_Pair']
    df_pres.loc[mask_missing_doc & src.notna(),'Doctor_Name'] = src.str.split('||',n=1).str[0]
    df_pres.loc[mask_missing_dept & src.notna(),'Department'] = src.str.split('||',n=1).str[1]
    #df_pres.loc[mask_missing_doc,'Doctor_Name'] = df_pres.loc[mask_missing_doc, 'DocDept_Pair'].str.split('||').str[0]
    #df_pres.loc[mask_missing_doc,'Department'] = df_pres.loc[mask_missing_doc, 'DocDept_Pair'].str.split('||').str[1]
    df_pres = df_pres.drop(columns=['DocDept_Pair'])
    df_pres['Visit_Date'] = df_pres['Visit_Date'].dt.strftime("%d/%m/%Y")
    df_pres['Mobile_Number'] = df_pres['Mobile_Number'].astype(str)
    df_pres['Patient_Age'] = df_pres['Patient_Age'].astype(str)
for col in ['Patient_Age','Mobile_Number']:
    df_pres[col] = df_pres[col].astype(str).str.strip().replace(['','nan','None'],np.nan)
df_pres = df_pres.dropna(subset=['Patient_Age','Mobile_Number'], how='any')
print("Final shape:", df_pres.shape)
#df_pres = df_pres:[df_pres['Center']=='BLK Hospital']
df_pres.to_excel(f"/home/azurevm/sarthak/ipd_data_{month}_{day}_new_2.xlsx",index=False)
print("Data Saved")
