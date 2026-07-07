"""
Export raw data of all NEW opportunity patients (camp + ip) from clearmedi DB to Excel.
"""
import pymongo
import pandas as pd
from datetime import datetime

MONGO_URI = "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0"

client = pymongo.MongoClient(MONGO_URI, tlsAllowInvalidCertificates=True)
db = client['clear_medi_prod']

print("Fetching NEW patients from DB...")

records = []
for p in db['patients'].find({'status': 'New', 'journey': {'$in': ['camp', 'ip']}}):
    # Flatten all top-level fields
    row = {}
    row['_id'] = str(p.get('_id', ''))
    row['patient_id'] = str(p.get('patient_id', ''))
    row['name'] = p.get('name', '')
    row['mobile'] = p.get('mobile', '')
    row['age'] = p.get('age', '')
    row['gender'] = p.get('gender', '')
    row['center'] = p.get('center', '')
    row['journey'] = p.get('journey', '')
    row['status'] = p.get('status', '')
    row['sub_status'] = p.get('sub_status', '')
    row['disease'] = p.get('disease', '')
    row['doctor'] = p.get('doctor', '')
    row['assigned_to'] = p.get('assigned_to', '')

    # visit date / camp date
    row['visit_date'] = p.get('visit_date', '')
    row['camp_date'] = p.get('camp_date', '')
    row['discharge_date'] = p.get('discharge_date', '')
    row['admission_date'] = p.get('admission_date', '')

    row['created_at'] = p.get('created_at', '')
    row['updated_at'] = p.get('updated_at', '')

    # Address
    address = p.get('address', {})
    if isinstance(address, dict):
        row['city'] = address.get('city', '')
        row['state'] = address.get('state', '')
        row['pincode'] = address.get('pincode', '')
    else:
        row['city'] = ''
        row['state'] = ''
        row['pincode'] = ''

    # remarks / notes
    row['remarks'] = p.get('remarks', '')
    row['notes'] = p.get('notes', '')

    # Any extra fields not covered above
    skip = {'_id', 'patient_id', 'name', 'mobile', 'age', 'gender', 'center', 'journey',
            'status', 'sub_status', 'disease', 'doctor', 'assigned_to', 'visit_date',
            'camp_date', 'discharge_date', 'admission_date', 'created_at', 'updated_at',
            'address', 'remarks', 'notes'}
    for k, v in p.items():
        if k not in skip:
            if isinstance(v, (dict, list)):
                row[k] = str(v)
            else:
                row[k] = v

    records.append(row)

print(f"  Fetched {len(records)} records.")

df = pd.DataFrame(records)

# Convert datetime columns to IST-friendly strings
for col in df.columns:
    if df[col].dtype == 'object':
        try:
            parsed = pd.to_datetime(df[col], errors='coerce', utc=True)
            if parsed.notna().sum() > len(df) * 0.3:
                df[col] = parsed.dt.tz_convert('Asia/Kolkata').dt.tz_localize(None)
        except Exception:
            pass

# Sort: journey, then center
df = df.sort_values(['journey', 'center', 'name'], na_position='last').reset_index(drop=True)

out_path = f"Clearmedi_NEW_Opportunities_Raw_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

print(f"Writing Excel to {out_path}...")
with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
    # All together
    df.to_excel(writer, sheet_name='All NEW Patients', index=False)

    # Camp sheet
    df_camp = df[df['journey'] == 'camp']
    df_camp.to_excel(writer, sheet_name='Camp', index=False)

    # IP sheet
    df_ip = df[df['journey'] == 'ip']
    df_ip.to_excel(writer, sheet_name='IP Post-Discharge', index=False)

    # Auto-size columns for all sheets
    from openpyxl.utils import get_column_letter
    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]
        for col_cells in ws.columns:
            max_len = max((len(str(c.value)) if c.value else 0) for c in col_cells)
            ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 40)

print(f"Done! Saved to: {out_path}")
client.close()
