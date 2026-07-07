# gwalior_ip_new_patients.py
# Export Gwalior IP patients with status=New and secondary_status(final status)=New.
# Columns: UHID, Name, Department, Phone, Doctor Name, Last Visit Date
import pymongo
import pandas as pd
from encrypt_decrypt_mobile_number import decrypt_data

URI = "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0"
FERNET_KEY = 'J5t-DSYZuyd3Q9KLg2ZHx_kbS3nYS7LkyV2FU0ekwuk='


def safe_decrypt(enc):
    enc = str(enc or '').strip()
    if not enc:
        return ''
    try:
        return decrypt_data(enc, FERNET_KEY)
    except Exception:
        return ''


def main():
    client = pymongo.MongoClient(URI, tlsAllowInvalidCertificates=True)
    db = client['clear_medi_prod']

    query = {
        'center': 'Gwalior',
        'journey': 'ip',
        'status': 'New',
        'secondary_status': 'New',
    }

    records = []
    for p in db['patients'].find(query):
        vf = p.get('visit_filters') or {}
        pid = str(p['_id'])

        # Latest ip_visits record (cross table) — has department + discharge_date
        visits = list(db['ip_visits'].find({'patient_id': pid}))
        visits.sort(key=lambda v: str(v.get('visit_date') or ''), reverse=True)
        latest = visits[0] if visits else {}

        # department: try ip_visits, then patients.visit_filters, then care_plan_filters
        dept = (latest.get('department') or '').strip() or (vf.get('department') or '').strip()
        if not dept:
            cpf_depts = [d for d in ((p.get('care_plan_filters') or {}).get('departments') or []) if d]
            dept = cpf_depts[0] if cpf_depts else ''

        # phone: plaintext if present, else decrypt phone_encrypted (same Fernet logic)
        phone = (p.get('phone') or '').strip() or safe_decrypt(p.get('phone_encrypted'))

        records.append({
            'UHID': p.get('client_patient_id', ''),
            'Name': p.get('name', ''),
            'Department': dept,
            'Phone': phone,
            'Doctor Name': vf.get('doctor_name', '') or latest.get('doctor_name', ''),
            'Last Visit Date': vf.get('visit_date', '') or latest.get('visit_date', ''),
            'Discharge Date': latest.get('discharge_date', ''),
            'Status': p.get('status', ''),
            'Secondary Status': p.get('secondary_status', ''),
            'Journey': p.get('journey', ''),
        })

    client.close()

    df = pd.DataFrame(records, columns=[
        'UHID', 'Name', 'Department', 'Phone', 'Doctor Name', 'Last Visit Date',
        'Discharge Date', 'Status', 'Secondary Status', 'Journey'
    ])

    if not df.empty:
        df['Last Visit Date'] = pd.to_datetime(df['Last Visit Date'], errors='coerce')
        df['Discharge Date'] = pd.to_datetime(df['Discharge Date'], errors='coerce')

    out_path = 'Gwalior_IP_New_Patients.xlsx'
    try:
        df.to_excel(out_path, index=False)
    except PermissionError:
        from datetime import datetime
        out_path = f'Gwalior_IP_New_Patients_{datetime.now():%H%M%S}.xlsx'
        df.to_excel(out_path, index=False)
        print("(original file was open in Excel; wrote a new copy)")
    print(f"Saved {len(df)} patients to {out_path}")
    print(df.head(10).to_string())


if __name__ == "__main__":
    main()
