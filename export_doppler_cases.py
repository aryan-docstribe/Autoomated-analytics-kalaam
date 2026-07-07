import os
import json
import psycopg2
import psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook

load_dotenv(dotenv_path="c:/Users/Aryan/OneDrive/Desktop/wp-web-Automated-analytics/.env")

def is_doppler_advised(extracted_data):
    if not extracted_data or not isinstance(extracted_data, dict):
        return False
    raw_record = extracted_data.get("raw_record", {})
    if not isinstance(raw_record, dict):
        return False
    advice = raw_record.get("doctors_advice", {})
    if not isinstance(advice, dict):
        return False
    
    # Check fields where tests are advised
    fields_to_check = [
        "radiology_tests_advised",
        "procedures",
        "lab_tests_advised",
        "ip_recommendations"
    ]
    
    for field in fields_to_check:
        items = advice.get(field, [])
        if isinstance(items, list):
            for item in items:
                if isinstance(item, str) and ("doppler" in item.lower() or "droppler" in item.lower()):
                    return True
    return False

def export_cases():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    user = os.getenv('DB_USER', 'postgres')
    password = os.getenv('DB_PASSWORD')
    
    conn = psycopg2.connect(
        host=host,
        port=port,
        user=user,
        password=password,
        database="ramaiah-pilot"
    )
    cur = conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    
    query = """
    SELECT 
        p.id AS patient_uuid,
        COALESCE(p.client_uhid, p.uhid) AS client_uhid,
        p.name AS patient_name,
        pv.doctor_name,
        pv.department,
        pr.extracted_data
    FROM public.prescriptions pr
    JOIN public.patients p ON p.id = pr.patient_id
    LEFT JOIN public.patient_visits pv ON pv.prescription_id = pr.id
    WHERE pr.extracted_data::text ILIKE '%doppler%' OR pr.form_data::text ILIKE '%doppler%'
    ORDER BY pr.created_at DESC;
    """
    
    cur.execute(query)
    rows = cur.fetchall()
    
    # Create a raw workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Doppler Cases"
    
    # Write headers
    headers = ["Patient ID", "Client UHID", "Patient Name", "Doctor", "Department", "extracted_data"]
    ws.append(headers)
    
    written_count = 0
    for r in rows:
        ext = r['extracted_data']
        # Check if doppler is advised (which corresponds to "doppler true")
        doppler_bool = is_doppler_advised(ext)
        
        # We can write both but we want to make sure the one that is true is highlighted or filtered
        # Since the user requested "droppler true ho jiska", we can filter or write a clean list.
        # Let's write the cases where doppler is true (i.e. doppler_bool is True).
        # But wait, let's write all cases that have it, but maybe filter by doppler_bool == True
        # to strictly satisfy "droppler true ho jiska". Let's write only the ones where it is advised, 
        # or we can write all and print out. Let's write the ones where doppler_bool is True.
        if doppler_bool:
            ext_data_str = json.dumps(ext, ensure_ascii=False) if ext else ""
            ws.append([
                str(r['patient_uuid']),
                str(r['client_uhid']),
                str(r['patient_name']),
                str(r['doctor_name']),
                str(r['department']),
                ext_data_str
            ])
            written_count += 1
            print(f"Adding case: {r['patient_name']} (Doppler Advised: True)")
        else:
            print(f"Skipping case (Doppler mentioned but not advised): {r['patient_name']}")
        
    output_path = "c:/Users/Aryan/OneDrive/Desktop/wp-web-Automated-analytics/ramaiah_color_doppler_cases.xlsx"
    wb.save(output_path)
    print(f"Exported {written_count} cases to: {output_path}")
    conn.close()

if __name__ == "__main__":
    export_cases()
