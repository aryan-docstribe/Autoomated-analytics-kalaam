import os
import json
import psycopg2
import psycopg2.extras
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv(dotenv_path="c:/Users/Aryan/OneDrive/Desktop/wp-web-Automated-analytics/.env")

def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    user = os.getenv('DB_USER', 'postgres')
    password = os.getenv('DB_PASSWORD')
    
    return psycopg2.connect(
        host=host,
        port=port,
        user=user,
        password=password,
        database="ramaiah-pilot"
    )

def is_ip_admission_advised(extracted_data):
    if not extracted_data or not isinstance(extracted_data, dict):
        return False
    raw_record = extracted_data.get("raw_record", {})
    if not isinstance(raw_record, dict):
        return False
    advice = raw_record.get("doctors_advice", {})
    if not isinstance(advice, dict):
        return False
    
    # Check if ip_recommendations has non-empty list of items
    ip_recs = advice.get("ip_recommendations", [])
    if isinstance(ip_recs, list):
        for item in ip_recs:
            if item and str(item).strip():
                return True
    return False

def export_cases():
    conn = get_db_connection()
    cur = conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    
    # Query to fetch cases where ip admission task is given
    # Joining visits_actions (where action_type='ip_admission'), patient_visits, prescriptions, patients
    query = """
    SELECT 
        p.id AS patient_id,
        COALESCE(p.client_uhid, p.uhid) AS client_uhid,
        p.name AS patient_name,
        pv.doctor_name,
        pv.department,
        pr.extracted_data,
        pr.ip_admission_advised
    FROM public.visits_actions va
    JOIN public.patient_visits pv ON pv.id = va.visit_id
    JOIN public.prescriptions pr ON pr.id = pv.prescription_id
    JOIN public.patients p ON p.id = va.patient_id
    WHERE va.action_type = 'ip_admission'
      AND va.workflow_type = 'ipd'
    ORDER BY pv.visit_date DESC NULLS LAST, pr.created_at DESC;
    """
    
    cur.execute(query)
    rows = cur.fetchall()
    
    # Create Excel Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "IP Admission Cases"
    
    # Style definitions
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10)
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    align_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="top", wrap_text=True)
    
    thin = Side(style="thin", color="D9D9D9")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    
    # Write headers
    headers = ["Patient ID", "Client UHID", "Patient Name", "Doctor", "Department", "extracted_data (JSON)"]
    ws.append(headers)
    
    # Style headers
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell
        
    seen_patients = set()
    written_count = 0
    
    for r in rows:
        pid = r['patient_id']
        if pid in seen_patients:
            continue
            
        ext = r['extracted_data']
        # Check if IP Admission is advised
        if is_ip_admission_advised(ext) or r['ip_admission_advised'] is True:
            seen_patients.add(pid)
            ext_str = json.dumps(ext, ensure_ascii=False) if ext else ""
            
            # Row data
            row_data = [
                str(pid),
                str(r['client_uhid']) if r['client_uhid'] else "",
                str(r['patient_name']) if r['patient_name'] else "",
                str(r['doctor_name']) if r['doctor_name'] else "",
                str(r['department']) if r['department'] else "",
                ext_str
            ]
            ws.append(row_data)
            written_count += 1
            
            # Style the newly added row
            row_idx = ws.max_row
            for col_idx in range(1, len(row_data) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = font_data
                cell.alignment = align_left
                cell.border = border_cell
                
    # Auto-adjust column widths
    col_widths = [38, 16, 28, 28, 22, 100]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
        
    output_path = "c:/Users/Aryan/OneDrive/Desktop/wp-web-Automated-analytics/ramaiah_ip_admission_cases.xlsx"
    wb.save(output_path)
    
    print(f"Successfully exported {written_count} unique cases to {output_path}")
    
    cur.close()
    conn.close()

if __name__ == "__main__":
    export_cases()
