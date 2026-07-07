"""
May 2026 Call History Dump with Patient Demographics
Exports all call history for May 2026 enriched with patient name, age, phone,
doctor, department, and center from clear_medi_prod MongoDB.
"""
import os
import base64
from datetime import datetime
import pymongo
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from openpyxl.utils import get_column_letter
from Crypto.Cipher import AES
from Crypto.Protocol.KDF import PBKDF2
from Crypto.Util.Padding import unpad

FERNET_KEY = 'J5t-DSYZuyd3Q9KLg2ZHx_kbS3nYS7LkyV2FU0ekwuk='

def decrypt_phone(encrypted_data):
    if not encrypted_data:
        return ""
    try:
        aes_key = PBKDF2(FERNET_KEY, salt=b'', dkLen=32)
        cipher = AES.new(aes_key, AES.MODE_ECB)
        decoded = base64.b64decode(encrypted_data.encode())
        decrypted = cipher.decrypt(decoded)
        return unpad(decrypted, AES.block_size).decode()
    except Exception:
        return ""


MONGO_URI = "mongodb://rishav-2:rishav123@ac-yq8rgru-shard-00-00.7pi1njv.mongodb.net:27017,ac-yq8rgru-shard-00-01.7pi1njv.mongodb.net:27017,ac-yq8rgru-shard-00-02.7pi1njv.mongodb.net:27017/?replicaSet=atlas-og1x24-shard-0&ssl=true&authSource=admin&retryWrites=true&w=majority&appName=Cluster0"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "Files")

START_DATE = datetime(2026, 5, 1)
END_DATE   = datetime(2026, 5, 31, 23, 59, 59)


def get_mongo_client():
    return pymongo.MongoClient(
        MONGO_URI,
        tlsAllowInvalidCertificates=True,
        connectTimeoutMS=10000,
        serverSelectionTimeoutMS=10000,
        socketTimeoutMS=30000,
        maxPoolSize=50,
    )


def fetch_call_history(db, date_min, date_max):
    print("Fetching call history for May 2026...")
    col = db["call_history"]
    records = []
    for call in col.find({"updated_at": {"$gte": date_min, "$lte": date_max}}):
        records.append({
            "Patient ID":      call.get("patient_id", ""),
            "Call Status":     call.get("call_status", ""),
            "Call Reason":     call.get("call_reason", ""),
            "Call Sub Reason": call.get("call_sub_reason", ""),
            "Call Date":       call.get("updated_at"),
            "Follow Up Date":  call.get("follow_up_date", ""),
            "Remarks":         call.get("remarks", ""),
            "Agent Name":      call.get("updated_by", {}).get("name", "") if isinstance(call.get("updated_by"), dict) else call.get("updated_by", ""),
            "Center":          call.get("center", ""),
            "Journey":         call.get("journey", ""),
            "Workflow ID":     call.get("workflow_id", ""),
        })
    print(f"  {len(records)} call records fetched.")
    return pd.DataFrame(records)


def fetch_patient_demographics(db, patient_ids):
    print(f"Fetching demographics for {len(patient_ids)} unique patients...")
    col = db["patients"]
    demo = {}
    # patient_ids are plain strings matching _id field
    for p in col.find({"_id": {"$in": list(patient_ids)}}):
        pid = str(p.get("_id", ""))

        # Doctor and department live inside visit_filters
        visit_filters = p.get("visit_filters") or {}
        doctor     = visit_filters.get("doctor_name", "") or ""
        department = visit_filters.get("department", "") or ""

        # Fallback: check care_plan_filters for departments list
        if not department:
            cpf = p.get("care_plan_filters") or {}
            depts = cpf.get("departments", [])
            department = ", ".join(d for d in depts if d) if depts else ""

        plain_phone = p.get("phone", "") or ""
        encrypted_phone = p.get("phone_encrypted", "") or ""
        if not plain_phone and encrypted_phone:
            plain_phone = decrypt_phone(encrypted_phone)

        demo[pid] = {
            "Patient Name":        p.get("name", ""),
            "Age":                 p.get("age", ""),
            "Gender":              p.get("gender", ""),
            "Phone":               plain_phone,
            "Phone (Encrypted)":   encrypted_phone,
            "Email":               p.get("email", ""),
            "UHID":                p.get("client_patient_id", "") or p.get("uhid", ""),
            "Doctor":              doctor,
            "Department":          department,
            "Demo Center":         p.get("center", ""),
            "Workflow Status":     p.get("status", ""),
            "Workflow Sub Status": p.get("secondary_status", ""),
            "Last Visit Date":     visit_filters.get("visit_date", ""),
        }
    print(f"  {len(demo)} patient records fetched.")
    return demo


def enrich_calls_with_demographics(df_calls, demo):
    demo_df = pd.DataFrame.from_dict(demo, orient="index")
    demo_df.index.name = "Patient ID"
    demo_df = demo_df.reset_index()
    merged = df_calls.merge(demo_df, on="Patient ID", how="left")
    return merged


def style_and_write_excel(df, file_path):
    print("Writing Excel file...")
    os.makedirs(os.path.dirname(file_path), exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "May 2026 Call History"

    # Desired column order
    col_order = [
        "Patient ID", "UHID", "Patient Name", "Age", "Gender", "Phone", "Phone (Encrypted)", "Email",
        "Doctor", "Department", "Demo Center",
        "Center", "Journey",
        "Call Date", "Call Status", "Call Reason", "Call Sub Reason",
        "Follow Up Date", "Remarks", "Agent Name",
        "Workflow Status", "Workflow Sub Status", "Last Visit Date", "Workflow ID",
    ]
    # Only keep columns that actually exist in the df
    col_order = [c for c in col_order if c in df.columns]
    # Append any remaining columns not in order
    for c in df.columns:
        if c not in col_order:
            col_order.append(c)

    df = df[col_order].copy()

    # Convert timestamps to readable strings
    for col in ["Call Date", "Follow Up Date", "Last Visit Date"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce", utc=True)
            df[col] = df[col].dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
            df[col] = df[col].dt.strftime("%d-%b-%Y %H:%M").where(df[col].notna(), "")

    # Styles
    title_fill   = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
    header_fill  = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    demo_fill    = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")  # light green for demographics
    call_fill    = PatternFill(start_color="DEEAF1", end_color="DEEAF1", fill_type="solid")  # light blue for call cols
    border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    DEMO_COLS = {"Patient ID", "UHID", "Patient Name", "Age", "Gender", "Phone", "Phone (Encrypted)", "Email",
                 "Doctor", "Department", "Demo Center", "Workflow Status", "Workflow Sub Status", "Last Visit Date"}

    # Title row
    title_row = 1
    ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=len(col_order))
    tcell = ws.cell(row=title_row, column=1)
    tcell.value = "Clearmedi - May 2026 Call History with Patient Demographics"
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    tcell.font = Font(bold=True, color="FFFFFF", size=13)
    tcell.fill = title_fill
    for c in range(1, len(col_order) + 1):
        ws.cell(row=title_row, column=c).fill = title_fill
        ws.cell(row=title_row, column=c).border = border
    ws.row_dimensions[title_row].height = 26

    # Header row
    header_row = 2
    for c_idx, col_name in enumerate(col_order, 1):
        cell = ws.cell(row=header_row, column=c_idx)
        cell.value = col_name
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.border = border
    ws.row_dimensions[header_row].height = 30

    # Data rows
    for r_idx, row in enumerate(df.itertuples(index=False), start=3):
        for c_idx, (col_name, value) in enumerate(zip(col_order, row), 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.value = value if value == value else ""  # replace NaN
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
            cell.border = border
            if col_name in DEMO_COLS:
                cell.fill = demo_fill
            else:
                cell.fill = call_fill

    # Column widths
    col_widths = {
        "Patient ID": 28, "UHID": 16, "Patient Name": 22, "Age": 7, "Gender": 8,
        "Phone": 15, "Phone (Encrypted)": 30, "Email": 24, "Doctor": 22, "Department": 20, "Demo Center": 16,
        "Center": 14, "Journey": 10, "Call Date": 18, "Call Status": 14,
        "Call Reason": 18, "Call Sub Reason": 18, "Follow Up Date": 18,
        "Remarks": 45, "Agent Name": 18, "Workflow Status": 18,
        "Workflow Sub Status": 20, "Last Visit Date": 18, "Workflow ID": 28,
    }
    for c_idx, col_name in enumerate(col_order, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = col_widths.get(col_name, 18)

    # Freeze header rows
    ws.freeze_panes = "A3"

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    total = len(df)
    connected = (df["Call Status"] == "Connected").sum() if "Call Status" in df.columns else 0
    unique_patients = df["Patient ID"].nunique() if "Patient ID" in df.columns else 0

    summary_data = [
        ("Report Period", "01-May-2026 to 31-May-2026"),
        ("Total Call Records", total),
        ("Unique Patients Called", unique_patients),
        ("Calls Connected", int(connected)),
        ("Connection Rate", f"{round(connected * 100 / total, 1)}%" if total else "0%"),
    ]
    if "Call Reason" in df.columns:
        for reason, cnt in df["Call Reason"].value_counts().items():
            summary_data.append((f"Call Reason: {reason}", int(cnt)))
    if "Center" in df.columns:
        for center, cnt in df["Center"].value_counts().items():
            summary_data.append((f"Center: {center}", int(cnt)))
    if "Journey" in df.columns:
        for journey, cnt in df["Journey"].value_counts().items():
            summary_data.append((f"Journey: {journey}", int(cnt)))

    ws2.cell(row=1, column=1).value = "Metric"
    ws2.cell(row=1, column=2).value = "Value"
    for cell in [ws2.cell(row=1, column=1), ws2.cell(row=1, column=2)]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r, (metric, value) in enumerate(summary_data, start=2):
        ws2.cell(row=r, column=1).value = metric
        ws2.cell(row=r, column=2).value = value
        ws2.cell(row=r, column=1).border = border
        ws2.cell(row=r, column=2).border = border
    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 25

    wb.save(file_path)
    wb.close()
    print(f"Excel saved to: {file_path}")


def main():
    client = get_mongo_client()
    db = client["clear_medi_prod"]

    try:
        df_calls = fetch_call_history(db, START_DATE, END_DATE)

        if df_calls.empty:
            print("No call records found for May 2026.")
            return

        # Patient IDs are plain strings matching patients._id
        patient_ids = df_calls["Patient ID"].dropna().unique().tolist()

        demo = fetch_patient_demographics(db, patient_ids)

        # Normalize patient IDs in df to strings for merge
        df_calls["Patient ID"] = df_calls["Patient ID"].astype(str)
        # Normalize demo keys to strings too (already string keys from fetch)
        df_enriched = enrich_calls_with_demographics(df_calls, demo)

        os.makedirs(OUTPUT_DIR, exist_ok=True)
        file_path = os.path.join(OUTPUT_DIR, "May_2026_Call_History_with_Demographics.xlsx")
        style_and_write_excel(df_enriched, file_path)
        print(f"\nDone! {len(df_enriched)} rows exported.")
        print(f"File: {file_path}")

    finally:
        client.close()


if __name__ == "__main__":
    main()
