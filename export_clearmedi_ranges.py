import os
from datetime import datetime
from clearmedi_script import create_report_clearmedi

def run_exports():
    mongo_uri = "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0"
    
    ranges = [
        ("01/05/2026", "23/05/2026"),
        ("01/06/2026", "23/06/2026"),
        ("01/06/2026", "07/06/2026"),
        ("08/06/2026", "14/06/2026"),
        ("15/06/2026", "23/06/2026")
    ]
    
    for start_str, end_str in ranges:
        start_dt = datetime.strptime(start_str, "%d/%m/%Y")
        end_dt = datetime.strptime(end_str, "%d/%m/%Y")
        
        print(f"Generating report from {start_str} to {end_str}...")
        try:
            df, path = create_report_clearmedi(
                uri=mongo_uri,
                start_date=start_dt,
                end_date=end_dt
            )
            print(f"Successfully generated: {path}")
            print(f"Data rows count: {len(df) if df is not None else 0}")
        except Exception as e:
            print(f"Error generating report for {start_str} to {end_str}: {e}")

if __name__ == "__main__":
    run_exports()
