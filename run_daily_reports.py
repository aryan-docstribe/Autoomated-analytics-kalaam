import argparse
import json
import os
import re
import subprocess
import sys
from datetime import datetime, timedelta


DEFAULT_REPORTS = [
    {
        "id": "daily_analytics",
        "script": "daily_analytics.py",
    },
    {
        "id": "counsellor_attempts_analysis",
        "script": "counsellor_attempts_analysis.py",
    },
    {
        "id": "yashoda_patient_engagement",
        "script": "yashoda_script.py",
    },
]


def parse_args():
    parser = argparse.ArgumentParser(
        description="Run interactive report scripts with supplied date inputs for n8n."
    )
    parser.add_argument("--start-date", help="Start date in DD-MM-YYYY format")
    parser.add_argument("--end-date", help="End date in DD-MM-YYYY format")
    parser.add_argument(
        "--reports",
        nargs="*",
        help="Subset of report ids to run. Defaults to all configured reports.",
    )
    parser.add_argument(
        "--python",
        default=sys.executable,
        help="Python executable to use for child scripts",
    )
    return parser.parse_args()


def default_dates():
    yesterday = datetime.now() - timedelta(days=1)
    date_str = yesterday.strftime("%d-%m-%Y")
    return date_str, date_str


def build_report_list(selected_ids):
    if not selected_ids:
        return DEFAULT_REPORTS
    selected = []
    valid_ids = {item["id"] for item in DEFAULT_REPORTS}
    for report_id in selected_ids:
        if report_id not in valid_ids:
            raise ValueError(f"Unknown report id: {report_id}")
        selected.append(next(item for item in DEFAULT_REPORTS if item["id"] == report_id))
    return selected


def extract_output_file(stdout_text):
    patterns = [
        r"File saved:\s*(.+\.xlsx)",
        r"Excel report saved:\s*(.+\.xlsx)",
        r"Report created:\s*(.+\.xlsx)",
    ]
    for pattern in patterns:
        match = re.search(pattern, stdout_text, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def run_report(report, python_executable, start_date, end_date):
    stdin_payload = f"{start_date}\n{end_date}\n"
    completed = subprocess.run(
        [python_executable, report["script"]],
        input=stdin_payload,
        text=True,
        capture_output=True,
        cwd=os.getcwd(),
        check=False,
    )

    output_file = extract_output_file(completed.stdout)
    return {
        "id": report["id"],
        "script": report["script"],
        "returncode": completed.returncode,
        "success": completed.returncode == 0,
        "output_file": output_file,
        "stdout": completed.stdout,
        "stderr": completed.stderr,
    }


def main():
    args = parse_args()
    start_date, end_date = args.start_date, args.end_date
    if not start_date or not end_date:
        start_date, end_date = default_dates()

    results = []
    overall_success = True

    for report in build_report_list(args.reports):
        result = run_report(report, args.python, start_date, end_date)
        overall_success = overall_success and result["success"]
        results.append(result)

    payload = {
        "start_date": start_date,
        "end_date": end_date,
        "generated_at": datetime.now().isoformat(),
        "overall_success": overall_success,
        "results": results,
    }
    print(json.dumps(payload, indent=2))
    sys.exit(0 if overall_success else 1)


if __name__ == "__main__":
    main()
