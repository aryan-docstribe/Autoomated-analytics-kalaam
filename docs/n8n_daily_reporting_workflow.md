# Daily Reporting Approval Workflow for n8n

## Objective

Automate daily reporting so that every day at 10:00 PM IST:

1. n8n triggers the workflow.
2. Python reporting scripts run automatically.
3. Excel reports are generated.
4. Selected sheets are converted into images.
5. Images are sent to Slack for approval.
6. After approval, the same images are sent to multiple WhatsApp groups.

This design fits the current codebase in this folder and uses two automation helpers:

- `run_daily_reports.py`
- `export_excel_sheet_images.py`

## Current Repo Reality

The existing report scripts already generate `.xlsx` files, but they expect manual date input from the terminal. n8n cannot use those directly in a reliable way unless it simulates stdin or the scripts are wrapped.

To avoid rewriting each report script, this repo now includes:

- `run_daily_reports.py`: runs interactive scripts by passing start and end dates automatically.
- `export_excel_sheet_images.py`: exports selected workbook sheets to `.png` using `excel2img`.

## Recommended Architecture

### Layer 1: Scheduling and orchestration

Use n8n as the orchestrator:

- Cron trigger at `10:00 AM` daily
- Execute Python report wrapper
- Parse JSON response
- Convert required sheets to images
- Send approval request to Slack
- Wait for approval
- On approval, send media to WhatsApp groups

### Layer 2: Python execution

Use the local Python environment where these scripts already run:

- `.env` for database credentials
- existing report scripts for report generation
- `excel2img` for sheet-to-image export

### Layer 3: Messaging

Recommended channels:

- Approval: Slack
- Final distribution: WhatsApp via Twilio API or official WhatsApp Business API

## End-to-End Workflow

### Step 1: Cron Trigger

Use the n8n `Schedule Trigger` node.

Configuration:

- Mode: `Every Day`
- Time: `22:00`
- Timezone: `Asia/Kolkata` / IST

Recommended date logic:

- Generate reports for the same day
- Example: if workflow runs on `16-03-2026 10:00 PM IST`, report date should be `16-03-2026`

In production, n8n should pass the current date explicitly to the report runner instead of relying on a previous-day default.

### Step 2: Execute Python Reports

Use the n8n `Execute Command` node.

Command:

```powershell
python run_daily_reports.py
```

Optional explicit command:

```powershell
python run_daily_reports.py --start-date {{$now.toFormat('dd-MM-yyyy')}} --end-date {{$now.toFormat('dd-MM-yyyy')}}
```

Expected output:

- JSON payload
- one result item per report script
- `output_file` path for each generated Excel file

Example response shape:

```json
{
  "start_date": "16-03-2026",
  "end_date": "16-03-2026",
  "overall_success": true,
  "results": [
    {
      "id": "daily_analytics",
      "output_file": "C:\\path\\Daily_Analytics_Report_16-03-2026_to_16-03-2026.xlsx",
      "success": true
    }
  ]
}
```

### Step 3: Parse the JSON

Use an n8n `Code` node after `Execute Command`.

Purpose:

- parse stdout
- filter successful reports
- prepare one item per Excel file

Code:

```javascript
const raw = $json.stdout || $json.data || $json.output || '';
const parsed = JSON.parse(raw);

return parsed.results
  .filter(r => r.success && r.output_file)
  .map(r => ({
    json: {
      report_id: r.id,
      excel_file: r.output_file,
      start_date: parsed.start_date,
      end_date: parsed.end_date,
    }
  }));
```

### Step 4: Convert Excel Sheets to Images

Use another `Execute Command` node.

You need to decide which sheets go to Slack/WhatsApp for each workbook. Example mapping:

- `daily_analytics` -> `Patient Engagement`, `Patient Engagement Combined`
- `counsellor_attempts_analysis` -> `Agent Breakdown`
- `yashoda_patient_engagement` -> `L2 Patient Engagement`, `L1 Patient Engagement`

Command example for one workbook:

```powershell
python export_excel_sheet_images.py --excel-file "{{$json.excel_file}}" --sheet "Patient Engagement" --sheet "Patient Engagement Combined"
```

Expected output:

```json
{
  "excel_file": "C:\\path\\Daily_Analytics_Report.xlsx",
  "output_dir": "C:\\path\\reports\\images",
  "exports": [
    {
      "sheet_name": "Patient Engagement",
      "image_path": "C:\\path\\reports\\images\\Daily_Analytics_Report__Patient_Engagement.png"
    }
  ]
}
```

### Step 5: Send Approval Request to Slack

Use the n8n `Slack` node.

Recommended message:

- mention report date
- mention report type
- attach generated image links or upload images
- ask approver to approve or reject

Recommended approval patterns:

1. Slack message with buttons:
   - `Approve`
   - `Reject`
2. Slack thread reply model:
   - approver replies `approve`
   - n8n checks reply text

Best option in n8n:

- Slack message
- `Wait` node
- Slack webhook or separate trigger workflow for button/reply capture

### Step 6: Approval Gate

After Slack delivery, add a decision point.

If approved:

- continue to WhatsApp

If rejected:

- stop workflow
- notify owner in Slack

Store these fields in n8n:

- `approval_status`
- `approved_by`
- `approved_at`
- `report_id`
- `image_paths`

### Step 7: Send to WhatsApp Groups

There are three practical options:

#### Option A: Twilio WhatsApp

Good for initial rollout and testing.

Pros:

- easy API flow
- similar to your existing `whatsapp_test.py`

Cons:

- sandbox is not suitable for production groups
- production use requires approved WhatsApp Business setup

#### Option B: Official WhatsApp Business API

Best production option.

Pros:

- correct long-term architecture
- scalable for multiple groups or broadcast patterns

Cons:

- setup and approval take time

#### Option C: Browser automation

Not recommended for production.

Pros:

- fast to prototype

Cons:

- fragile
- breaks often
- security and compliance risk

Use `HTTP Request` in n8n if you have a WhatsApp API provider, or use `Execute Command` to call a Python sender script if your delivery stays local.

## Recommended n8n Node Sequence

1. `Schedule Trigger`
2. `Execute Command - Run Reports`
3. `Code - Parse Report JSON`
4. `Split In Batches` or loop over reports
5. `Execute Command - Export Sheet Images`
6. `Code - Build Approval Payload`
7. `Slack - Send Approval Request`
8. `Wait`
9. `Webhook` or approval callback handler
10. `IF - Approved?`
11. `Loop Over Groups`
12. `HTTP Request` or `Execute Command - Send WhatsApp`
13. `Slack - Delivery Confirmation`

## WhatsApp Group Delivery Design

For 3 to 4 groups, keep a simple static array in n8n or environment variables.

Example:

```json
[
  { "group_name": "Sales Leadership", "target": "group_or_api_id_1" },
  { "group_name": "Center Ops", "target": "group_or_api_id_2" },
  { "group_name": "Admissions", "target": "group_or_api_id_3" }
]
```

Loop through this list after approval.

For each group:

1. send caption
2. send one or more images
3. record API response

## Proposed Captions

Use a stable format:

```text
Daily Analytics Report
Date: 16-03-2026
```

Or report-specific captions:

```text
Patient Engagement Performance
Date: 16-03-2026
```

## Production Notes

### 1. Avoid manual prompts in production

For long-term maintainability, the best next step is to refactor major scripts so they accept:

- `--start-date`
- `--end-date`
- optional `--output-dir`

The wrapper added here is reliable enough for immediate n8n integration, but direct CLI arguments are cleaner.

### 2. Logging

Store these for each run:

- workflow execution id
- report name
- Excel file path
- image file path
- Slack approval status
- WhatsApp delivery response

### 3. Failure handling

Add dedicated failure branches in n8n for:

- Python script failure
- Excel export failure
- Slack send failure
- no approval received
- WhatsApp send failure

### 4. File retention

Suggested folders:

- `reports/` for Excel files
- `reports/images/` for PNG files
- optional cleanup workflow after 7 or 30 days

## Local Commands for Testing

### Run all reports for today

```powershell
python run_daily_reports.py
```

### Run selected reports for a specific date

```powershell
python run_daily_reports.py --start-date 16-03-2026 --end-date 16-03-2026 --reports daily_analytics counsellor_attempts_analysis
```

### Export a workbook sheet to image

```powershell
python export_excel_sheet_images.py --excel-file "C:\full\path\Daily_Analytics_Report_16-03-2026_to_16-03-2026.xlsx" --sheet "Patient Engagement"
```

## Suggested Implementation Order

1. Validate the Python wrappers locally.
2. Create the n8n schedule trigger.
3. Connect `Execute Command` to `run_daily_reports.py`.
4. Export images from one report first.
5. Add Slack approval.
6. Add one WhatsApp target first.
7. Expand to all groups after successful pilot.

## Files Added for This Setup

- `run_daily_reports.py`
- `export_excel_sheet_images.py`
- `docs/n8n_daily_reporting_workflow.md`

## Final Recommendation

For immediate delivery:

- use n8n for orchestration
- use Slack for approval
- use Twilio or official WhatsApp API for delivery
- use the new wrapper scripts to bridge the current interactive Python reports

For a cleaner version 2:

- refactor each reporting script to accept CLI date arguments directly
- centralize report metadata in one config file
- standardize image export per report
