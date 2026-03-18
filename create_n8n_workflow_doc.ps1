$outputDir = Join-Path $PSScriptRoot "docs"
$tempDir = Join-Path $PSScriptRoot "temp_docx_build"
$baseFileName = "N8N_Daily_Reporting_Workflow_Guide.docx"
$outputFile = Join-Path $outputDir $baseFileName

if (Test-Path $tempDir) {
    Remove-Item $tempDir -Recurse -Force
}

New-Item -ItemType Directory -Path $outputDir -Force | Out-Null
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "docProps") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "word") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "word\_rels") -Force | Out-Null

function Escape-XmlText {
    param([string]$Text)
    $escaped = $Text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
    return $escaped
}

$lines = @(
    "N8N Daily Reporting Workflow Guide",
    "",
    "1. Purpose",
    "This document defines a professional n8n-based workflow for automated daily reporting. The target process is: trigger the workflow every day at 10:00 PM IST, run the required Python reporting scripts, generate Excel reports, convert selected report sheets into images, send those images for approval, and after approval distribute the final images to multiple WhatsApp groups through n8n-managed integrations.",
    "",
    "2. Scope",
    "This workflow is designed for the reporting codebase in the current project folder. The existing Python scripts already generate Excel reports, but several of them currently ask for start date and end date interactively. To make them suitable for n8n automation, the workflow uses wrapper scripts that can run the reports with predefined dates and export selected Excel sheets to image files.",
    "",
    "3. Files Prepared For This Workflow",
    "run_daily_reports.py: Runs the existing interactive report scripts automatically by passing start date and end date.",
    "export_excel_sheet_images.py: Exports one or more sheets from an Excel workbook into PNG images using excel2img.",
    "n8n_workflows\\daily_reporting_approval_whatsapp.json: Importable n8n workflow skeleton.",
    "docs\\n8n_daily_reporting_workflow.md: Reference version of the workflow documentation.",
    "",
    "4. Business Flow",
    "Step 1: At 10:00 PM IST every day, n8n starts the workflow.",
    "Step 2: n8n runs the required Python reporting scripts for the same day on which the workflow is triggered.",
    "Step 3: Each Python script generates its Excel report file.",
    "Step 4: n8n calls the sheet export helper and converts required report sheets into images.",
    "Step 5: n8n sends the images to the approval channel.",
    "Step 6: A manager or approver reviews the images and either approves or rejects them.",
    "Step 7: If approved, n8n sends the approved images to the required WhatsApp groups.",
    "Step 8: n8n logs the delivery status and notifies the internal team if needed.",
    "",
    "5. Recommended n8n Architecture",
    "The recommended architecture keeps all orchestration inside n8n. n8n should be responsible for schedule trigger, command execution, approval routing, conditional branching, delivery fan-out to groups, and status logging. Python should be responsible only for report generation and Excel-sheet-to-image conversion.",
    "",
    "6. Detailed Node-by-Node Workflow",
    "Node 1: Schedule Trigger. Configure this node to run every day at 10:00 PM IST in the Asia/Kolkata timezone.",
    "Node 2: Execute Command - Run Reports. Command: python run_daily_reports.py. This command runs the report scripts for the target date and returns JSON output with the generated Excel paths.",
    "Node 3: Code - Parse Report Output. Parse the JSON returned by the command node and create one n8n item for each successfully generated Excel report.",
    "Node 4: Loop or Split In Batches. Process each report one by one so image generation, approval, and delivery remain controlled and traceable.",
    "Node 5: Execute Command - Export Images. Command pattern: python export_excel_sheet_images.py --excel-file <path> --sheet <sheet-name>. This converts selected Excel sheets into PNG files.",
    "Node 6: Code - Build Approval Payload. Create a structured payload containing report id, report date, Excel file path, image paths, and any text that should appear in the approval message.",
    "Node 7: Approval Node. Send the preview images to the approval channel. This can be implemented with Slack, Microsoft Teams, email approval, or any other n8n-supported approval path. The workflow should pause until approval is received.",
    "Node 8: Wait Node. Hold the workflow until the approval callback or manual approval action updates the execution context.",
    "Node 9: IF Node. If approved, continue to distribution. If rejected, stop the flow and notify the report owner.",
    "Node 10: Code - Build Group List. Prepare the list of WhatsApp target groups. The list can be static in n8n, stored in environment variables, or pulled from a data source.",
    "Node 11: Loop Over Groups. Iterate through each target group so delivery is handled independently for each group.",
    "Node 12: WhatsApp Delivery Node. Use the chosen WhatsApp integration already connected to n8n. Send the approved images and caption to each group.",
    "Node 13: Delivery Confirmation Node. Record success or failure for each group and send an internal completion message if required.",
    "",
    "7. Date Handling",
    "The workflow should generate same-day data. If the workflow runs at 10:00 PM IST on 16-03-2026, the report date should be 16-03-2026, not 15-03-2026. In n8n, the current date should be passed explicitly as both start date and end date.",
    "",
    "8. Report Execution Layer",
    "The current project contains report scripts that generate Excel output. Because these scripts currently ask for dates through terminal input, the wrapper script run_daily_reports.py sends the required dates to those scripts automatically. This allows n8n to execute them without rewriting every existing report immediately.",
    "",
    "9. Image Conversion Layer",
    "The helper script export_excel_sheet_images.py converts selected workbook sheets into PNG files. This is important because approvers and WhatsApp recipients usually need image previews, not raw Excel files. The output images should be stored in a controlled folder such as reports\\images.",
    "",
    "10. Approval Design",
    "Approval should happen before any WhatsApp distribution. The approval payload should include report name, report date, image previews, approval timestamp, and rejection reason if the report is rejected.",
    "Recommended approval states are: Pending, Approved, Rejected, Timeout.",
    "Recommended approval metadata fields are: report_id, run_date, image_paths, approval_status, approved_at, rejection_reason.",
    "",
    "11. WhatsApp Distribution Design",
    "After approval, n8n should distribute the final images to all configured groups. Each group should be processed separately so delivery status can be tracked independently. The workflow should keep the following fields for every destination group: group_name, target_id, send_status, send_time, provider_response.",
    "",
    "12. Suggested Group Data Structure",
    "Example structure: [{ group_name: 'Sales Leadership', target: 'GROUP_ID_1' }, { group_name: 'Center Ops', target: 'GROUP_ID_2' }, { group_name: 'Admissions', target: 'GROUP_ID_3' }].",
    "",
    "13. Suggested Caption Format",
    "Daily Report",
    "Date: 16-03-2026",
    "",
    "14. Error Handling Requirements",
    "The workflow should have explicit failure handling for report generation failure, no Excel file generated, image conversion failure, approval timeout, rejected approval, WhatsApp delivery failure, and partial group delivery failure.",
    "For each failure case, n8n should create an internal alert message and preserve the error payload for troubleshooting.",
    "",
    "15. Logging and Audit Trail",
    "Every workflow run should log: workflow execution id, run date, report names, generated file paths, generated image paths, approval outcome, approval time, target groups, delivery result per group, and any provider response ids.",
    "",
    "16. Folder Structure Recommendation",
    "reports: stores generated Excel files.",
    "reports\\images: stores exported PNG image files.",
    "docs: stores implementation and operating documents.",
    "n8n_workflows: stores importable n8n workflow JSON files.",
    "",
    "17. Recommended Implementation Sequence",
    "Phase 1: Confirm report scripts run successfully through run_daily_reports.py.",
    "Phase 2: Confirm selected sheets export correctly through export_excel_sheet_images.py.",
    "Phase 3: Build and test the n8n schedule plus report execution path.",
    "Phase 4: Add approval handling and test pause/resume flow.",
    "Phase 5: Add WhatsApp group distribution and test with one group first.",
    "Phase 6: Expand to all production groups and enable logging and failure alerts.",
    "",
    "18. Key Operational Recommendation",
    "For immediate implementation, keep the orchestration logic in n8n and use the two helper scripts added in this project as the bridge to the current Python reports. For long-term maintainability, each report script should eventually be refactored to accept command-line arguments such as --start-date and --end-date directly.",
    "",
    "19. Deliverables",
    "This project now includes a Word-ready workflow document, helper scripts for automation, and an importable n8n workflow skeleton. These assets are intended to give you both a presentation document and a practical starting point for implementation."
)

$paragraphs = foreach ($line in $lines) {
    if ([string]::IsNullOrWhiteSpace($line)) {
        "<w:p/>"
    } else {
        $safe = Escape-XmlText $line
        "<w:p><w:r><w:t xml:space=`"preserve`">$safe</w:t></w:r></w:p>"
    }
}

$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 wp14">
  <w:body>
    $($paragraphs -join "`n    ")
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

$contentTypesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"@

$rootRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@

$docRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
"@

$coreXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>N8N Daily Reporting Workflow Guide</dc:title>
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-03-16T00:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-03-16T00:00:00Z</dcterms:modified>
</cp:coreProperties>
"@

$appXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft Office Word</Application>
</Properties>
"@

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $tempDir "[Content_Types].xml"), $contentTypesXml, $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $tempDir "_rels\.rels"), $rootRelsXml, $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $tempDir "word\document.xml"), $documentXml, $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $tempDir "word\_rels\document.xml.rels"), $docRelsXml, $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $tempDir "docProps\core.xml"), $coreXml, $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $tempDir "docProps\app.xml"), $appXml, $utf8NoBom)

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$zipFile = Join-Path $outputDir "N8N_Daily_Reporting_Workflow_Guide.zip"
if (Test-Path $zipFile) {
    Remove-Item $zipFile -Force
}

Compress-Archive -Path (Join-Path $tempDir "*") -DestinationPath $zipFile -Force

try {
    if (Test-Path $outputFile) {
        Remove-Item $outputFile -Force -ErrorAction Stop
    }
    Rename-Item -Path $zipFile -NewName $baseFileName -ErrorAction Stop
}
catch {
    $fallbackName = "N8N_Daily_Reporting_Workflow_Guide_$timestamp.docx"
    $outputFile = Join-Path $outputDir $fallbackName
    if (Test-Path $outputFile) {
        Remove-Item $outputFile -Force
    }
    Rename-Item -Path $zipFile -NewName $fallbackName -ErrorAction Stop
}

Remove-Item $tempDir -Recurse -Force

Write-Output $outputFile
