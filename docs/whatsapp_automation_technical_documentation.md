# WhatsApp Report Automation - Technical Documentation

## 1. Overview
This system automates:
1. Report generation from multiple Python scripts
2. Excel-to-image export (sheet-level or section-level)
3. Caption creation per business section
4. WhatsApp delivery via `pywhatkit` (default) or Twilio

Primary file: `whatsapp_report_sender.py`

---

## 2. Business Goal
- Reduce manual reporting effort
- Ensure consistent formatting and naming
- Deliver daily analytics quickly to stakeholders
- Minimize send failures and UI friction

---

## 3. Current Design (Post-Optimization)

### 3.1 Data Layer
- Runs report builders:
  - `Script-1.py`
  - `yashoda_script.py`
  - `clearmedi_script.py`
  - `motherhood.py`
- Detects newly generated workbook using configured glob patterns

### 3.2 Transformation Layer
- Exports workbook sheets/ranges to image files
- Converts to WhatsApp-friendly JPG
- Keeps structured output under `reports/whatsapp_images/`

### 3.3 Messaging Layer
- `pywhatkit` channel (default): phone-based send
- Opens chat once and sends all images sequentially
- Uses Windows clipboard binary image paste (CF_DIB) to avoid path-text send issue

---

## 4. Workflow Types (Presentation-Friendly Model)

### Type A: Data Workflow
Input date range -> run scripts -> generate report workbooks

### Type B: Media Workflow
Workbook sheets/ranges -> export PNG/JPG -> normalize images

### Type C: Messaging Workflow
Open one WhatsApp chat -> paste image -> paste caption -> send -> repeat

### Type D: Reliability Workflow
Dependency checks -> input validation -> progress tracking -> clear exceptions

---

## 5. Runtime Flow
1. Parse CLI inputs (`--start-date`, `--end-date`, `--phone`, `--channel`)
2. Validate dates and destination
3. Run each report script and collect generated workbook path
4. Export image payloads from each workbook
5. Build captions using section + date
6. Send payloads:
- Twilio branch: upload + API message
- PyWhatKit branch:
  - open chat once
  - loop through payloads with clipboard image paste
7. Print send status and summary

---

## 6. Why Selenium Was Removed
- Frequent WhatsApp DOM changes broke locators
- Session startup instability on host machine
- UI-driven selectors increased maintenance
- Multi-image send reliability was poor in this setup

Current approach removes DOM dependency for the send path.

---

## 7. Performance Optimizations Applied
- Single-window send model (no per-image tab spawn)
- Sequential in-chat dispatch
- Configurable timings:
  - `--wa-initial-wait`
  - `--wa-send-delay`
- Binary clipboard image paste instead of file path typing

Result:
- Lower UI freezes/hangs
- Faster overall batch dispatch
- Reduced malformed message artifacts

---

## 8. Dependencies
Core:
- `pillow`
- `openpyxl`
- `excel2img`
- `requests`

Messaging:
- `pywhatkit`
- `pyautogui`
- `pyperclip`
- `pywin32`
- `twilio` (optional, only for API channel)

Install command:
```powershell
pip install pywhatkit pyautogui pyperclip pywin32 pillow openpyxl excel2img requests twilio
```

---

## 9. Usage
```powershell
python whatsapp_report_sender.py --channel pywhatkit --phone 91XXXXXXXXXX --start-date DD-MM-YYYY --end-date DD-MM-YYYY --wa-initial-wait 18 --wa-send-delay 1.2
```

Recommended:
- Keep WhatsApp Web logged in
- Keep WhatsApp window in foreground during send
- Avoid keyboard/mouse interaction during dispatch

---

## 10. Known Constraints
- PyWhatKit flow is currently phone-number based
- Group mode is not enabled in current pywhatkit path
- Requires active desktop session (GUI automation)

---

## 11. Troubleshooting Guide

### Issue: Image path text sent instead of image
Cause:
- File-picker shortcut path typed into chat

Fix:
- Current implementation now uses clipboard image paste (binary CF_DIB)

### Issue: Freeze/hang during send
Cause:
- Focus loss or UI contention

Fix:
- Keep WhatsApp in focus
- Increase `--wa-send-delay` (e.g. 1.8 to 2.2)

### Issue: Missing dependency error
Fix:
- Install reported package from `pip` message

---

## 12. Suggested Next Improvements
1. Add send audit log (`timestamp, section, status, duration`)
2. Add retry wrapper for clipboard send failures
3. Add optional screenshot proof per sent item
4. Add scheduler integration and alerting (email/WhatsApp error ping)

---

## 13. Quick Explain Script (for stakeholder walkthrough)
1. We generate all reports automatically from source systems.
2. We convert report sections to WhatsApp-friendly images.
3. We open recipient chat once and push all images sequentially.
4. Each image gets a context-aware caption and is logged in console.
5. We removed Selenium to reduce breakage and improve run stability.

