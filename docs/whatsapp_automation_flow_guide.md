# WhatsApp Automation Flow Guide (Simple + Complete)

## 1. Purpose
This automation does 3 things:
1. Generate reports from source scripts
2. Convert report sheets/sections into images
3. Send all images with captions on WhatsApp automatically

Main script: `whatsapp_report_sender.py`

---

## 2. What You Need Before Run
- Python environment ready
- WhatsApp Web already logged in on browser
- Internet stable
- Required packages installed

Install command:
```powershell
pip install pywhatkit pyautogui pyperclip pywin32 pygetwindow pillow openpyxl excel2img requests twilio
```

---

## 3. One-Line Run Command
```powershell
python whatsapp_report_sender.py --channel pywhatkit --phone 91XXXXXXXXXX --start-date DD-MM-YYYY --end-date DD-MM-YYYY --wa-initial-wait 18 --wa-send-delay 1.2
```

---

## 4. High-Level Flow Diagram
```mermaid
flowchart TD
    A[Start Script] --> B[Read Inputs: dates, phone, channel]
    B --> C[Run report scripts]
    C --> D[Find latest generated Excel files]
    D --> E[Export sheets/ranges to images]
    E --> F[Build caption for each image]
    F --> G{Channel?}
    G -->|pywhatkit| H[Open WhatsApp chat once]
    H --> I[Loop: Paste image + caption + send]
    G -->|twilio| J[Upload media + Send via API]
    I --> K[Success Summary]
    J --> K
```

---

## 5. Detailed Processing Flow
```mermaid
flowchart LR
    A1[Input Dates] --> A2[Validate format DD-MM-YYYY]
    A2 --> A3[Build payload for each report script]
    A3 --> A4[Execute Script-1/yashoda/clearmedi/motherhood]
    A4 --> A5[Capture output workbook path]
    A5 --> A6[Export image per sheet/section]
    A6 --> A7[Normalize image for WhatsApp]
    A7 --> A8[Create caption using section + date]
    A8 --> A9[Append to send queue]
```

---

## 6. WhatsApp Send Flow (Current Working Design)
```mermaid
sequenceDiagram
    participant S as Script
    participant W as Browser(WhatsApp Web)
    participant C as Clipboard
    S->>W: Open chat once (phone)
    S->>W: Focus WhatsApp window
    loop For each image payload
        S->>C: Copy image as binary (CF_DIB)
        S->>W: Ctrl+V (paste image)
        S->>W: Paste caption
        S->>W: Enter (send)
        S->>W: Wait small delay
    end
    S->>S: Print sent summary
```

---

## 7. Error Handling Diagram
```mermaid
flowchart TD
    A[Send next image] --> B{Image exists?}
    B -->|No| X[Fail: File not found]
    B -->|Yes| C[Focus WhatsApp window]
    C --> D[Paste image from clipboard]
    D --> E[Paste caption and Enter]
    E --> F{Success?}
    F -->|No| G[Retry up to N times]
    G --> H{Still failing?}
    H -->|Yes| Y[Raise error and stop]
    H -->|No| Z[Continue queue]
    F -->|Yes| Z[Continue queue]
```

---

## 8. Responsibility Chart (Who Does What)
```mermaid
flowchart LR
    U[User] -->|Provides dates, phone, command| P[Python Script]
    P -->|Generates workbooks| R[Report Scripts]
    P -->|Exports JPG| E[Excel2Img + PIL]
    P -->|Focus + paste| W[WhatsApp Web]
    P -->|Optional channel| T[Twilio API]
```

---

## 9. Simple Step-by-Step (Non-Technical Explanation)
1. User date range and phone number देता है.
2. Script 4 reporting files run करता है और latest report pick करता है.
3. Report sections को images में convert करता है.
4. हर image के लिए date-based caption बनाता है.
5. WhatsApp chat एक बार open करता है.
6. सभी images one by one उसी chat में paste करके भेजता है.
7. Console में sent logs और final summary देता है.

---

## 10. Inputs and Outputs
Inputs:
- `--start-date`
- `--end-date`
- `--phone`
- `--channel` (`pywhatkit` or `twilio`)

Outputs:
- Generated report files (`.xlsx`)
- Exported WhatsApp images (`reports/whatsapp_images/...`)
- Console send status logs

---

## 11. Key Controls (Performance + Stability)
- `--wa-initial-wait`: WhatsApp load wait time
- `--wa-send-delay`: delay between sends
- Keep WhatsApp window front and active
- Avoid keyboard/mouse use during batch send

---

## 12. Common Issues and Quick Fix
1. Issue: Message sent but image not sent
- Fix: ensure WhatsApp window focused, increase `--wa-send-delay`

2. Issue: Dependency missing
- Fix: install package shown in error

3. Issue: Freeze/hang
- Fix: close heavy apps, keep only browser + terminal active

4. Issue: Wrong destination
- Fix: verify `--phone` with country code

---

## 13. Final Talking Script (For Explanation)
- "First we generate all reports automatically."
- "Then we convert required sections into WhatsApp-ready images."
- "Next we build captions dynamically with date and section name."
- "We open WhatsApp once and send all images sequentially."
- "We use retries and timing controls for reliability."
- "Finally, the script gives sent status and completion summary."

