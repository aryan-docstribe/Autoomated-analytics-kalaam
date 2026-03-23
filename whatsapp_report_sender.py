import argparse
import glob
import io
import json
import os
import re
import subprocess
import sys
import time
import webbrowser
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import List

import excel2img
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
try:
    from PIL import Image
except ModuleNotFoundError:
    raise SystemExit("Missing dependency: pillow\nInstall with:\n  pip install pillow")
import requests

try:
    from twilio.rest import Client as TwilioClient
except ModuleNotFoundError:
    TwilioClient = None

try:
    import pywhatkit
except ModuleNotFoundError:
    pywhatkit = None
try:
    import pyautogui
except ModuleNotFoundError:
    pyautogui = None
try:
    import pyperclip
except ModuleNotFoundError:
    pyperclip = None
try:
    import win32clipboard
except ModuleNotFoundError:
    win32clipboard = None
try:
    import pygetwindow as gw
except ModuleNotFoundError:
    gw = None


@dataclass
class ScriptConfig:
    key: str
    file_name: str
    output_glob: str
    input_payload_builder: callable


class ProgressTracker:
    def __init__(self, total_steps: int):
        self.total_steps = max(total_steps, 1)
        self.done = 0

    def extend_total(self, extra_steps: int):
        self.total_steps += max(extra_steps, 0)

    def tick(self, label: str):
        self.done += 1
        pct = int((self.done / self.total_steps) * 100)
        print(f"[{pct:3d}%] {label}")


def build_parser():
    parser = argparse.ArgumentParser(
        description="Run all report scripts, export every sheet as image, and send on WhatsApp Web."
    )
    parser.add_argument("--start-date", help="Start date in DD-MM-YYYY")
    parser.add_argument("--end-date", help="End date in DD-MM-YYYY")
    parser.add_argument("--phone", help="WhatsApp number with country code (e.g. 9198XXXXXXXX)")
    parser.add_argument("--group", help="WhatsApp group name (exact or startswith match)")
    parser.add_argument(
        "--channel",
        choices=["twilio", "pywhatkit"],
        default="pywhatkit",
        help="Delivery channel: pywhatkit (default) or twilio",
    )
    parser.add_argument("--images-dir", default="reports/whatsapp_images", help="Directory where sheet images will be saved")
    parser.add_argument("--wa-initial-wait", type=int, default=18, help="Seconds to wait after opening WhatsApp chat")
    parser.add_argument("--wa-send-delay", type=float, default=1.6, help="Delay between consecutive media sends")
    return parser


def ask_if_missing(value: str, prompt: str) -> str:
    if value:
        return value.strip()
    return input(prompt).strip()


def validate_ddmmyyyy(date_str: str) -> datetime.date:
    return datetime.strptime(date_str, "%d-%m-%Y").date()


def normalize_phone(phone: str) -> str:
    digits = re.sub(r"\D", "", phone or "")
    if not digits:
        raise ValueError("Phone number empty or invalid.")
    return digits


def normalize_to_plus_phone(phone: str) -> str:
    digits = normalize_phone(phone)
    return f"+{digits}"


def run_script_and_capture_xlsx(script_file: str, input_payload: str, output_glob: str) -> Path:
    print(f"[RUN] {script_file}")
    before = set(glob.glob(output_glob))
    cmd = [sys.executable, script_file]
    started = time.time()
    completed = subprocess.run(
        cmd,
        input=input_payload,
        text=True,
        capture_output=True,
        check=False,
    )
    if completed.returncode != 0:
        raise RuntimeError(
            f"{script_file} failed.\nSTDOUT:\n{completed.stdout}\nSTDERR:\n{completed.stderr}"
        )
    print(f"[OK ] {script_file} completed in {int(time.time() - started)}s")

    after = set(glob.glob(output_glob))
    new_files = [Path(p) for p in (after - before)]
    if new_files:
        return max(new_files, key=lambda p: p.stat().st_mtime)

    all_files = [Path(p) for p in after]
    if not all_files:
        raise FileNotFoundError(f"No output workbook found for {script_file} using pattern {output_glob}")
    return max(all_files, key=lambda p: p.stat().st_mtime)


def sanitize_name(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", name).strip("_") or "sheet"


def normalize_for_whatsapp_image(image_path: Path) -> Path:
    """
    Convert exported image to WhatsApp-friendly JPG (RGB + minimum size),
    reducing chances of sticker-like handling on web clients.
    """
    with Image.open(image_path) as im:
        rgb = im.convert("RGB")
        w, h = rgb.size
        min_w, min_h = 720, 720
        if w < min_w or h < min_h:
            scale = max(min_w / max(w, 1), min_h / max(h, 1))
            new_size = (int(w * scale), int(h * scale))
            rgb = rgb.resize(new_size)
        out = image_path.with_suffix(".jpg")
        rgb.save(out, format="JPEG", quality=95, optimize=True)
    if out != image_path and image_path.exists():
        try:
            image_path.unlink()
        except OSError:
            pass
    return out


def find_row_by_prefix(ws, col: str, prefix: str, start_row: int = 1, end_row: int = 300) -> int:
    p = prefix.strip().lower()
    for r in range(start_row, end_row + 1):
        val = ws[f"{col}{r}"].value
        if isinstance(val, str) and val.strip().lower().startswith(p):
            return r
    return 0


def find_row_exact(ws, col: str, value: str, start_row: int = 1, end_row: int = 300) -> int:
    v = value.strip().lower()
    for r in range(start_row, end_row + 1):
        cell_val = ws[f"{col}{r}"].value
        if isinstance(cell_val, str) and cell_val.strip().lower() == v:
            return r
    return 0


def detect_daily_dashboard_ranges(excel_file: Path, sheet_name: str):
    wb = load_workbook(excel_file, data_only=True)
    try:
        ws = wb[sheet_name]

        opp_row = find_row_by_prefix(ws, "B", "Opportunities Captured", 1, 120)
        pe_row = find_row_by_prefix(ws, "A", "Patient Engagement Performance", 1, 200)
        if not opp_row or not pe_row:
            return []

        total_patients_row = find_row_exact(ws, "B", "Total Patients", opp_row, pe_row)
        if not total_patients_row:
            total_patients_row = pe_row - 2

        pe_end_row = find_row_exact(ws, "B", "Not Interested", pe_row, 260)
        if not pe_end_row:
            pe_end_row = min(pe_row + 25, ws.max_row)

        action_header_row = find_row_exact(ws, "A", "Action Type", pe_row, pe_row + 8)
        if action_header_row:
            last_col_idx = max(3, ws.max_column)
            for c in range(ws.max_column, 2, -1):
                if ws.cell(row=action_header_row, column=c).value not in (None, ""):
                    last_col_idx = c
                    break
        else:
            last_col_idx = 10
        last_col = get_column_letter(last_col_idx)

        return [
            # Tight crop for chart-only output (exclude helper table on the right and lower sections).
            ("Prescription Upload Trend", "A2:I20"),
            ("Opportunities Captured", f"B{opp_row}:D{total_patients_row}"),
            ("Patient Engagement Performance", f"A{pe_row}:{last_col}{pe_end_row}"),
        ]
    finally:
        wb.close()


def detect_motherhood_ranges(excel_file: Path, sheet_name: str):
    wb = load_workbook(excel_file, data_only=True)
    try:
        ws = wb[sheet_name]
        title = ws["A1"].value
        if not (isinstance(title, str) and "Daily Prescription Upload Trend" in title):
            return []

        opp_row = find_row_by_prefix(ws, "A", "Opportunities Captured", 1, 200)
        pe_row = find_row_by_prefix(ws, "A", "Patient Engagement Performance", 1, 260)
        if not opp_row or not pe_row:
            return []

        # Motherhood chart is anchored near A2; keep only chart visual area.
        chart_range = "A2:H20"

        opp_end = find_row_exact(ws, "A", "Total", opp_row, pe_row)
        if not opp_end:
            opp_end = pe_row - 2

        pe_end = find_row_exact(ws, "B", "Not Interested", pe_row, min(pe_row + 40, ws.max_row))
        if not pe_end:
            pe_end = min(pe_row + 24, ws.max_row)

        return [
            ("Prescription Upload Trend", chart_range),
            ("Opportunities Captured", f"A{opp_row}:E{opp_end}"),
            ("Patient Engagement Performance", f"A{pe_row}:H{pe_end}"),
        ]
    finally:
        wb.close()


def export_all_sheets_to_images(excel_file: Path, out_dir: Path, report_key: str) -> List[tuple]:
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(excel_file, data_only=True)
    try:
        sheet_names = wb.sheetnames
    finally:
        wb.close()

    exported = []
    print(f"[IMG] Exporting {len(sheet_names)} sheets from {excel_file.name}")
    for sheet_name in sheet_names:
        sheet_folder_name = f"{sanitize_name(excel_file.stem)}__{sanitize_name(sheet_name)}"
        sheet_dir = out_dir / sheet_folder_name
        sheet_dir.mkdir(parents=True, exist_ok=True)
        print(f"[IMG] Slide folder: {sheet_dir}")

        # Special split for dashboard-like sheet that contains all three sections.
        section_ranges = []
        if report_key == "daily_analytics":
            section_ranges = detect_daily_dashboard_ranges(excel_file, sheet_name)
        elif report_key == "motherhood":
            section_ranges = detect_motherhood_ranges(excel_file, sheet_name)

        if section_ranges:
            for section_title, cell_range in section_ranges:
                base_name = sanitize_name(section_title)
                png_path = sheet_dir / f"{base_name}.png"
                excel2img.export_img(str(excel_file), str(png_path), sheet_name, cell_range)
                img_path = normalize_for_whatsapp_image(png_path)
                exported.append((sheet_name, section_title, img_path.resolve()))
                print(f"[IMG]   saved: {img_path.name} ({cell_range})")
        else:
            base_name = sanitize_name(sheet_name)
            png_path = sheet_dir / f"{base_name}.png"
            excel2img.export_img(str(excel_file), str(png_path), sheet_name, None)
            img_path = normalize_for_whatsapp_image(png_path)
            exported.append((sheet_name, sheet_name, img_path.resolve()))
            print(f"[IMG]   saved: {img_path.name} (full sheet)")
    print(f"[OK ] Exported {len(exported)} images for {report_key}")
    return exported


def build_caption(report_key: str, section_title: str, end_date: str) -> str:
    date_out = datetime.strptime(end_date, "%d-%m-%Y").strftime("%d/%m/%Y")
    normalized = section_title.strip().lower()
    if "prescription upload trend" in normalized:
        return f"Prescription Upload Trend: {date_out}"
    if "opportunities captured" in normalized:
        return f"Opportunities Captured: {date_out}"
    if "patient engagement performance" in normalized:
        return f"Patient Engagement Performance: {date_out}"
    return f"{section_title}: {date_out}"


def upload_image_to_uguu(image_path: Path) -> str:
    with open(image_path, "rb") as f:
        res = requests.post("https://uguu.se/upload", files={"files[]": f}, timeout=60)
    res.raise_for_status()
    payload = res.json()
    return payload["files"][0]["url"]


def send_via_twilio(phone_with_plus: str, caption: str, image_path: Path):
    sid = os.getenv("TWILIO_ACCOUNT_SID", "").strip()
    token = os.getenv("TWILIO_AUTH_TOKEN", "").strip()
    from_number = os.getenv("TWILIO_WHATSAPP_FROM", "whatsapp:+14155238886").strip()

    if TwilioClient is None:
        raise RuntimeError("twilio package missing. Install with: pip install twilio")
    if not sid or not token:
        raise RuntimeError("Missing TWILIO_ACCOUNT_SID / TWILIO_AUTH_TOKEN in environment")

    media_url = upload_image_to_uguu(image_path)
    client = TwilioClient(sid, token)
    message = client.messages.create(
        body=caption,
        from_=from_number,
        to=f"whatsapp:{phone_with_plus}",
        media_url=[media_url],
    )
    return {"sid": message.sid, "media_url": media_url}


def _require_pywhatkit_stack():
    if pywhatkit is None:
        raise RuntimeError("pywhatkit package missing. Install with: pip install pywhatkit")
    if pyautogui is None:
        raise RuntimeError("pyautogui package missing. Install with: pip install pyautogui")
    if pyperclip is None:
        raise RuntimeError("pyperclip package missing. Install with: pip install pyperclip")
    if win32clipboard is None:
        raise RuntimeError("pywin32 package missing. Install with: pip install pywin32")
    if gw is None:
        raise RuntimeError("pygetwindow package missing. Install with: pip install pygetwindow")


def _copy_image_to_clipboard(image_path: Path):
    # WhatsApp accepts CF_DIB image data from clipboard for direct paste upload.
    with Image.open(image_path) as img:
        rgb = img.convert("RGB")
        bio = io.BytesIO()
        rgb.save(bio, format="BMP")
        bmp = bio.getvalue()
    dib = bmp[14:]  # strip BMP file header; clipboard expects DIB payload
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_DIB, dib)
    finally:
        win32clipboard.CloseClipboard()


def _focus_whatsapp_window():
    # Best-effort focus. If window activation fails, subsequent retries will try again.
    if gw is None:
        return
    titles = gw.getAllTitles()
    for title in titles:
        t = (title or "").lower()
        if "whatsapp" in t and ("chrome" in t or "edge" in t or "brave" in t):
            try:
                win = gw.getWindowsWithTitle(title)[0]
                if win.isMinimized:
                    win.restore()
                win.activate()
                time.sleep(0.6)
                return
            except Exception:
                continue


def open_whatsapp_chat_once(phone_with_plus: str, initial_wait: int = 18):
    _require_pywhatkit_stack()
    url = f"https://web.whatsapp.com/send?phone={phone_with_plus.lstrip('+')}&app_absent=0"
    webbrowser.open(url, new=1)
    print(f"[PWK] Opened one WhatsApp chat window for {phone_with_plus}. Waiting {initial_wait}s...")
    time.sleep(max(initial_wait, 8))
    _focus_whatsapp_window()


def send_image_in_open_chat(image_path: Path, caption: str, send_delay: float = 1.6, retries: int = 3):
    _require_pywhatkit_stack()
    if not image_path.exists():
        raise FileNotFoundError(f"Image not found: {image_path}")

    last_err = None
    for attempt in range(1, retries + 1):
        try:
            _focus_whatsapp_window()
            # Click near center to ensure browser gets keyboard focus.
            sw, sh = pyautogui.size()
            pyautogui.click(int(sw * 0.62), int(sh * 0.88))
            time.sleep(0.2)

            pyautogui.press("esc")
            time.sleep(0.2)
            _copy_image_to_clipboard(image_path)
            pyautogui.hotkey("ctrl", "v")
            time.sleep(2.2)  # allow media preview modal to render

            if caption:
                pyperclip.copy(caption)
                pyautogui.hotkey("ctrl", "v")
                time.sleep(0.3)

            pyautogui.press("enter")
            time.sleep(max(send_delay, 0.8))
            print(f"[PWK] Image sent from clipboard: {image_path.name} (attempt {attempt})")
            return
        except Exception as exc:
            last_err = exc
            print(f"[PWK] Send attempt {attempt} failed for {image_path.name}: {exc}")
            time.sleep(1.2)
    raise RuntimeError(f"Could not send image after {retries} attempts: {image_path.name}") from last_err


def sheet_names_in_order(excel_file: Path) -> List[str]:
    wb = load_workbook(excel_file, data_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()


def main():
    parser = build_parser()
    args = parser.parse_args()

    start_date_str = ask_if_missing(args.start_date, "Enter START date (DD-MM-YYYY): ")
    end_date_str = ask_if_missing(args.end_date, "Enter END date (DD-MM-YYYY): ")
    if not args.phone and not args.group:
        target_choice = input("Send to phone or group? (phone/group): ").strip().lower()
    else:
        target_choice = "group" if args.group else "phone"

    phone = None
    group_name = None
    if target_choice == "group":
        group_name = ask_if_missing(args.group, "Enter WhatsApp group name: ")
        if not group_name:
            raise ValueError("Group name is required.")
        if args.channel == "twilio":
            raise ValueError("Twilio channel does not support WhatsApp groups.")
        if args.channel == "pywhatkit":
            raise ValueError("pywhatkit channel currently supports phone numbers only.")
    else:
        phone = normalize_phone(ask_if_missing(args.phone, "Enter WhatsApp number with country code: "))
    phone_plus = f"+{phone}" if phone else None

    start_date = validate_ddmmyyyy(start_date_str)
    end_date = validate_ddmmyyyy(end_date_str)
    if end_date < start_date:
        raise ValueError("END date cannot be less than START date.")

    script_configs = [
        ScriptConfig(
            key="daily_analytics",
            file_name="Script-1.py",
            output_glob="Daily_Analytics_Report_*.xlsx",
            input_payload_builder=lambda s, e: f"{s}\n{e}\n",
        ),
        ScriptConfig(
            key="yashoda",
            file_name="yashoda_script.py",
            output_glob="reports/Yashoda_Patient_Engagement_Combined_*.xlsx",
            input_payload_builder=lambda s, e: f"{s}\n{e}\n",
        ),
        ScriptConfig(
            key="clearmedi",
            file_name="clearmedi_script.py",
            output_glob="Files/Clearmedi_Camp_PD_report_*.xlsx",
            input_payload_builder=lambda s, e: f"{datetime.strptime(e, '%d-%m-%Y').strftime('%d/%m/%Y')}\n",
        ),
        ScriptConfig(
            key="motherhood",
            file_name="motherhood.py",
            output_glob="reports/Motherhood_Report_*.xlsx",
            input_payload_builder=lambda s, e: f"{s}\n{e}\n",
        ),
    ]

    images_dir = Path(args.images_dir)
    all_payloads = []
    # Base = 4 scripts + 4 exports + 2 WA steps
    progress = ProgressTracker(total_steps=10)

    for cfg in script_configs:
        if not Path(cfg.file_name).exists():
            raise FileNotFoundError(f"Script not found: {cfg.file_name}")
        payload = cfg.input_payload_builder(start_date_str, end_date_str)
        workbook_path = run_script_and_capture_xlsx(cfg.file_name, payload, cfg.output_glob)
        progress.tick(f"Report generated: {cfg.key}")
        print(f"[XLS] Using workbook: {workbook_path}")
        images = export_all_sheets_to_images(workbook_path, images_dir, cfg.key)
        progress.tick(f"Images exported: {cfg.key}")
        for sheet_name, section_title, image_path in images:
            all_payloads.append((cfg.key, sheet_name, section_title, image_path))

    # Add send steps after final count is known
    progress.extend_total(len(all_payloads))

    if args.channel == "twilio":
        if not phone_plus:
            raise ValueError("Twilio channel requires --phone.")
        print(f"[TW ] Sending {len(all_payloads)} images via Twilio...")
        twilio_results = []
        for report_key, sheet_name, section_title, image_path in all_payloads:
            caption = build_caption(report_key, section_title, end_date_str)
            result = send_via_twilio(phone_plus, caption, image_path)
            twilio_results.append(
                {
                    "report_key": report_key,
                    "sheet_name": sheet_name,
                    "section_title": section_title,
                    "image_path": str(image_path),
                    "caption": caption,
                    "sid": result["sid"],
                    "media_url": result["media_url"],
                }
            )
            progress.tick(f"Sent: {report_key} | {section_title}")
            print(f"[TW ] SENT {report_key} | {section_title} | SID={result['sid']}")
        print(json.dumps({"channel": "twilio", "count": len(twilio_results), "results": twilio_results}, indent=2))
        destination = phone_plus
        print(f"Done. Sent {len(all_payloads)} images to {destination} via Twilio")
        return

    if args.channel == "pywhatkit":
        if not phone_plus:
            raise ValueError("pywhatkit channel requires --phone.")
        print(f"[PWK] Sending {len(all_payloads)} images via pywhatkit (single window mode)...")
        open_whatsapp_chat_once(phone_plus, initial_wait=args.wa_initial_wait)
        for report_key, sheet_name, section_title, image_path in all_payloads:
            caption = build_caption(report_key, section_title, end_date_str)
            send_image_in_open_chat(image_path, caption, send_delay=args.wa_send_delay)
            progress.tick(f"Sent: {report_key} | {section_title}")
            print(f"[PWK] SENT {report_key} | {sheet_name} | {section_title}")
        print(f"Done. Sent {len(all_payloads)} images to {phone_plus} via pywhatkit")
        return

    raise ValueError(f"Unsupported channel: {args.channel}")


if __name__ == "__main__":
    main()

