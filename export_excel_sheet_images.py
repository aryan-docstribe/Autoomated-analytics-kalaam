import argparse
import json
import os
from pathlib import Path

import excel2img


def parse_args():
    parser = argparse.ArgumentParser(
        description="Export specific Excel sheets to PNG images."
    )
    parser.add_argument("--excel-file", required=True, help="Path to the Excel workbook")
    parser.add_argument(
        "--sheet",
        action="append",
        required=True,
        help="Sheet name to export. Repeat for multiple sheets.",
    )
    parser.add_argument(
        "--output-dir",
        default="reports\\images",
        help="Directory to store exported images",
    )
    return parser.parse_args()


def sanitize_name(name):
    safe = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in name)
    return safe.strip("_") or "sheet"


def main():
    args = parse_args()
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    exports = []
    for sheet_name in args.sheet:
        image_name = f"{Path(args.excel_file).stem}__{sanitize_name(sheet_name)}.png"
        image_path = output_dir / image_name
        excel2img.export_img(args.excel_file, str(image_path), sheet_name, None)
        exports.append(
            {
                "sheet_name": sheet_name,
                "image_path": str(image_path.resolve()),
            }
        )

    print(
        json.dumps(
            {
                "excel_file": str(Path(args.excel_file).resolve()),
                "output_dir": str(output_dir.resolve()),
                "exports": exports,
            },
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
