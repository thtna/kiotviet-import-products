#!/usr/bin/env python3
import argparse
import math
import sys
from pathlib import Path

from openpyxl import load_workbook

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
TEMPLATES = {
    "fnb": SKILL_DIR / "assets" / "MauFileSanPhamCOD.xlsx",
    "retail": SKILL_DIR / "assets" / "MauFileSanPham_Retail.xlsx",
}


def template_sheet(wb):
    if "Products" in wb.sheetnames:
        return wb["Products"]
    if "ProductTemplate" in wb.sheetnames:
        return wb["ProductTemplate"]
    return wb.active


def rows_with_data(ws):
    rows = []
    for row in range(2, ws.max_row + 1):
        values = [ws.cell(row, col).value for col in range(1, ws.max_column + 1)]
        if any(v not in (None, "") for v in values):
            rows.append(values)
    return rows


def copy_batch(template, rows, output_path):
    wb = load_workbook(template)
    ws = template_sheet(wb)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for row_index, values in enumerate(rows, start=2):
        for col, value in enumerate(values, start=1):
            ws.cell(row=row_index, column=col, value=value)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def detect_mode(path):
    wb = load_workbook(path, read_only=True)
    if "ProductTemplate" in wb.sheetnames:
        return "retail"
    return "fnb"


def split_file(path, template, out_dir, max_rows):
    source_wb = load_workbook(path, data_only=True)
    source_ws = template_sheet(source_wb)
    rows = rows_with_data(source_ws)
    if not rows:
        raise ValueError("No product rows found.")
    if max_rows < 1 or max_rows > 5000:
        raise ValueError("--max-rows must be between 1 and 5000.")

    batch_count = math.ceil(len(rows) / max_rows)
    outputs = []
    stem = path.stem
    for batch_index in range(batch_count):
        start = batch_index * max_rows
        batch_rows = rows[start : start + max_rows]
        output_path = out_dir / f"{stem}-batch-{batch_index + 1:02d}.xlsx"
        copy_batch(template, batch_rows, output_path)
        outputs.append(output_path)
    return outputs


def main():
    parser = argparse.ArgumentParser(description="Split a KiotViet product import workbook into batches.")
    parser.add_argument("--file", required=True, type=Path, help="Prepared KiotViet .xlsx workbook.")
    parser.add_argument("--out-dir", required=True, type=Path, help="Directory for batch workbooks.")
    parser.add_argument("--max-rows", type=int, default=5000, help="Maximum product rows per batch.")
    parser.add_argument("--mode", choices=sorted(TEMPLATES), help="KiotViet template mode. Defaults to auto-detect from input workbook.")
    parser.add_argument("--template", type=Path, help="Override template workbook.")
    args = parser.parse_args()

    try:
        mode = args.mode or detect_mode(args.file)
        template = args.template or TEMPLATES[mode]
        outputs = split_file(args.file, template, args.out_dir, args.max_rows)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(f"Created {len(outputs)} batch file(s):")
    for output in outputs:
        print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
