#!/usr/bin/env python3
import argparse
import re
import sys
import unicodedata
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
ROW_LIMIT = 5000

NUMERIC_FIELDS = {
    "gia von",
    "gia ban",
    "ton kho",
    "dat hang",
    "ton nho nhat",
    "quy doi",
    "trong luong",
}
SOFT_NUMERIC_FIELDS = {"ton lon nhat"}
BOOLEAN_FIELDS = {
    "dang kinh doanh",
    "duoc ban truc tiep",
    "la mon them",
    "la hang dich vu tinh theo thoi gian su dung",
    "quan ly ton kho",
    "su dung imei",
}


def normalize_key(value):
    text = "" if value is None else str(value).strip().lower()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def strip_accents(value):
    return normalize_key(value)


def choose_template(mode, template):
    return template if template else TEMPLATES[mode]


def template_sheet(wb):
    if "Products" in wb.sheetnames:
        return wb["Products"]
    if "ProductTemplate" in wb.sheetnames:
        return wb["ProductTemplate"]
    return wb.active


def expected_headers_and_sheet(template):
    wb = load_workbook(template, data_only=True)
    ws = template_sheet(wb)
    return ws.title, [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]


def data_rows(ws, width):
    rows = []
    for row in range(2, ws.max_row + 1):
        values = [ws.cell(row, col).value for col in range(1, width + 1)]
        if any(v not in (None, "") for v in values):
            rows.append((row, values))
    return rows


def is_number(value):
    if value in (None, ""):
        return True
    if isinstance(value, (int, float)):
        return True
    text = str(value).strip().replace(",", "")
    return bool(re.fullmatch(r"-?\d+(\.\d+)?", text))


def is_boolish(value):
    if value in (None, ""):
        return True
    if isinstance(value, bool):
        return True
    return strip_accents(value) in {"0", "1", "true", "false", "co", "khong", "yes", "no"}


def code_has_accents(value):
    normalized = unicodedata.normalize("NFD", str(value or ""))
    return any(unicodedata.category(ch) == "Mn" for ch in normalized)


def field(row, header_by_norm, norm):
    header = header_by_norm.get(norm)
    return row.get(header) if header else None


def validate(path, template, mode, min_rows):
    errors = []
    warnings = []
    expected_sheet, expected = expected_headers_and_sheet(template)

    wb = load_workbook(path, data_only=True)
    ws = wb[expected_sheet] if expected_sheet in wb.sheetnames else wb.active
    if ws.title != expected_sheet:
        errors.append(f"Workbook should contain a sheet named '{expected_sheet}'.")

    actual = [ws.cell(1, col).value for col in range(1, len(expected) + 1)]
    if actual != expected:
        errors.append("Header row does not match the selected KiotViet template exactly.")

    rows = data_rows(ws, len(expected))
    if len(rows) < min_rows:
        errors.append(f"Workbook has {len(rows)} data rows; expected at least {min_rows}.")
    if len(rows) > ROW_LIMIT:
        errors.append(f"Workbook has {len(rows)} data rows; KiotViet allows at most {ROW_LIMIT}.")

    header_index = {header: idx for idx, header in enumerate(expected)}
    header_by_norm = {normalize_key(header): header for header in expected}
    required_norms = ["loai hang", "ma hang", "gia ban"]
    required_norms.append("ten hang hoa" if "ten hang hoa" in header_by_norm else "ten hang")
    if "loai thuc don" in header_by_norm:
        required_norms.append("loai thuc don")

    seen_codes = {}
    seen_barcodes = {}
    for excel_row, values in rows:
        row = {header: values[idx] if idx < len(values) else None for header, idx in header_index.items()}
        for norm in required_norms:
            header = header_by_norm.get(norm)
            if header and not str(row.get(header) or "").strip():
                errors.append(f"Row {excel_row}: missing required field '{header}'.")

        product_type = strip_accents(field(row, header_by_norm, "loai hang"))
        components = field(row, header_by_norm, "hang thanh phan")
        if mode == "fnb" and product_type in {"combo tuy chon", "buffet goi mon"}:
            errors.append(f"Row {excel_row}: product type is not supported by F&B Excel import.")
        if mode == "fnb" and product_type == "che bien" and not str(components or "").strip():
            errors.append(f"Row {excel_row}: F&B 'Che bien' items require 'Hang thanh phan'; use 'Hang hoa' for direct menu items without recipe components.")
        if mode == "retail" and product_type == "combo" and not str(components or "").strip():
            errors.append(f"Row {excel_row}: retail Combo items require 'Hang thanh phan'.")

        code = str(field(row, header_by_norm, "ma hang") or "").strip()
        if code:
            if code in seen_codes:
                errors.append(f"Row {excel_row}: duplicate product code '{code}' also appears on row {seen_codes[code]}.")
            else:
                seen_codes[code] = excel_row
            if re.search(r"\s", code):
                warnings.append(f"Row {excel_row}: product code '{code}' contains whitespace.")
            if code_has_accents(code):
                warnings.append(f"Row {excel_row}: product code '{code}' contains Vietnamese accents.")
            if not re.fullmatch(r"[A-Za-z0-9]+", code):
                warnings.append(f"Row {excel_row}: product code '{code}' is not plain ASCII alphanumeric.")

        barcode = str(field(row, header_by_norm, "ma vach") or "").strip()
        if barcode:
            if barcode in seen_barcodes:
                errors.append(f"Row {excel_row}: duplicate barcode '{barcode}' also appears on row {seen_barcodes[barcode]}.")
            else:
                seen_barcodes[barcode] = excel_row

        for norm, header in header_by_norm.items():
            value = row.get(header)
            if norm in NUMERIC_FIELDS and not is_number(value):
                errors.append(f"Row {excel_row}: field '{header}' must be numeric, got {value!r}.")
            if norm in SOFT_NUMERIC_FIELDS and not is_number(value):
                warnings.append(f"Row {excel_row}: field '{header}' is usually numeric, got {value!r}.")
            if norm in BOOLEAN_FIELDS and not is_boolish(value):
                errors.append(f"Row {excel_row}: field '{header}' should be blank, 0/1, true/false, co/khong, or yes/no.")

    return errors, warnings, len(rows)


def main():
    parser = argparse.ArgumentParser(description="Validate a KiotViet F&B or retail product import workbook.")
    parser.add_argument("--file", required=True, type=Path, help="KiotViet .xlsx workbook to validate.")
    parser.add_argument("--mode", choices=sorted(TEMPLATES), default="fnb", help="KiotViet template mode.")
    parser.add_argument("--template", type=Path, help="Override template workbook.")
    parser.add_argument("--min-rows", type=int, default=1, help="Minimum expected data rows.")
    args = parser.parse_args()

    try:
        template = choose_template(args.mode, args.template)
        errors, warnings, count = validate(args.file, template, args.mode, args.min_rows)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(f"Checked {args.file}: {count} product rows using {args.mode} template.")
    for warning in warnings:
        print(f"WARNING: {warning}")
    for error in errors:
        print(f"ERROR: {error}")

    if errors:
        print(f"Validation failed with {len(errors)} error(s) and {len(warnings)} warning(s).", file=sys.stderr)
        return 1

    print(f"Validation passed with {len(warnings)} warning(s).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
