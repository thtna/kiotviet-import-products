#!/usr/bin/env python3
import argparse
import json
import re
import shutil
import sys
import unicodedata
from pathlib import Path

from openpyxl import load_workbook

import build_import_excel as builder
import split_batches as splitter
import validate_import_excel as validator

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ROW_LIMIT = 5000
HANG_HOA = builder.HANG_HOA
DO_AN = builder.DO_AN


def normalize_key(value):
    return validator.normalize_key(value)


def strip_accents(value):
    return validator.strip_accents(value)


def choose_template(mode, template):
    return template if template else builder.TEMPLATES[mode]


def expected_headers(template):
    sheet_name, headers = validator.expected_headers_and_sheet(template)
    return sheet_name, headers


def data_rows(ws):
    rows = []
    for row in range(2, ws.max_row + 1):
        values = [ws.cell(row, col).value for col in range(1, ws.max_column + 1)]
        if any(value not in (None, "") for value in values):
            rows.append((row, values))
    return rows


def parse_number(value):
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return value
    text = str(value).strip()
    cleaned = re.sub(r"[^0-9,.\-]", "", text)
    if cleaned in {"", "-", ".", ","}:
        return None
    if "." in cleaned and "," in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "." in cleaned:
        parts = cleaned.split(".")
        if len(parts) > 1 and all(len(part) == 3 for part in parts[1:]):
            cleaned = "".join(parts)
    elif "," in cleaned:
        parts = cleaned.split(",")
        if len(parts) > 1 and all(len(part) == 3 for part in parts[1:]):
            cleaned = "".join(parts)
        else:
            cleaned = cleaned.replace(",", ".")
    try:
        number = float(cleaned)
    except ValueError:
        return None
    return int(number) if number.is_integer() else number


def parse_bool(value, default):
    if value in (None, ""):
        return default
    if isinstance(value, bool):
        return 1 if value else 0
    norm = strip_accents(value)
    if norm in {"1", "true", "co", "yes", "y"}:
        return 1
    if norm in {"0", "false", "khong", "no", "n"}:
        return 0
    return default


def sanitize_code(value, prefix, row_number):
    raw = str(value or "").strip()
    raw = unicodedata.normalize("NFD", raw)
    raw = "".join(ch for ch in raw if unicodedata.category(ch) != "Mn")
    code = re.sub(r"[^A-Za-z0-9]+", "", raw).upper()
    return code or f"{prefix}{row_number:05d}"


def unique_code(base, seen):
    code = base
    counter = 1
    while code in seen:
        suffix = str(counter)
        code = f"{base[: max(1, 32 - len(suffix))]}{suffix}"
        counter += 1
    seen.add(code)
    return code


def first_header(header_by_norm, *norms):
    for norm in norms:
        header = header_by_norm.get(norm)
        if header:
            return header
    return None


def source_value(values, source_positions, expected_header):
    source_index = source_positions.get(normalize_key(expected_header))
    if source_index is None or source_index >= len(values):
        return ""
    return values[source_index]


def repair_workbook(source_path, output_path, template, mode, auto_code_prefix):
    sheet_name, headers = expected_headers(template)
    expected_by_norm = {normalize_key(header): header for header in headers}
    source_wb = load_workbook(source_path, data_only=True)
    source_ws = source_wb[sheet_name] if sheet_name in source_wb.sheetnames else source_wb.active
    source_headers = [source_ws.cell(1, col).value for col in range(1, source_ws.max_column + 1)]
    source_positions = {normalize_key(header): idx for idx, header in enumerate(source_headers)}

    repaired_wb = load_workbook(template)
    repaired_ws = splitter.template_sheet(repaired_wb)
    if repaired_ws.max_row > 1:
        repaired_ws.delete_rows(2, repaired_ws.max_row - 1)

    report = {
        "source": str(source_path),
        "output": str(output_path),
        "mode": mode,
        "template": str(template),
        "actions": [],
        "unresolved": [],
    }
    if [normalize_key(header) for header in source_headers[: len(headers)]] != [normalize_key(header) for header in headers]:
        report["actions"].append("Rebuilt workbook on the selected KiotViet template and mapped columns by normalized header names.")

    header_by_norm = {normalize_key(header): header for header in headers}
    code_header = first_header(header_by_norm, "ma hang")
    barcode_header = first_header(header_by_norm, "ma vach")
    name_header = first_header(header_by_norm, "ten hang hoa", "ten hang")
    type_header = first_header(header_by_norm, "loai hang")
    menu_type_header = first_header(header_by_norm, "loai thuc don")
    components_header = first_header(header_by_norm, "hang thanh phan")
    stock_managed_header = first_header(header_by_norm, "quan ly ton kho")

    seen_codes = set()
    seen_barcodes = set()
    repaired_count = 0
    for output_row, (excel_row, values) in enumerate(data_rows(source_ws), start=2):
        row = {}
        for header in headers:
            value = source_value(values, source_positions, header)
            if value in (None, ""):
                value = builder.DEFAULTS_BY_NORM.get(normalize_key(header), "")
            row[header] = value

        if type_header and not str(row.get(type_header) or "").strip():
            row[type_header] = HANG_HOA
            report["actions"].append(f"Row {excel_row}: filled missing product type with Hang hoa.")
        if menu_type_header and not str(row.get(menu_type_header) or "").strip():
            row[menu_type_header] = DO_AN
            report["actions"].append(f"Row {excel_row}: filled missing menu type with Do an.")

        for norm in validator.NUMERIC_FIELDS | validator.SOFT_NUMERIC_FIELDS:
            header = expected_by_norm.get(norm)
            if not header:
                continue
            value = row.get(header)
            if value in (None, ""):
                continue
            parsed = parse_number(value)
            if parsed is not None:
                if parsed != value:
                    report["actions"].append(f"Row {excel_row}: normalized numeric field '{header}'.")
                row[header] = parsed
            elif norm in validator.NUMERIC_FIELDS:
                row[header] = builder.DEFAULTS_BY_NORM.get(norm, 0)
                report["actions"].append(f"Row {excel_row}: replaced invalid numeric field '{header}' with a safe default.")
            else:
                row[header] = ""
                report["actions"].append(f"Row {excel_row}: cleared invalid soft numeric field '{header}'.")

        for norm in validator.BOOLEAN_FIELDS:
            header = expected_by_norm.get(norm)
            if not header:
                continue
            default = builder.DEFAULTS_BY_NORM.get(norm, "")
            if default == "":
                default = 0
            normalized = parse_bool(row.get(header), default)
            if normalized != row.get(header):
                report["actions"].append(f"Row {excel_row}: normalized boolean field '{header}'.")
            row[header] = normalized

        product_type = strip_accents(row.get(type_header, "")) if type_header else ""
        components = str(row.get(components_header, "") or "").strip() if components_header else ""
        if mode == "fnb" and product_type in {"combo tuy chon", "buffet goi mon"}:
            row[type_header] = HANG_HOA
            product_type = "hang hoa"
            report["actions"].append(f"Row {excel_row}: converted unsupported F&B product type to Hang hoa.")
        if mode == "fnb" and product_type == "che bien" and not components:
            row[type_header] = HANG_HOA
            if stock_managed_header:
                row[stock_managed_header] = 0
            report["actions"].append(f"Row {excel_row}: converted Che bien without components to Hang hoa and disabled stock tracking.")
        if mode == "retail" and product_type == "combo" and not components:
            row[type_header] = HANG_HOA
            report["actions"].append(f"Row {excel_row}: converted Combo without components to Hang hoa.")

        if code_header:
            old_code = row.get(code_header)
            cleaned = sanitize_code(old_code, auto_code_prefix, repaired_count + 1)
            code = unique_code(cleaned, seen_codes)
            if code != str(old_code or "").strip():
                report["actions"].append(f"Row {excel_row}: repaired product code.")
            row[code_header] = code

        if barcode_header:
            barcode = str(row.get(barcode_header) or "").strip()
            if barcode and barcode in seen_barcodes:
                row[barcode_header] = ""
                report["actions"].append(f"Row {excel_row}: cleared duplicate barcode.")
            elif barcode:
                seen_barcodes.add(barcode)

        if name_header and not str(row.get(name_header) or "").strip():
            report["unresolved"].append(f"Row {excel_row}: product name is missing and was not auto-filled.")

        for col, header in enumerate(headers, start=1):
            repaired_ws.cell(output_row, col, row.get(header, ""))
        repaired_count += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    repaired_wb.save(output_path)
    report["rows"] = repaired_count
    return report


def validate_path(path, template, mode, min_rows):
    errors, warnings, count = validator.validate(path, template, mode, min_rows)
    return {"path": str(path), "rows": count, "errors": errors, "warnings": warnings}


def write_report(report_path, report):
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8-sig")


def run_repair(args):
    template = choose_template(args.mode, args.template)
    report = repair_workbook(args.input, args.output, template, args.mode, args.auto_code_prefix)
    validation = validate_path(args.output, template, args.mode, args.min_rows)
    report["validation"] = validation
    report_path = args.report or args.output.with_suffix(".immune-report.json")
    write_report(report_path, report)
    print(f"Repaired workbook: {args.output}")
    print(f"Immune report: {report_path}")
    print(f"Rows: {validation['rows']}; errors: {len(validation['errors'])}; warnings: {len(validation['warnings'])}")
    for error in validation["errors"]:
        print(f"ERROR: {error}")
    return 1 if validation["errors"] or report["unresolved"] else 0


def chunks(items, size):
    for start in range(0, len(items), size):
        yield start // size + 1, items[start : start + size]


def build_one(records, output, template, mode, args, report, min_rows=None):
    expected_min_rows = args.min_rows if min_rows is None else min_rows
    builder.write_workbook(template, records, output, args.auto_code_prefix)
    first_validation = validate_path(output, template, mode, expected_min_rows)
    report["runs"].append({"stage": "initial_validate", **first_validation})
    if not first_validation["errors"]:
        report["runs"].append({"stage": "final", **first_validation, "unresolved": []})
        return output

    healed = output.with_name(f"{output.stem}-healed{output.suffix}")
    heal_report = repair_workbook(output, healed, template, mode, args.auto_code_prefix)
    second_validation = validate_path(healed, template, mode, expected_min_rows)
    report["runs"].append({"stage": "healed_validate", **second_validation, "heal_actions": heal_report["actions"], "unresolved": heal_report["unresolved"]})
    if not second_validation["errors"] and not heal_report["unresolved"]:
        shutil.copy2(healed, output)
        report["runs"].append({"stage": "promoted_healed_file", "path": str(output)})
        report["runs"].append({"stage": "final", **second_validation, "path": str(output), "unresolved": []})
        return output
    report["runs"].append({"stage": "final", **second_validation, "unresolved": heal_report["unresolved"]})
    return healed


def run_build(args):
    template = choose_template(args.mode, args.template)
    records = builder.read_records(args.input)
    report = {
        "source": str(args.input),
        "mode": args.mode,
        "template": str(template),
        "output": str(args.output),
        "runs": [],
    }
    if len(records) > ROW_LIMIT:
        out_dir = args.out_dir or args.output.with_suffix("")
        out_dir.mkdir(parents=True, exist_ok=True)
        report["batch_dir"] = str(out_dir)
        outputs = []
        for batch_number, batch_records in chunks(records, ROW_LIMIT):
            batch_output = out_dir / f"{args.output.stem}-batch-{batch_number:02d}.xlsx"
            outputs.append(build_one(batch_records, batch_output, template, args.mode, args, report, min_rows=1))
        report["outputs"] = [str(path) for path in outputs]
    else:
        output = build_one(records, args.output, template, args.mode, args, report)
        report["outputs"] = [str(output)]

    report_path = args.report or args.output.with_suffix(".immune-report.json")
    write_report(report_path, report)
    final_runs = [run for run in report["runs"] if run.get("stage") == "final"]
    error_count = sum(len(run.get("errors", [])) for run in final_runs)
    unresolved_count = sum(len(run.get("unresolved", [])) for run in final_runs)
    print(f"Immune build completed. Report: {report_path}")
    for path in report["outputs"]:
        print(path)
    if error_count or unresolved_count:
        print(f"Completed with remaining issues: errors={error_count}, unresolved={unresolved_count}", file=sys.stderr)
        return 1
    print("Completed with no remaining validation errors.")
    return 0


def main():
    parser = argparse.ArgumentParser(description="Build or repair KiotViet import files with safe self-healing.")
    subparsers = parser.add_subparsers(dest="command", required=True)

    build_parser = subparsers.add_parser("build", help="Build, validate, auto-repair, and optionally split product import files.")
    build_parser.add_argument("--input", required=True, type=Path, help="Source .csv, .json, .xlsx, or .xlsm product list.")
    build_parser.add_argument("--output", required=True, type=Path, help="Output KiotViet .xlsx file.")
    build_parser.add_argument("--mode", choices=sorted(builder.TEMPLATES), default="fnb", help="KiotViet template mode.")
    build_parser.add_argument("--template", type=Path, help="Override template workbook from the live store.")
    build_parser.add_argument("--auto-code-prefix", default="KVIMP", help="Prefix for generated or repaired product codes.")
    build_parser.add_argument("--min-rows", type=int, default=1, help="Minimum expected data rows.")
    build_parser.add_argument("--out-dir", type=Path, help="Batch output directory when input exceeds 5,000 rows.")
    build_parser.add_argument("--report", type=Path, help="Path for the JSON immune report.")
    build_parser.set_defaults(func=run_build)

    repair_parser = subparsers.add_parser("repair", help="Repair an existing KiotViet import workbook against a selected template.")
    repair_parser.add_argument("--input", required=True, type=Path, help="Existing KiotViet .xlsx workbook.")
    repair_parser.add_argument("--output", required=True, type=Path, help="Repaired KiotViet .xlsx file.")
    repair_parser.add_argument("--mode", choices=sorted(builder.TEMPLATES), default="fnb", help="KiotViet template mode.")
    repair_parser.add_argument("--template", type=Path, help="Override template workbook from the live store.")
    repair_parser.add_argument("--auto-code-prefix", default="KVIMP", help="Prefix for generated or repaired product codes.")
    repair_parser.add_argument("--min-rows", type=int, default=1, help="Minimum expected data rows.")
    repair_parser.add_argument("--report", type=Path, help="Path for the JSON immune report.")
    repair_parser.set_defaults(func=run_repair)

    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
