#!/usr/bin/env python3
import argparse
import csv
import json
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

HANG_HOA = "H\u00e0ng h\u00f3a"
DO_AN = "\u0110\u1ed3 \u0103n"

ALIAS_TARGETS = {
    "type": ["loai hang"],
    "loai hang": ["loai hang"],
    "loai_hang": ["loai hang"],
    "menu_type": ["loai thuc don"],
    "loai thuc don": ["loai thuc don"],
    "loai_thuc_don": ["loai thuc don"],
    "category": ["nhom hang 3 cap", "nhom hang"],
    "nhom hang": ["nhom hang 3 cap", "nhom hang"],
    "nhom_hang": ["nhom hang 3 cap", "nhom hang"],
    "sku": ["ma hang"],
    "code": ["ma hang"],
    "ma hang": ["ma hang"],
    "ma_hang": ["ma hang"],
    "barcode": ["ma vach"],
    "bar_code": ["ma vach"],
    "ma vach": ["ma vach"],
    "ma_vach": ["ma vach"],
    "name": ["ten hang hoa", "ten hang"],
    "product_name": ["ten hang hoa", "ten hang"],
    "ten hang": ["ten hang hoa", "ten hang"],
    "ten_hang": ["ten hang hoa", "ten hang"],
    "ten hang hoa": ["ten hang hoa", "ten hang"],
    "ten_hang_hoa": ["ten hang hoa", "ten hang"],
    "brand": ["thuong hieu"],
    "thuong hieu": ["thuong hieu"],
    "thuong_hieu": ["thuong hieu"],
    "cost": ["gia von"],
    "gia von": ["gia von"],
    "gia_von": ["gia von"],
    "price": ["gia ban"],
    "gia ban": ["gia ban"],
    "gia_ban": ["gia ban"],
    "stock": ["ton kho"],
    "ton kho": ["ton kho"],
    "ton_kho": ["ton kho"],
    "ordered": ["dat hang"],
    "dat hang": ["dat hang"],
    "dat_hang": ["dat hang"],
    "min_stock": ["ton nho nhat"],
    "ton nho nhat": ["ton nho nhat"],
    "ton_nho_nhat": ["ton nho nhat"],
    "max_stock": ["ton lon nhat"],
    "ton lon nhat": ["ton lon nhat"],
    "ton_lon_nhat": ["ton lon nhat"],
    "unit": ["dvt"],
    "dvt": ["dvt"],
    "base_unit_code": ["ma dvt co ban"],
    "ma dvt co ban": ["ma dvt co ban"],
    "ma_dvt_co_ban": ["ma dvt co ban"],
    "conversion": ["quy doi"],
    "quy doi": ["quy doi"],
    "quy_doi": ["quy doi"],
    "attribute": ["thuoc tinh"],
    "thuoc tinh": ["thuoc tinh"],
    "thuoc_tinh": ["thuoc tinh"],
    "related_sku": ["ma hh lien quan"],
    "ma hh lien quan": ["ma hh lien quan"],
    "ma_hh_lien_quan": ["ma hh lien quan"],
    "image_urls": ["hinh anh url1 url2"],
    "images": ["hinh anh url1 url2"],
    "hinh anh": ["hinh anh url1 url2"],
    "hinh_anh": ["hinh anh url1 url2"],
    "imei": ["su dung imei"],
    "su dung imei": ["su dung imei"],
    "su_dung_imei": ["su dung imei"],
    "weight": ["trong luong"],
    "trong luong": ["trong luong"],
    "trong_luong": ["trong luong"],
    "active": ["dang kinh doanh"],
    "dang kinh doanh": ["dang kinh doanh"],
    "dang_kinh_doanh": ["dang kinh doanh"],
    "direct_sale": ["duoc ban truc tiep"],
    "duoc ban truc tiep": ["duoc ban truc tiep"],
    "duoc_ban_truc_tiep": ["duoc ban truc tiep"],
    "description": ["mo ta"],
    "mo ta": ["mo ta"],
    "mo_ta": ["mo ta"],
    "note_template": ["mau ghi chu"],
    "mau ghi chu": ["mau ghi chu"],
    "mau_ghi_chu": ["mau ghi chu"],
    "addon": ["la mon them"],
    "la mon them": ["la mon them"],
    "la_mon_them": ["la mon them"],
    "time_service": ["la hang dich vu tinh theo thoi gian su dung"],
    "components": ["hang thanh phan"],
    "hang thanh phan": ["hang thanh phan"],
    "hang_thanh_phan": ["hang thanh phan"],
    "addons": ["mon them"],
    "mon them": ["mon them"],
    "mon_them": ["mon them"],
    "location": ["vi tri"],
    "vi tri": ["vi tri"],
    "vi_tri": ["vi tri"],
    "stock_managed": ["quan ly ton kho"],
    "quan ly ton kho": ["quan ly ton kho"],
    "quan_ly_ton_kho": ["quan ly ton kho"],
    "warranty": ["bao hanh"],
    "bao hanh": ["bao hanh"],
    "bao_hanh": ["bao hanh"],
    "maintenance": ["bao tri dinh ky"],
    "bao tri dinh ky": ["bao tri dinh ky"],
    "bao_tri_dinh_ky": ["bao tri dinh ky"],
}

DEFAULTS_BY_NORM = {
    "loai hang": HANG_HOA,
    "loai thuc don": DO_AN,
    "gia von": 0,
    "gia ban": 0,
    "ton kho": 0,
    "dat hang": 0,
    "ton nho nhat": 0,
    "ton lon nhat": "",
    "dvt": "",
    "ma dvt co ban": "",
    "quy doi": 1,
    "thuoc tinh": "",
    "ma hh lien quan": "",
    "hinh anh url1 url2": "",
    "su dung imei": 0,
    "trong luong": "",
    "dang kinh doanh": 1,
    "duoc ban truc tiep": 1,
    "mo ta": "",
    "mau ghi chu": "",
    "la mon them": "",
    "la hang dich vu tinh theo thoi gian su dung": "",
    "hang thanh phan": "",
    "mon them": "",
    "vi tri": "",
    "quan ly ton kho": 1,
    "bao hanh": "",
    "bao tri dinh ky": "",
}


def normalize_key(value):
    text = str(value or "").strip().lower()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return text


def clean_auto_code(value):
    text = str(value or "").strip()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = re.sub(r"[^A-Za-z0-9]+", "", text).upper()
    return text


def choose_template(mode, template):
    return template if template else TEMPLATES[mode]


def template_sheet(wb):
    if "Products" in wb.sheetnames:
        return wb["Products"]
    if "ProductTemplate" in wb.sheetnames:
        return wb["ProductTemplate"]
    return wb.active


def load_headers(template):
    wb = load_workbook(template)
    ws = template_sheet(wb)
    return [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]


def read_records(path):
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))
    if suffix == ".json":
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        if isinstance(data, dict):
            data = data.get("products") or data.get("items") or data.get("rows")
        if not isinstance(data, list):
            raise ValueError("JSON input must be a list, or an object with products/items/rows.")
        return data
    if suffix in {".xlsx", ".xlsm"}:
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
        records = []
        for row in range(2, ws.max_row + 1):
            values = [ws.cell(row, col).value for col in range(1, ws.max_column + 1)]
            if any(v not in (None, "") for v in values):
                records.append(dict(zip(headers, values)))
        return records
    raise ValueError("Input must be .csv, .json, .xlsx, or .xlsm")


def resolve_target_header(input_key, header_map):
    norm = normalize_key(input_key)
    if norm in header_map:
        return header_map[norm]
    for target_norm in ALIAS_TARGETS.get(norm, []):
        if target_norm in header_map:
            return header_map[target_norm]
    return None


def first_header(header_map, *norm_names):
    for norm in norm_names:
        if norm in header_map:
            return header_map[norm]
    return None


def canonicalize_record(record, headers, row_index, auto_code_prefix):
    header_map = {normalize_key(h): h for h in headers}
    output = {header: DEFAULTS_BY_NORM.get(normalize_key(header), "") for header in headers}

    for key, value in record.items():
        target = resolve_target_header(key, header_map)
        if target and value is not None:
            output[target] = value

    code_header = first_header(header_map, "ma hang")
    name_header = first_header(header_map, "ten hang hoa", "ten hang")
    if code_header and not str(output.get(code_header) or "").strip():
        name_part = clean_auto_code(output.get(name_header, ""))[:18] if name_header else ""
        output[code_header] = f"{auto_code_prefix}{row_index:05d}{name_part[:8]}" if name_part else f"{auto_code_prefix}{row_index:05d}"
    return output


def write_workbook(template, records, output_path, auto_code_prefix):
    headers = load_headers(template)
    if len(records) > ROW_LIMIT:
        raise ValueError(f"KiotViet allows at most {ROW_LIMIT} products per import file; got {len(records)}.")

    wb = load_workbook(template)
    ws = template_sheet(wb)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for row_index, record in enumerate(records, start=1):
        item = canonicalize_record(record, headers, row_index, auto_code_prefix)
        for col, header in enumerate(headers, start=1):
            ws.cell(row=row_index + 1, column=col, value=item.get(header, ""))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return len(records)


def main():
    parser = argparse.ArgumentParser(description="Build a KiotViet F&B or retail product import workbook.")
    parser.add_argument("--input", required=True, type=Path, help="Source .csv, .json, .xlsx, or .xlsm product list.")
    parser.add_argument("--output", required=True, type=Path, help="Output KiotViet .xlsx file.")
    parser.add_argument("--mode", choices=sorted(TEMPLATES), default="fnb", help="KiotViet template mode.")
    parser.add_argument("--template", type=Path, help="Override template workbook.")
    parser.add_argument("--auto-code-prefix", default="KVIMP", help="Prefix for generated product codes when missing.")
    args = parser.parse_args()

    try:
        template = choose_template(args.mode, args.template)
        records = read_records(args.input)
        count = write_workbook(template, records, args.output, args.auto_code_prefix)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(f"Built {args.output} with {count} product rows using {args.mode} template.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
