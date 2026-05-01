---
name: kiotviet-import-products
description: Build, validate, batch, self-heal, and prepare KiotViet F&B or retail product import Excel files from product lists. Use when Codex needs to add or update 500-5000 products in KiotViet by Excel, convert CSV/JSON/XLSX product data into KiotViet F&B MauFileSanPhamCOD.xlsx or retail MauFileSanPham.xlsx format, validate a KiotViet import workbook before upload, split product imports into safe batches, auto-repair common import workbook errors, check the live store-specific Excel template before importing into a new KiotViet store, or guide a user through KiotViet F&B Hang hoa / Danh muc / Import or retail Products / Import file workflows.
---

# KiotViet Import Products

## Overview

Use this skill to prepare KiotViet F&B and retail product imports safely. It creates Excel files from product data, validates workbooks against the observed KiotViet templates, and documents the browser import workflows.

Never store KiotViet credentials in the skill, generated files, scripts, logs, or references. Uploading/importing a file into KiotViet changes live store data, so stop for explicit user confirmation before choosing a file or clicking any final upload/import/complete action.

## Quick Workflow

1. Read `references/import-workflow.md` when you need UI details, import options, template columns, or cautions.
2. Choose the mode:
   - `fnb` for KiotViet F&B stores using `assets/MauFileSanPhamCOD.xlsx`.
   - `retail` for KiotViet retail stores using `assets/MauFileSanPham_Retail.xlsx`.
3. For any new KiotViet store, log in and download/check that store's current Excel template before preparing or importing a live file. Use the bundled template only as a baseline when the store-specific template has not changed.
4. Put the source product list in CSV, JSON, or XLSX form. Prefer stable product codes and clean numeric fields.
5. For the most stable path, build through the immune wrapper. It builds, validates, safely repairs common mechanical errors, validates again, and writes a JSON report:

```bash
python scripts/immune_import.py build --mode retail --input products.csv --output kiotviet-import.xlsx
```

With a live store-specific template:

```bash
python scripts/immune_import.py build --mode retail --template store-template.xlsx --input products.csv --output kiotviet-import.xlsx
```

6. For manual control, build a KiotViet workbook:

```bash
python scripts/build_import_excel.py --mode retail --input products.csv --output kiotviet-import.xlsx
```

When using a newly downloaded store-specific template, pass it explicitly:

```bash
python scripts/build_import_excel.py --mode retail --template store-template.xlsx --input products.csv --output kiotviet-import.xlsx
```

7. Validate before upload:

```bash
python scripts/validate_import_excel.py --mode retail --file kiotviet-import.xlsx --min-rows 500
```

When a store-specific template was used, validate against the same template:

```bash
python scripts/validate_import_excel.py --mode retail --template store-template.xlsx --file kiotviet-import.xlsx --min-rows 500
```

8. If validation fails on an existing workbook, repair it safely and validate the repaired result:

```bash
python scripts/immune_import.py repair --mode retail --template store-template.xlsx --input broken.xlsx --output repaired.xlsx
```

9. If the workbook exceeds KiotViet's 5,000-row limit, split it:

```bash
python scripts/split_batches.py --mode retail --file kiotviet-import.xlsx --out-dir batches --max-rows 5000
```

10. Only after validation passes, guide the user through the matching KiotViet UI:
   - F&B: `Hang hoa` > `Danh muc` > `Import`.
   - Retail: `/man/#/Products` > `Import file`.

Confirm at action-time before choosing a file or clicking any upload/import/complete action.

## Data Rules

- Use the bundled template matching the mode as a baseline:
  - F&B: `assets/MauFileSanPhamCOD.xlsx`, sheet `Products`.
  - Retail: `assets/MauFileSanPham_Retail.xlsx`, sheet `ProductTemplate`.
- Before importing into any store that has not been checked in the current task, download and inspect that store's current Excel import template. If its sheet name or header row differs from the bundled baseline, build and validate with `--template <store-template.xlsx>`.
- Keep the first sheet name and first row exactly as the selected template.
- KiotViet allows up to 5,000 products per import file.
- For reliable new-product imports, require or generate unique `Ma hang` values. Codes should be ASCII alphanumeric where possible.
- F&B: do not use `Combo tuy chon` or `Buffet goi mon`; the observed KiotViet popup says those are not supported by import.
- F&B: use `Loai hang = Hang hoa` with `Quan ly ton kho = 0` for normal prepared menu items that do not have recipe components. Use `Che bien` only when `Hang thanh phan` is provided.
- Retail: use `Combo` only when `Hang thanh phan` is provided. Set `Su dung Imei = 1` only for products that really need IMEI/serial tracking.
- Image values must be image URLs in `Hinh anh (url1,url2...)`; the import does not embed image files.
- The immune wrapper may automatically repair safe mechanical issues: rebuilt header order on the selected template, missing/duplicate/invalid product codes, duplicate barcodes, numeric currency text, boolean text, unsupported F&B import types, F&B `Che bien` without components, and retail `Combo` without components. It must not guess missing product names or ambiguous business data; unresolved items must block import.

## Scripts

- `scripts/build_import_excel.py`: Converts CSV, JSON, or XLSX product records into the selected KiotViet template. It accepts `--mode fnb` or `--mode retail` plus exact KiotViet headers or common aliases such as `ma_hang`, `ten_hang`, `gia_ban`, and `ton_kho`.
- `scripts/validate_import_excel.py`: Checks headers, row count, duplicates, required fields, unsupported product types, numeric fields, boolean-like fields, and mode-specific component rules.
- `scripts/split_batches.py`: Splits a prepared KiotViet workbook into multiple template-preserving files. It accepts `--mode fnb`, `--mode retail`, or auto-detects from the workbook sheet name.
- `scripts/immune_import.py`: Builds or repairs workbooks with safe self-healing, revalidates the final file, writes a `.immune-report.json`, and automatically batches inputs above 5,000 rows.
- `scripts/self_test.py`: Runs the skill validation, F&B and retail smoke builds, positive and negative immune tests, and optional `--stress` 5,000-row checks.

Use `python <script> --help` for options.
