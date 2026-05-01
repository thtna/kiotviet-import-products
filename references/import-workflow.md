# KiotViet Product Import Workflow

## Scope

This skill supports two observed KiotViet import modes:

- F&B mode: KiotViet F&B (`fnb.kiotviet.vn`), product path `Hang hoa` > `Danh muc`, import action `Import`, template asset `assets/MauFileSanPhamCOD.xlsx`.
- Retail mode: KiotViet retail (`/man`), product path `/man/#/Products`, import action `Import file`, template asset `assets/MauFileSanPham_Retail.xlsx`.

The bundled assets are baselines, not a substitute for checking a new live store. Before importing into any KiotViet store that has not been checked in the current task, download that store's current Excel template from its import popup and compare the sheet name and header row. If it differs, use that downloaded template with `--template` for both build and validation.

Do not include credentials in any generated artifact. Reading the UI and downloading the public template are fine; uploading or importing a file changes live store data and needs explicit confirmation at action-time.

## Immune Workflow

Use `scripts/immune_import.py` when stability matters more than manual step-by-step control. It performs:

1. Build from CSV, JSON, XLSX, or XLSM records.
2. Validate against the selected bundled or store-specific template.
3. Repair safe mechanical issues.
4. Validate the repaired workbook again.
5. Write a `.immune-report.json` showing actions, warnings, errors, and unresolved rows.

Safe repairs include:

- Rebuilding a workbook on the selected template and mapping columns by normalized header names.
- Generating or sanitizing product codes to plain ASCII alphanumeric values.
- Making duplicate product codes unique.
- Clearing duplicate barcodes.
- Normalizing numeric fields such as `100.000d` or `100,000` into numbers.
- Normalizing boolean fields such as `co/khong`, `yes/no`, or `true/false` into `1/0`.
- Converting unsupported F&B `Combo tuy chon` or `Buffet goi mon` to `Hang hoa`.
- Converting F&B `Che bien` without `Hang thanh phan` to `Hang hoa` and disabling stock tracking.
- Converting retail `Combo` without `Hang thanh phan` to `Hang hoa`.

The immune workflow must not guess missing product names or other ambiguous business data. If a row remains unresolved after repair, stop before import and ask for correction.

## Mode Selection

- Use `--mode fnb` for restaurant, cafe, kitchen, menu, or F&B catalogs.
- Use `--mode retail` for electronics, grocery, fashion, pharmacy, appliance, and normal retail catalogs.
- If a workbook is already prepared, `split_batches.py` can auto-detect retail from sheet `ProductTemplate`; otherwise pass the mode explicitly.
- For a new store, keep the downloaded template in the task workspace and pass it to scripts, for example `--template store-template.xlsx`, so validation matches that store's current KiotViet rules.

## F&B Import Popup Options

The observed F&B import popup contains:

- `Cap nhat co gia tri ton kho khong?`
  - `Khong (chi cap nhat thong tin hang hoa)`
  - `Co (cap nhat tat ca thong tin hang hoa va ton kho)`
- `Xu ly trung ma hang, khac ten hang hoa?`
  - `Bao loi va dung import`
  - `Thay the ten hang cu bang ten hang moi`
- `Trang thai kinh doanh ap dung tren?`
  - `Toan he thong`
  - `Chi nhanh`

F&B warnings:

- A single import accepts at most 5,000 products.
- Product codes with special characters or Vietnamese accents can make barcode printing and barcode use harder.
- Product images are displayed from URLs in the Excel file; images are not stored by uploading the workbook.
- Import does not support `Combo tuy chon` or `Buffet goi mon`.
- `Loai hang = Che bien` fails for new products unless `Hang thanh phan` is provided. For ordinary menu dishes without recipe components, use `Loai hang = Hang hoa` and set `Quan ly ton kho = 0`.

## Retail Import Popup Options

The observed retail import popup contains:

- `Xu ly trung ma hang/ma vach, khac ten hang hoa?`
  - `Bao loi va dung import`
  - `Thay the ten hang cu bang ten hang moi`
- `Xu ly trung ma vach, khac ma hang?`
  - `Bao loi va dung import`
  - `Thay the ma hang cu bang ma hang moi`
- `Cap nhat ton kho?`
  - `Khong`
  - `Co`
- `Cap nhat gia von?`
  - `Khong`
  - `Co`
- `Cap nhat mo ta?`
  - `Khong`
  - `Co`

Retail guidance:

- For adding new products, choose duplicate handling that reports errors instead of overwriting existing names or codes.
- Choose stock, cost, or description update only when the workbook intentionally contains those values and the user confirms the update.
- Use `Su dung Imei = 1` only for products that truly need serial/IMEI tracking.
- Use `Combo` only when `Hang thanh phan` is provided.

## F&B Template Columns

The bundled F&B template has one visible sheet named `Products` with these 28 headers:

1. `Loai hang`
2. `Loai thuc don`
3. `Nhom hang(3 Cap)`
4. `Ma hang`
5. `Ten hang hoa`
6. `Gia von`
7. `Gia ban`
8. `Ton kho`
9. `Dat hang`
10. `Ton nho nhat`
11. `Ton lon nhat`
12. `Ma DVT Co ban`
13. `Quy doi`
14. `Thuoc tinh`
15. `Ma HH Lien quan`
16. `DVT`
17. `Hinh anh (url1,url2...)`
18. `Trong luong`
19. `Dang kinh doanh`
20. `Duoc ban truc tiep`
21. `Mo ta`
22. `Mau ghi chu`
23. `La mon them`
24. `La hang dich vu tinh theo thoi gian su dung`
25. `Hang thanh phan`
26. `Mon them`
27. `Vi tri`
28. `Quan ly ton kho`

## Retail Template Columns

The bundled retail template has one visible sheet named `ProductTemplate` with these 27 headers:

1. `Loai hang`
2. `Nhom hang(3 Cap)`
3. `Ma hang`
4. `Ma vach`
5. `Ten hang`
6. `Thuong hieu`
7. `Gia ban`
8. `Gia von`
9. `Ton kho`
10. `Ton nho nhat`
11. `Ton lon nhat`
12. `DVT`
13. `Ma DVT Co ban`
14. `Quy doi`
15. `Thuoc tinh`
16. `Ma HH Lien quan`
17. `Hinh anh (url1,url2...)`
18. `Su dung Imei`
19. `Trong luong`
20. `Dang kinh doanh`
21. `Duoc ban truc tiep`
22. `Mo ta`
23. `Mau ghi chu`
24. `Vi tri`
25. `Hang thanh phan`
26. `Bao hanh`
27. `Bao tri dinh ky`

The real workbook headers use Vietnamese accents. The scripts preserve the exact header row from the selected asset; this reference removes accents only for easier searching.

## Typical Defaults

F&B menu items:

- `Loai hang`: `Hang hoa` for ordinary menu items without recipe components.
- `Loai thuc don`: `Do an`, `Do uong`, or `Khac`.
- `Nhom hang(3 Cap)`: current KiotViet group name, for example `Mon Salad`.
- `Gia von`, `Gia ban`, `Ton kho`, `Dat hang`, `Ton nho nhat`: numeric values.
- `Quy doi`: `1`.
- `Quan ly ton kho`: `0` for prepared/service menu items, `1` for stock-managed goods.

Retail products:

- `Loai hang`: `Hang hoa` for normal retail products.
- `Nhom hang(3 Cap)`: retail category, for example `Dien may/Noi com dien`.
- `Gia ban`, `Gia von`, `Ton kho`, `Ton nho nhat`, `Ton lon nhat`: numeric values.
- `DVT`: unit, for example `Chiec`, `Cai`, `Bo`, or `Hop`.
- `Quy doi`: `1`.
- `Su dung Imei`: `0` unless the product needs serial/IMEI tracking.
- `Dang kinh doanh`: `1`.
- `Duoc ban truc tiep`: `1`.

When the input data has more specific business rules, prefer the user's data over these defaults and validate before upload.
