#!/usr/bin/env python3
import argparse
import contextlib
import csv
import importlib.util
import io
import subprocess
import sys
import tempfile
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent


def load_module(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


builder = load_module("kv_builder", SCRIPT_DIR / "build_import_excel.py")
validator = load_module("kv_validator", SCRIPT_DIR / "validate_import_excel.py")
immune = load_module("kv_immune", SCRIPT_DIR / "immune_import.py")


def assert_ok(condition, message):
    if not condition:
        raise AssertionError(message)


def validate_workbook(path, mode, min_rows):
    errors, warnings, count = validator.validate(path, validator.TEMPLATES[mode], mode, min_rows)
    assert_ok(not errors, f"{mode} workbook validation errors: {errors[:5]}")
    return count, warnings


def write_csv(path, rows, fieldnames):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def run_immune_build(args):
    stdout = io.StringIO()
    stderr = io.StringIO()
    with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
        rc = immune.run_build(args)
    return rc, stdout.getvalue(), stderr.getvalue()


def smoke_builds(temp):
    retail_csv = temp / "retail_smoke.csv"
    write_csv(
        retail_csv,
        [
            {
                "ma_hang": "SMKRT001",
                "ma_vach": "8930000000010",
                "ten_hang": "Noi com dien smoke",
                "nhom_hang": "Dien may/Noi com dien",
                "gia_ban": 650000,
                "gia_von": 500000,
                "ton_kho": 10,
                "dvt": "Cai",
                "su_dung_imei": 0,
            }
        ],
        ["ma_hang", "ma_vach", "ten_hang", "nhom_hang", "gia_ban", "gia_von", "ton_kho", "dvt", "su_dung_imei"],
    )
    retail_xlsx = temp / "retail_smoke.xlsx"
    builder.write_workbook(builder.TEMPLATES["retail"], builder.read_records(retail_csv), retail_xlsx, "SMKRT")
    count, warnings = validate_workbook(retail_xlsx, "retail", 1)
    print(f"retail smoke: rows={count}, warnings={len(warnings)}")

    fnb_csv = temp / "fnb_smoke.csv"
    write_csv(
        fnb_csv,
        [
            {
                "ma_hang": "SMKFB001",
                "ten_hang_hoa": "Sup hai san smoke",
                "nhom_hang": "Cac mon sup",
                "gia_ban": 25000,
                "gia_von": 0,
                "ton_kho": 0,
                "dvt": "Bat",
                "quan_ly_ton_kho": 0,
            }
        ],
        ["ma_hang", "ten_hang_hoa", "nhom_hang", "gia_ban", "gia_von", "ton_kho", "dvt", "quan_ly_ton_kho"],
    )
    fnb_xlsx = temp / "fnb_smoke.xlsx"
    builder.write_workbook(builder.TEMPLATES["fnb"], builder.read_records(fnb_csv), fnb_xlsx, "SMKFB")
    count, warnings = validate_workbook(fnb_xlsx, "fnb", 1)
    print(f"fnb smoke: rows={count}, warnings={len(warnings)}")


def immune_positive(temp):
    source = temp / "immune_broken.csv"
    write_csv(
        source,
        [
            {
                "ma_hang": "ma loi 01",
                "ma_vach": "8930000000010",
                "ten_hang": "Noi com test",
                "loai_hang": "Hang hoa",
                "nhom_hang": "Dien may",
                "gia_ban": "650.000d",
                "gia_von": "500,000",
                "ton_kho": "10",
                "dvt": "Cai",
                "su_dung_imei": "khong",
            },
            {
                "ma_hang": "ma loi 01",
                "ma_vach": "8930000000010",
                "ten_hang": "Quat test",
                "loai_hang": "Combo",
                "nhom_hang": "Dien may",
                "gia_ban": "890,000d",
                "gia_von": "700000",
                "ton_kho": "5",
                "dvt": "Cai",
                "su_dung_imei": "maybe",
            },
        ],
        ["ma_hang", "ma_vach", "ten_hang", "loai_hang", "nhom_hang", "gia_ban", "gia_von", "ton_kho", "dvt", "su_dung_imei"],
    )
    output = temp / "immune_broken.xlsx"
    rc, stdout, stderr = run_immune_build(
        argparse.Namespace(
            input=source,
            output=output,
            mode="retail",
            template=None,
            auto_code_prefix="IMM",
            min_rows=2,
            out_dir=None,
            report=temp / "immune_broken.report.json",
        )
    )
    if rc != 0:
        print(stdout)
        print(stderr, file=sys.stderr)
    assert_ok(rc == 0, "immune positive repair should pass")
    validate_workbook(output, "retail", 2)
    print("immune positive: repaired and validated")


def immune_negative(temp):
    source = temp / "immune_missing_name.csv"
    write_csv(source, [{"ma_hang": "MISSNAME001", "ten_hang": "", "gia_ban": 100000}], ["ma_hang", "ten_hang", "gia_ban"])
    output = temp / "immune_missing_name.xlsx"
    rc, stdout, stderr = run_immune_build(
        argparse.Namespace(
            input=source,
            output=output,
            mode="retail",
            template=None,
            auto_code_prefix="IMM",
            min_rows=1,
            out_dir=None,
            report=temp / "immune_missing_name.report.json",
        )
    )
    if rc == 0:
        print(stdout)
        print(stderr, file=sys.stderr)
    assert_ok(rc != 0, "immune negative test should block missing product names")
    print("immune negative: blocked missing product name")


def stress_5000(temp):
    for mode in ("retail", "fnb"):
        source = temp / f"{mode}_5000.csv"
        if mode == "retail":
            fieldnames = ["ma_hang", "ma_vach", "ten_hang", "nhom_hang", "gia_ban", "gia_von", "ton_kho", "dvt", "su_dung_imei"]
            rows = [
                {
                    "ma_hang": f"TR{i:05d}",
                    "ma_vach": f"893{i:010d}",
                    "ten_hang": f"Retail product {i:05d}",
                    "nhom_hang": "Retail test",
                    "gia_ban": 100000 + i,
                    "gia_von": 80000,
                    "ton_kho": 1,
                    "dvt": "Cai",
                    "su_dung_imei": 0,
                }
                for i in range(1, 5001)
            ]
        else:
            fieldnames = ["ma_hang", "ten_hang_hoa", "nhom_hang", "gia_ban", "gia_von", "ton_kho", "dvt", "quan_ly_ton_kho"]
            rows = [
                {
                    "ma_hang": f"TF{i:05d}",
                    "ten_hang_hoa": f"FNB product {i:05d}",
                    "nhom_hang": "FNB test",
                    "gia_ban": 25000 + i,
                    "gia_von": 0,
                    "ton_kho": 0,
                    "dvt": "Dia",
                    "quan_ly_ton_kho": 0,
                }
                for i in range(1, 5001)
            ]
        write_csv(source, rows, fieldnames)
        output = temp / f"{mode}_5000.xlsx"
        rc, stdout, stderr = run_immune_build(
            argparse.Namespace(
                input=source,
                output=output,
                mode=mode,
                template=None,
                auto_code_prefix=f"T{mode.upper()}",
                min_rows=5000,
                out_dir=None,
                report=temp / f"{mode}_5000.report.json",
            )
        )
        if rc != 0:
            print(stdout)
            print(stderr, file=sys.stderr)
        assert_ok(rc == 0, f"{mode} stress build should pass")
        count, warnings = validate_workbook(output, mode, 5000)
        print(f"{mode} stress: rows={count}, warnings={len(warnings)}")


def run_quick_validate():
    quick = Path(r"C:\Users\LNV\.codex\skills\.system\skill-creator\scripts\quick_validate.py")
    if quick.exists():
        result = subprocess.run([sys.executable, str(quick), str(SKILL_DIR)], text=True, capture_output=True)
        if result.stdout.strip():
            print(result.stdout.strip())
        if result.stderr.strip():
            print(result.stderr.strip(), file=sys.stderr)
        assert_ok(result.returncode == 0, "skill quick_validate failed")


def main():
    parser = argparse.ArgumentParser(description="Run KiotViet import skill self-tests.")
    parser.add_argument("--stress", action="store_true", help="Also run 5,000-row F&B and retail stress tests.")
    args = parser.parse_args()

    run_quick_validate()
    with tempfile.TemporaryDirectory(prefix="kiotviet_skill_selftest_") as temp_dir:
        temp = Path(temp_dir)
        smoke_builds(temp)
        immune_positive(temp)
        immune_negative(temp)
        if args.stress:
            stress_5000(temp)
    print("self-test passed")


if __name__ == "__main__":
    raise SystemExit(main())
