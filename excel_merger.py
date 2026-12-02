"""Merge Registered and EMS Thailand Post Excel/CSV exports into one workbook."""

from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import List, Tuple

import openpyxl
from openpyxl.styles import Font

REG_CODE_RE = re.compile(r"\bR[A-Z]\d{9}TH\b")
EMS_CODE_RE = re.compile(r"\bE[A-Z]\d{9}TH\b")
SUPPORTED_DOWNLOAD_EXTS = {".xlsx", ".xlsm", ".csv"}


def _read_sheet_rows(file_path: Path) -> List[List[object]]:
    """Read rows from an .xlsx/.xlsm or .csv export file."""
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        for encoding in ("utf-8-sig", "cp874", "tis-620", "utf-8"):
            try:
                with file_path.open("r", encoding=encoding, newline="") as f:
                    return [list(row) for row in csv.reader(f)]
            except UnicodeDecodeError:
                continue
        raise ValueError(f"ไม่สามารถอ่านไฟล์ CSV ได้: {file_path.name}")

    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        rows: List[List[object]] = []
        for sheet in wb.worksheets:
            for row in sheet.iter_rows(values_only=True):
                if any(cell is not None and str(cell).strip() != "" for cell in row):
                    rows.append(list(row))
            if rows:
                break
        return rows
    finally:
        wb.close()


def merge_excel_files(reg_path: Path, ems_path: Path, output_path: Path) -> Path:
    """Merge Registered (top) + 2 blank rows + EMS (bottom) into one .xlsx file."""
    reg_rows = _read_sheet_rows(reg_path)
    ems_rows = _read_sheet_rows(ems_path)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "รวมรายการ"

    header_font = Font(bold=True)

    ws.append(["=== ลงทะเบียน ==="])
    ws.cell(row=ws.max_row, column=1).font = header_font
    for row in reg_rows:
        ws.append(list(row))

    # Spacer: 2 blank rows between Registered and EMS sections
    ws.append([])
    ws.append([])

    ws.append(["=== EMS ==="])
    ws.cell(row=ws.max_row, column=1).font = header_font
    for row in ems_rows:
        ws.append(list(row))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    final_path = output_path.with_suffix(".xlsx")
    wb.save(final_path)
    wb.close()
    return final_path


def classify_service_type(file_path: Path) -> str:
    """Classify an Excel/CSV export as 'reg', 'ems', or 'unknown' by tracking codes."""
    try:
        rows = _read_sheet_rows(file_path)
    except Exception:
        return "unknown"

    reg_count = 0
    ems_count = 0
    for row in rows:
        for cell in row:
            if cell is None:
                continue
            text = str(cell).upper()
            reg_count += len(REG_CODE_RE.findall(text))
            ems_count += len(EMS_CODE_RE.findall(text))

    if reg_count > ems_count:
        return "reg"
    if ems_count > reg_count:
        return "ems"
    return "unknown"


def find_latest_downloads(downloads_dir: Path, count: int = 2) -> List[Path]:
    """Return up to `count` newest .xlsx/.xlsm/.csv files from downloads_dir."""
    if not downloads_dir.exists() or not downloads_dir.is_dir():
        return []

    candidates = [
        p
        for p in downloads_dir.iterdir()
        if p.is_file()
        and not p.name.startswith("~$")
        and p.suffix.lower() in SUPPORTED_DOWNLOAD_EXTS
    ]
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[:count]


def order_reg_and_ems(file_a: Path, file_b: Path) -> Tuple[Path, Path]:
    """Return (reg_file, ems_file) regardless of download order."""
    type_a = classify_service_type(file_a)
    type_b = classify_service_type(file_b)

    if type_a == "reg" and type_b != "reg":
        return file_a, file_b
    if type_b == "reg" and type_a != "reg":
        return file_b, file_a
    if type_a == "ems" and type_b != "ems":
        return file_b, file_a
    if type_b == "ems" and type_a != "ems":
        return file_a, file_b

    # Fallback: older file first (top), newer file second (bottom)
    if file_a.stat().st_mtime <= file_b.stat().st_mtime:
        return file_a, file_b
    return file_b, file_a
