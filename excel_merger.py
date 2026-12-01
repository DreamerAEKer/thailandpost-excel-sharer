"""Merge Registered and EMS Thailand Post Excel/CSV exports into one workbook."""

from __future__ import annotations

import csv
from pathlib import Path
from typing import List

import openpyxl
from openpyxl.styles import Font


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
