"""Inspect Thailand Post Excel/CSV exports for รับฝาก / ใส่ของลงถุง status anomalies."""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from datetime import date, datetime, time as dt_time
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl

TRACKING_RE = re.compile(r"\b[A-Z]{2}\d{9}[A-Z]{2}\b")

THAI_MONTHS: Dict[str, int] = {
    "ม.ค.": 1,
    "ก.พ.": 2,
    "มี.ค.": 3,
    "เม.ย.": 4,
    "พ.ค.": 5,
    "มิ.ย.": 6,
    "ก.ค.": 7,
    "ส.ค.": 8,
    "ก.ย.": 9,
    "ต.ค.": 10,
    "พ.ย.": 11,
    "ธ.ค.": 12,
    "มกราคม": 1,
    "กุมภาพันธ์": 2,
    "มีนาคม": 3,
    "เมษายน": 4,
    "พฤษภาคม": 5,
    "มิถุนายน": 6,
    "กรกฎาคม": 7,
    "สิงหาคม": 8,
    "กันยายน": 9,
    "ตุลาคม": 10,
    "พฤศจิกายน": 11,
    "ธันวาคม": 12,
}

THAI_DATE_RE = re.compile(
    r"(\d{1,2})\s+("
    + "|".join(re.escape(k) for k in THAI_MONTHS.keys())
    + r")\s+(\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?"
)
NUMERIC_DMY_RE = re.compile(
    r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?"
)
ISO_YMD_RE = re.compile(
    r"(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?"
)


@dataclass
class StatusEvent:
    row_idx: int
    dt: Optional[datetime]
    status_text: str
    is_deposit: bool
    is_bagging: bool


@dataclass
class AnalysisResult:
    has_issue: bool
    total_items: int
    issues: List[str]
    summary_text: str
    copyable_note: str


def _normalize_year(year: int) -> int:
    if year < 100:
        # Assume 2-digit Buddhist Era year (e.g. 69 -> 2569 -> 2026) when >= 50
        year = (2500 + year) if year >= 40 else (2000 + year)
    if year > 2400:
        year -= 543
    return year


def parse_datetime_value(value: object) -> Optional[datetime]:
    """Parse Excel datetime/date or Thai/numeric/ISO timestamp strings."""
    if value is None:
        return None
    if isinstance(value, datetime):
        year = _normalize_year(value.year)
        if year != value.year:
            return value.replace(year=year)
        return value
    if isinstance(value, date):
        year = _normalize_year(value.year)
        return datetime(year, value.month, value.day)

    text = str(value).strip()
    if not text:
        return None

    # 1. Thai short/full month format (e.g. "01 ธ.ค. 2569 13:30 น.")
    m = THAI_DATE_RE.search(text)
    if m:
        day = int(m.group(1))
        month = THAI_MONTHS[m.group(2)]
        year = _normalize_year(int(m.group(3)))
        hour = int(m.group(4)) if m.group(4) else 0
        minute = int(m.group(5)) if m.group(5) else 0
        second = int(m.group(6)) if m.group(6) else 0
        try:
            return datetime(year, month, day, hour, minute, second)
        except ValueError:
            return None

    # 2. ISO format YYYY-MM-DD[ HH:MM[:SS]]
    m = ISO_YMD_RE.search(text)
    if m:
        year = _normalize_year(int(m.group(1)))
        month = int(m.group(2))
        day = int(m.group(3))
        hour = int(m.group(4)) if m.group(4) else 0
        minute = int(m.group(5)) if m.group(5) else 0
        second = int(m.group(6)) if m.group(6) else 0
        try:
            return datetime(year, month, day, hour, minute, second)
        except ValueError:
            return None

    # 3. DD/MM/YYYY[ HH:MM[:SS]]
    m = NUMERIC_DMY_RE.search(text)
    if m:
        day = int(m.group(1))
        month = int(m.group(2))
        year = _normalize_year(int(m.group(3)))
        hour = int(m.group(4)) if m.group(4) else 0
        minute = int(m.group(5)) if m.group(5) else 0
        second = int(m.group(6)) if m.group(6) else 0
        try:
            return datetime(year, month, day, hour, minute, second)
        except ValueError:
            return None

    return None


def _parse_time_only(value: object) -> Optional[dt_time]:
    if value is None:
        return None
    if isinstance(value, dt_time):
        return value
    if isinstance(value, datetime):
        return value.time()
    text = str(value).strip()
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?", text)
    if not m:
        return None
    try:
        return dt_time(int(m.group(1)), int(m.group(2)), int(m.group(3) or 0))
    except ValueError:
        return None


def _read_rows(file_path: Path) -> List[List[object]]:
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        for encoding in ("utf-8-sig", "cp874", "tis-620", "utf-8"):
            try:
                with file_path.open("r", encoding=encoding, newline="") as f:
                    return [list(row) for row in csv.reader(f)]
            except UnicodeDecodeError:
                continue
        raise ValueError("ไม่สามารถอ่านไฟล์ CSV ด้วยรหัสภาษาที่รองรับได้")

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


def _detect_columns(rows: List[List[object]]) -> Tuple[int, Optional[int], Optional[int], Optional[int], Optional[int]]:
    """Return (data_start_row, tracking_col, status_col, date_col, time_col)."""
    tracking_kw = ("เลขที่", "เลขพัสดุ", "รหัสสิ่งของ", "หมายเลขสิ่งของ", "รหัสพัสดุ", "barcode", "tracking", "item")
    status_kw = ("สถานะ", "รายละเอียด", "คำอธิบาย", "เหตุการณ์", "status", "description", "detail")
    date_kw = ("วันที่", "วัน", "date", "timestamp")
    time_kw = ("เวลา", "time")

    for r_idx, row in enumerate(rows[:20]):
        t_col = s_col = d_col = tm_col = None
        for c_idx, cell in enumerate(row):
            txt = str(cell or "").strip().lower()
            if not txt:
                continue
            if t_col is None and any(k in txt for k in tracking_kw):
                t_col = c_idx
            if s_col is None and any(k in txt for k in status_kw):
                s_col = c_idx
            if d_col is None and any(k in txt for k in date_kw):
                d_col = c_idx
            elif tm_col is None and any(k in txt for k in time_kw):
                tm_col = c_idx
        if s_col is not None or t_col is not None:
            return r_idx + 1, t_col, s_col, d_col, tm_col

    return 0, None, None, None, None


def _extract_row_info(
    row: List[object],
    t_col: Optional[int],
    s_col: Optional[int],
    d_col: Optional[int],
    tm_col: Optional[int],
) -> Tuple[str, str, Optional[datetime]]:
    tracking = ""
    if t_col is not None and t_col < len(row) and row[t_col] is not None:
        tracking = str(row[t_col]).strip()
    if not tracking:
        for cell in row:
            if cell is None:
                continue
            m = TRACKING_RE.search(str(cell).upper())
            if m:
                tracking = m.group(0)
                break

    status_text = ""
    if s_col is not None and s_col < len(row) and row[s_col] is not None:
        status_text = str(row[s_col]).strip()
    if (
        "รับฝาก" not in status_text
        and "ใส่ของลงถุง" not in status_text
        and "สิ่งของส่งออกจาก" not in status_text
    ):
        for cell in row:
            if cell is None:
                continue
            txt = str(cell).strip()
            if "รับฝาก" in txt or "ใส่ของลงถุง" in txt or "สิ่งของส่งออกจาก" in txt:
                status_text = txt
                break

    dt: Optional[datetime] = None
    if d_col is not None and d_col < len(row):
        dt = parse_datetime_value(row[d_col])
        if dt is not None and tm_col is not None and tm_col < len(row):
            t_only = _parse_time_only(row[tm_col])
            if t_only is not None and dt.hour == 0 and dt.minute == 0 and dt.second == 0:
                dt = dt.replace(hour=t_only.hour, minute=t_only.minute, second=t_only.second)
    if dt is None:
        for cell in row:
            dt = parse_datetime_value(cell)
            if dt is not None:
                break

    return tracking, status_text, dt


def analyze_excel(file_path: Path) -> AnalysisResult:
    """Analyze an exported Excel/CSV file for deposit/bagging anomalies."""
    if not file_path.exists():
        return AnalysisResult(
            has_issue=False,
            total_items=0,
            issues=[],
            summary_text="ไม่พบไฟล์สำหรับตรวจสอบ",
            copyable_note="",
        )

    if file_path.suffix.lower() not in {".xlsx", ".xlsm", ".csv"}:
        return AnalysisResult(
            has_issue=False,
            total_items=0,
            issues=[],
            summary_text=f"ไม่รองรับการตรวจสอบไฟล์นามสกุล {file_path.suffix} อัตโนมัติ (รองรับ .xlsx และ .csv)",
            copyable_note="",
        )

    try:
        rows = _read_rows(file_path)
    except Exception as exc:
        return AnalysisResult(
            has_issue=False,
            total_items=0,
            issues=[],
            summary_text=f"ไม่สามารถอ่านไฟล์เพื่อตรวจสอบสถานะได้: {exc}",
            copyable_note="",
        )

    if not rows:
        return AnalysisResult(
            has_issue=False,
            total_items=0,
            issues=[],
            summary_text="ℹ️ ไม่พบข้อมูลในไฟล์",
            copyable_note="",
        )

    start_row, t_col, s_col, d_col, tm_col = _detect_columns(rows)
    grouped: Dict[str, List[StatusEvent]] = {}
    all_trackings: set[str] = set()

    for r_idx, row in enumerate(rows[start_row:], start=start_row):
        tracking, status_text, dt = _extract_row_info(row, t_col, s_col, d_col, tm_col)
        if tracking:
            all_trackings.add(tracking)

        is_deposit = "รับฝาก" in status_text
        is_bagging = "ใส่ของลงถุง" in status_text or "สิ่งของส่งออกจาก" in status_text
        if not (is_deposit or is_bagging):
            continue

        key = tracking or "ไม่ระบุเลขสิ่งของ"
        grouped.setdefault(key, []).append(
            StatusEvent(
                row_idx=r_idx,
                dt=dt,
                status_text=status_text,
                is_deposit=is_deposit,
                is_bagging=is_bagging,
            )
        )

    total_items = len(all_trackings) if all_trackings else len(grouped)
    issues: List[str] = []

    for tracking, events in grouped.items():
        # Sort chronologically ascending when timestamps are available
        events_sorted = sorted(
            events,
            key=lambda e: (e.dt is None, e.dt or datetime.max, e.row_idx),
        )
        deposits = [e for e in events_sorted if e.is_deposit]
        baggings = [e for e in events_sorted if e.is_bagging]

        reasons: List[str] = []

        # Condition 1: ใส่ของลงถุง before รับฝาก
        if deposits and baggings:
            first_dep = deposits[0]
            first_bag = baggings[0]
            bag_before_dep = False
            if first_dep.dt is not None and first_bag.dt is not None:
                bag_before_dep = first_bag.dt < first_dep.dt
            else:
                bag_before_dep = first_bag.row_idx < first_dep.row_idx
            if bag_before_dep:
                reasons.append("มีสถานะ 'ใส่ของลงถุง' ก่อน 'รับฝาก'")

        # Condition 2: รับฝาก on day D without ใส่ของลงถุง on day D (at or after รับฝาก)
        missing_same_day = False
        for dep in deposits:
            if dep.dt is not None:
                dep_date = dep.dt.date()
                has_bag_same_day = any(
                    b.dt is not None and b.dt.date() == dep_date and b.dt >= dep.dt
                    for b in baggings
                )
                if not has_bag_same_day:
                    missing_same_day = True
                    break
            else:
                has_bag_after = any(b.row_idx > dep.row_idx for b in baggings)
                if not has_bag_after:
                    missing_same_day = True
                    break

        if missing_same_day:
            reasons.append("รับฝากในวันนั้นแล้วไม่มี 'ใส่ของลงถุง'")

        if reasons:
            issues.append(f"{tracking}: {' และ '.join(reasons)}")

    if issues:
        shown = issues[:10]
        extra = len(issues) - len(shown)
        lines = [
            f"⚠️ หมายเหตุ: ไฟล์นี้มีเหตุดังกล่าว ({len(issues)} รายการ):",
            *[f"• {item}" for item in shown],
        ]
        if extra > 0:
            lines.append(f"... และอีก {extra} รายการ")
        summary_text = "\n".join(lines)
        copyable_note = "\n".join(
            [
                f"หมายเหตุ: ไฟล์ {file_path.name} พบสถานะรับฝาก/ใส่ของลงถุงผิดปกติ ({len(issues)} รายการ)",
                *[f"- {item}" for item in shown],
                *([f"... และอีก {extra} รายการ"] if extra > 0 else []),
            ]
        )
        return AnalysisResult(
            has_issue=True,
            total_items=total_items,
            issues=issues,
            summary_text=summary_text,
            copyable_note=copyable_note,
        )

    if total_items > 0:
        return AnalysisResult(
            has_issue=False,
            total_items=total_items,
            issues=[],
            summary_text=f"✅ ตรวจสอบสถานะแล้ว ({total_items} รายการ): พบรับฝากและใส่ของลงถุงตามลำดับปกติ",
            copyable_note="",
        )

    return AnalysisResult(
        has_issue=False,
        total_items=0,
        issues=[],
        summary_text="ℹ️ ไม่พบข้อมูลรายการสถานะในไฟล์นี้",
        copyable_note="",
    )
