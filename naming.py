"""Professional filename generator and Thai date formatting utilities."""

from __future__ import annotations

import re
from datetime import datetime
from typing import Dict, List, Tuple

THAI_SHORT_MONTHS: Dict[int, str] = {
    1: "ม.ค.",
    2: "ก.พ.",
    3: "มี.ค.",
    4: "เม.ย.",
    5: "พ.ค.",
    6: "มิ.ย.",
    7: "ก.ค.",
    8: "ส.ค.",
    9: "ก.ย.",
    10: "ต.ค.",
    11: "พ.ย.",
    12: "ธ.ค.",
}

# Order: (key, label, pattern)
PRESET_TEMPLATES: List[Tuple[str, str, str]] = [
    (
        "intl",
        "1. แบบสากล (THP_ที่ทำการ_หัวข้อ_วันที่)",
        "THP_{office}_{tag}_{dd}.{mm}.{yyyy}",
    ),
    (
        "office",
        "2. แบบที่ทำการ (ที่ทำการ_รหัส_หัวข้อ_วันที่)",
        "ที่ทำการ_{office}_{tag}_{dd}.{mm}.{yyyy}",
    ),
    (
        "thai_line",
        "3. แบบส่งไลน์ไปรษณีย์ (หัวข้อ รับฝาก ลว. วัน เดือน พ.ศ.)",
        "{tag} รับฝาก ลว. {dd} {th_month} {th_yy} ({office})",
    ),
    (
        "full",
        "4. แบบละเอียด (รวมเลขใบรับเงินเต็ม)",
        "{office}_{tag}_{receipt}_{dd}.{mm}.{yyyy}",
    ),
    (
        "custom",
        "5. กำหนดชื่อไฟล์เอง",
        "",
    ),
]

TEMPLATE_MAP: Dict[str, Tuple[str, str]] = {
    key: (label, pattern) for key, label, pattern in PRESET_TEMPLATES
}

ILLEGAL_FILENAME_CHARS_RE = re.compile(r'[\\/:*?"<>|]')


def extract_office_code(receipt_no: str) -> str:
    """Return the first 5 digits of the receipt number, or '' if shorter."""
    digits = "".join(ch for ch in receipt_no.strip() if ch.isdigit())
    return digits[:5] if len(digits) >= 5 else ""


def sanitize_filename(name: str) -> str:
    """Remove characters illegal in Windows filenames and tidy whitespace."""
    cleaned = ILLEGAL_FILENAME_CHARS_RE.sub("_", name)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    cleaned = cleaned.strip(". ")
    return cleaned


def _collapse_empty_tokens(stem: str) -> str:
    """Clean up empty separators if office/tag/receipt happen to be blank."""
    stem = re.sub(r"\(\s*\)", "", stem)
    stem = re.sub(r"_{2,}", "_", stem)
    stem = re.sub(r"\s{2,}", " ", stem)
    return stem.strip(" _-")


def format_filename(
    template_key: str,
    receipt_no: str,
    tag: str,
    custom_name: str = "",
    ext: str = ".xlsx",
    now: datetime | None = None,
) -> str:
    """Generate a clean, professional Windows filename with extension."""
    dt = now or datetime.now()
    ext = ext if ext.startswith(".") else f".{ext}"
    if not ext or ext == ".":
        ext = ".xlsx"

    receipt_clean = sanitize_filename(receipt_no)
    office = extract_office_code(receipt_no)
    tag_clean = sanitize_filename(tag)

    if template_key == "custom":
        base = sanitize_filename(custom_name)
        if not base:
            base = receipt_clean or f"THP_{dt.strftime('%d.%m.%Y')}"
        # Avoid doubling extension if user typed .xlsx / .xls
        lower_base = base.lower()
        if lower_base.endswith(".xlsx") or lower_base.endswith(".xls"):
            return base
        return f"{base}{ext}"

    _, pattern = TEMPLATE_MAP.get(template_key, TEMPLATE_MAP["intl"])
    th_month = THAI_SHORT_MONTHS[dt.month]
    th_yy = f"{(dt.year + 543) % 100:02d}"

    rendered = pattern.format(
        office=office,
        tag=tag_clean,
        receipt=receipt_clean,
        dd=f"{dt.day:02d}",
        mm=f"{dt.month:02d}",
        yyyy=f"{dt.year:04d}",
        th_month=th_month,
        th_yy=th_yy,
    )
    rendered = _collapse_empty_tokens(sanitize_filename(rendered))
    if not rendered:
        rendered = f"THP_{dt.strftime('%d.%m.%Y')}"
    return f"{rendered}{ext}"
