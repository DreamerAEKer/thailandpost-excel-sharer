"""Playwright automation for fetching tracking Excel files from track.thailandpost.co.th."""

from __future__ import annotations

import time
from pathlib import Path
from typing import Callable, Dict

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

DASHBOARD_URL = "https://track.thailandpost.co.th/dashboard"


def _emit(status_cb: Callable[[str], None] | None, msg: str) -> None:
    if status_cb:
        status_cb(msg)


def _launch_browser_context(playwright, profile_dir: Path, viewport: dict):
    """Launch installed Google Chrome with persistent profile, falling back to Chromium."""
    try:
        return playwright.chromium.launch_persistent_context(
            user_data_dir=str(profile_dir),
            channel="chrome",
            headless=False,
            accept_downloads=True,
            viewport=viewport,
        )
    except Exception:
        return playwright.chromium.launch_persistent_context(
            user_data_dir=str(profile_dir),
            headless=False,
            accept_downloads=True,
            viewport=viewport,
        )


def open_login_browser(
    profile_dir: Path,
    status_cb: Callable[[str], None] | None = None,
) -> None:
    """Open Chrome/Chromium with persistent profile so the user can log in once."""
    profile_dir.mkdir(parents=True, exist_ok=True)
    _emit(status_cb, "กำลังเปิดเบราว์เซอร์สำหรับเข้าสู่ระบบไปรษณีย์ไทย...")

    with sync_playwright() as p:
        context = _launch_browser_context(p, profile_dir, {"width": 1280, "height": 800})
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(DASHBOARD_URL, wait_until="domcontentloaded", timeout=60000)
        _emit(
            status_cb,
            "กรุณาเข้าสู่ระบบในหน้าต่างเบราว์เซอร์ แล้วปิดเบราว์เซอร์เมื่อเสร็จสิ้น",
        )
        # Wait until user closes all pages / browser window
        while len(context.pages) > 0:
            try:
                context.pages[0].wait_for_timeout(500)
            except Exception:
                break
        try:
            context.close()
        except Exception:
            pass

    _emit(status_cb, "บันทึกข้อมูลการเข้าสู่ระบบเรียบร้อยแล้ว")


def _find_receipt_input(page):
    """Locate the receipt number input field on the 'ติดตามด้วยใบรับเงิน' view."""
    selectors = [
        "input[placeholder*='101214128375']",
        "input[placeholder*='เลข']",
        "input[placeholder*='ใบรับเงิน']",
        "input[placeholder*='รหัส']",
    ]
    for sel in selectors:
        loc = page.locator(sel).first
        try:
            if loc.count() > 0 and loc.is_visible():
                return loc
        except Exception:
            continue

    # Fallback: locate the first visible text input above/near the ค้นหา button
    inputs = page.locator("input[type='text'], input:not([type])")
    count = inputs.count()
    for idx in range(count):
        cand = inputs.nth(idx)
        try:
            if cand.is_visible() and cand.is_enabled():
                return cand
        except Exception:
            continue
    return None


def _open_receipt_tab(page, status_cb: Callable[[str], None] | None) -> None:
    """Navigate to dashboard and select the 'ติดตามด้วยใบรับเงิน' tab."""
    page.goto(DASHBOARD_URL, wait_until="domcontentloaded", timeout=60000)

    tab_locator = page.get_by_text("ติดตามด้วยใบรับเงิน", exact=False).first
    try:
        tab_locator.wait_for(state="visible", timeout=15000)
    except PlaywrightTimeoutError as exc:
        current_url = page.url.lower()
        if "login" in current_url or "signin" in current_url or "auth" in current_url:
            raise RuntimeError(
                "ยังไม่ได้เข้าสู่ระบบไปรษณีย์ไทย กรุณากดปุ่ม '1. ล็อกอินไปรษณีย์ไทย (ครั้งแรก)' ก่อน"
            ) from exc
        raise RuntimeError(
            "ไม่พบแท็บ 'ติดตามด้วยใบรับเงิน' (อาจต้องเข้าสู่ระบบก่อน หรือหน้าเว็บโหลดช้า)"
        ) from exc

    _emit(status_cb, "กำลังเลือกแท็บ 'ติดตามด้วยใบรับเงิน'...")
    tab_locator.click()
    time.sleep(0.6)


def _fetch_one_on_page(
    page,
    receipt_no: str,
    target_path: Path,
    status_cb: Callable[[str], None] | None,
    label_prefix: str = "",
) -> Path:
    """Search one receipt number on an already-open receipt tab and download Excel."""
    receipt_clean = receipt_no.strip()
    receipt_input = _find_receipt_input(page)
    if receipt_input is None:
        raise RuntimeError("ไม่พบช่องกรอกเลขที่ใบรับเงินบนหน้าเว็บ")

    prefix = f"[{label_prefix}] " if label_prefix else ""
    _emit(status_cb, f"{prefix}กำลังกรอกเลขที่ {receipt_clean} และค้นหา...")
    receipt_input.click()
    receipt_input.fill("")
    receipt_input.fill(receipt_clean)

    search_btn = page.get_by_role("button", name="ค้นหา").first
    if search_btn.count() == 0:
        search_btn = page.locator("button:has-text('ค้นหา')").first
    search_btn.click()

    # Allow previous search results to clear before checking for Excel button
    time.sleep(1.0)

    _emit(status_cb, f"{prefix}กำลังรอผลลัพธ์และปุ่มดาวน์โหลด Excel...")
    excel_btn = page.locator("button:has-text('Excel'), a:has-text('Excel'), span:has-text('Excel')").first
    try:
        excel_btn.wait_for(state="visible", timeout=25000)
    except PlaywrightTimeoutError as exc:
        raise RuntimeError(
            f"{prefix}ไม่พบปุ่ม Excel หลังค้นหาเลขที่ {receipt_clean} (กรุณาตรวจสอบเลขที่ใบรับเงิน หรือสถานะการเข้าสู่ระบบ)"
        ) from exc

    _emit(status_cb, f"{prefix}กำลังดาวน์โหลดไฟล์ Excel...")
    with page.expect_download(timeout=30000) as download_info:
        excel_btn.click()

    download = download_info.value
    suggested = download.suggested_filename or "export.xlsx"
    dl_ext = Path(suggested).suffix.lower()
    final_path = (
        target_path.with_suffix(dl_ext)
        if dl_ext in {".xlsx", ".xls", ".csv"}
        else target_path
    )
    download.save_as(str(final_path))
    _emit(status_cb, f"{prefix}ดาวน์โหลดสำเร็จ: {final_path.name}")
    return final_path


def download_receipt_excel(
    profile_dir: Path,
    receipt_no: str,
    target_path: Path,
    status_cb: Callable[[str], None] | None = None,
) -> Path:
    """Automate track.thailandpost.co.th to search a single receipt and save its Excel export."""
    receipt_clean = receipt_no.strip()
    if not receipt_clean:
        raise ValueError("กรุณากรอกเลขที่ใบรับเงิน")

    profile_dir.mkdir(parents=True, exist_ok=True)
    target_path.parent.mkdir(parents=True, exist_ok=True)

    _emit(status_cb, "กำลังเปิดหน้าติดตามสถานะไปรษณีย์ไทย...")

    with sync_playwright() as p:
        context = _launch_browser_context(p, profile_dir, {"width": 1280, "height": 840})
        try:
            page = context.pages[0] if context.pages else context.new_page()
            _open_receipt_tab(page, status_cb)
            return _fetch_one_on_page(page, receipt_clean, target_path, status_cb)
        finally:
            try:
                context.close()
            except Exception:
                pass


def download_multiple_receipts(
    profile_dir: Path,
    receipt_map: Dict[str, str],
    temp_dir: Path,
    status_cb: Callable[[str], None] | None = None,
) -> Dict[str, Path]:
    """Download multiple receipt Excel exports in one browser session."""
    cleaned = {k: v.strip() for k, v in receipt_map.items() if v and v.strip()}
    if not cleaned:
        raise ValueError("กรุณากรอกเลขที่ใบรับเงินอย่างน้อย 1 ชุด")

    profile_dir.mkdir(parents=True, exist_ok=True)
    temp_dir.mkdir(parents=True, exist_ok=True)

    _emit(status_cb, "กำลังเปิดหน้าติดตามสถานะไปรษณีย์ไทย...")
    results: Dict[str, Path] = {}

    with sync_playwright() as p:
        context = _launch_browser_context(p, profile_dir, {"width": 1280, "height": 840})
        try:
            page = context.pages[0] if context.pages else context.new_page()
            _open_receipt_tab(page, status_cb)

            label_names = {"reg": "ลงทะเบียน", "ems": "EMS"}
            for key, receipt_no in cleaned.items():
                temp_target = temp_dir / f"{key}.xlsx"
                results[key] = _fetch_one_on_page(
                    page,
                    receipt_no,
                    temp_target,
                    status_cb,
                    label_prefix=label_names.get(key, key),
                )
            return results
        finally:
            try:
                context.close()
            except Exception:
                pass
