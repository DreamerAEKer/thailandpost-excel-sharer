"""Playwright automation for fetching tracking Excel files from track.thailandpost.co.th."""

from __future__ import annotations

import time
from pathlib import Path
from typing import Callable

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

DASHBOARD_URL = "https://track.thailandpost.co.th/dashboard"


def _emit(status_cb: Callable[[str], None] | None, msg: str) -> None:
    if status_cb:
        status_cb(msg)


def open_login_browser(
    profile_dir: Path,
    status_cb: Callable[[str], None] | None = None,
) -> None:
    """Open Chromium with persistent profile so the user can log in once."""
    profile_dir.mkdir(parents=True, exist_ok=True)
    _emit(status_cb, "กำลังเปิดเบราว์เซอร์สำหรับเข้าสู่ระบบไปรษณีย์ไทย...")

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(profile_dir),
            headless=False,
            accept_downloads=True,
            viewport={"width": 1280, "height": 800},
        )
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


def download_receipt_excel(
    profile_dir: Path,
    receipt_no: str,
    target_path: Path,
    status_cb: Callable[[str], None] | None = None,
) -> Path:
    """Automate track.thailandpost.co.th to search a receipt and save its Excel export."""
    receipt_clean = receipt_no.strip()
    if not receipt_clean:
        raise ValueError("กรุณากรอกเลขที่ใบรับเงิน")

    profile_dir.mkdir(parents=True, exist_ok=True)
    target_path.parent.mkdir(parents=True, exist_ok=True)

    _emit(status_cb, "กำลังเปิดหน้าติดตามสถานะไปรษณีย์ไทย...")

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(profile_dir),
            headless=False,
            accept_downloads=True,
            viewport={"width": 1280, "height": 840},
        )
        try:
            page = context.pages[0] if context.pages else context.new_page()
            page.goto(DASHBOARD_URL, wait_until="domcontentloaded", timeout=60000)

            # Wait briefly for SPA hydration / potential redirect to login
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

            receipt_input = _find_receipt_input(page)
            if receipt_input is None:
                raise RuntimeError("ไม่พบช่องกรอกเลขที่ใบรับเงินบนหน้าเว็บ")

            _emit(status_cb, f"กำลังกรอกเลขที่ {receipt_clean} และค้นหา...")
            receipt_input.click()
            receipt_input.fill("")
            receipt_input.fill(receipt_clean)

            search_btn = page.get_by_role("button", name="ค้นหา").first
            if search_btn.count() == 0:
                search_btn = page.locator("button:has-text('ค้นหา')").first
            search_btn.click()

            _emit(status_cb, "กำลังรอผลลัพธ์และปุ่มดาวน์โหลด Excel...")
            excel_btn = page.locator("button:has-text('Excel'), a:has-text('Excel'), span:has-text('Excel')").first
            try:
                excel_btn.wait_for(state="visible", timeout=25000)
            except PlaywrightTimeoutError as exc:
                raise RuntimeError(
                    "ไม่พบปุ่ม Excel หลังค้นหา (กรุณาตรวจสอบเลขที่ใบรับเงิน หรือสถานะการเข้าสู่ระบบ)"
                ) from exc

            _emit(status_cb, "กำลังดาวน์โหลดไฟล์ Excel...")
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

            # Avoid overwriting without intent? Overwrite cleanly if same name
            download.save_as(str(final_path))
            _emit(status_cb, f"ดาวน์โหลดและตั้งชื่อไฟล์สำเร็จ: {final_path.name}")
            return final_path
        finally:
            try:
                context.close()
            except Exception:
                pass
