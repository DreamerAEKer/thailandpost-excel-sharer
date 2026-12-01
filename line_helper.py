"""Windows clipboard file copy, LINE Desktop focuser/launcher, and Explorer helpers."""

from __future__ import annotations

import os
import subprocess
from pathlib import Path
from typing import Tuple


def _escape_ps_single_quoted(value: str) -> str:
    """Escape single quotes for PowerShell single-quoted string literals."""
    return value.replace("'", "''")


def copy_file_to_clipboard(file_path: Path) -> Tuple[bool, str]:
    """Copy a file object to the Windows clipboard so Ctrl+V attaches it in LINE."""
    resolved = file_path.resolve()
    if not resolved.exists():
        return False, f"ไม่พบไฟล์: {resolved}"

    escaped = _escape_ps_single_quoted(str(resolved))
    ps_script = f"Set-Clipboard -Path '{escaped}'"
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if result.returncode != 0:
            err = (result.stderr or result.stdout or "").strip()
            return False, f"คัดลอกไฟล์ลงคลิปบอร์ดไม่สำเร็จ: {err}"
        return True, "คัดลอกไฟล์ลงคลิปบอร์ดแล้ว"
    except Exception as exc:
        return False, f"เกิดข้อผิดพลาดขณะคัดลอกไฟล์: {exc}"


def focus_or_open_line() -> Tuple[bool, str]:
    """Bring LINE Desktop window to foreground, or launch it if not running."""
    local_app_data = os.environ.get("LOCALAPPDATA", "")
    launcher_candidates = [
        Path(local_app_data) / "LINE" / "bin" / "LineLauncher.exe",
        Path(local_app_data) / "LINE" / "bin" / "current" / "LINE.exe",
        Path(os.environ.get("ProgramFiles(x86)", "")) / "LINE" / "LINE.exe",
        Path(os.environ.get("ProgramFiles", "")) / "LINE" / "LINE.exe",
    ]
    existing_launcher = next((p for p in launcher_candidates if str(p) and p.exists()), None)
    launcher_ps = _escape_ps_single_quoted(str(existing_launcher)) if existing_launcher else ""

    ps_script = f"""
$procs = Get-Process -Name 'LINE' -ErrorAction SilentlyContinue | Where-Object {{ $_.MainWindowHandle -ne 0 }}
if ($procs) {{
    Add-Type @"
    using System;
    using System.Runtime.InteropServices;
    public class Win32Focus {{
        [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    }}
"@
    $hwnd = $procs[0].MainWindowHandle
    if ([Win32Focus]::IsIconic($hwnd)) {{
        [Win32Focus]::ShowWindowAsync($hwnd, 9) | Out-Null
    }} else {{
        [Win32Focus]::ShowWindowAsync($hwnd, 5) | Out-Null
    }}
    [Win32Focus]::SetForegroundWindow($hwnd) | Out-Null
    Write-Output "FOCUSED"
}} else {{
    $launcher = '{launcher_ps}'
    if ($launcher -and (Test-Path $launcher)) {{
        Start-Process -FilePath $launcher
        Write-Output "LAUNCHED"
    }} else {{
        Write-Output "NOT_FOUND"
    }}
}}
"""
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        out = (result.stdout or "").strip()
        if "FOCUSED" in out:
            return True, "เปิดหน้าต่าง LINE แล้ว"
        if "LAUNCHED" in out:
            return True, "กำลังเปิดโปรแกรม LINE..."
        return False, "ไม่พบโปรแกรม LINE บนเครื่อง กรุณาเปิด LINE ด้วยตนเองแล้วกด Ctrl+V"
    except Exception as exc:
        return False, f"ไม่สามารถเรียกหน้าต่าง LINE ได้: {exc}"


def open_file_in_explorer(file_path: Path) -> None:
    """Open Windows Explorer and select the specified file (or its parent folder)."""
    resolved = file_path.resolve()
    if resolved.exists():
        subprocess.Popen(["explorer", f"/select,{resolved}"])
    elif resolved.parent.exists():
        subprocess.Popen(["explorer", str(resolved.parent)])
