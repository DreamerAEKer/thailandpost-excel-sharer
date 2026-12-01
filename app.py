"""Thai desktop GUI for fetching, renaming, and sharing Thailand Post Excel reports via LINE."""

from __future__ import annotations

import json
import shutil
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict

from excel_checker import AnalysisResult, analyze_excel
from line_helper import copy_file_to_clipboard, focus_or_open_line, open_file_in_explorer
from naming import PRESET_TEMPLATES, format_filename
from thailandpost_bot import download_receipt_excel, open_login_browser

APP_DIR = Path(__file__).resolve().parent
CONFIG_PATH = APP_DIR / "config.json"
PROFILE_DIR = APP_DIR / "browser_profile"
DEFAULT_OUTPUT_DIR = APP_DIR / "output"

DEFAULT_CONFIG: Dict[str, Any] = {
    "tag": "TLT",
    "template_key": "intl",
    "line_recipient": "วิยะดา 🌹 ผช.ปณ.กลาง",
    "output_dir": str(DEFAULT_OUTPUT_DIR),
}


def load_config() -> Dict[str, Any]:
    """Load persisted settings from config.json with safe defaults."""
    cfg = dict(DEFAULT_CONFIG)
    if CONFIG_PATH.exists():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                cfg.update({k: v for k, v in data.items() if v is not None})
        except Exception:
            pass
    Path(cfg["output_dir"]).mkdir(parents=True, exist_ok=True)
    return cfg


def save_config(cfg: Dict[str, Any]) -> None:
    """Save settings to config.json."""
    try:
        CONFIG_PATH.write_text(
            json.dumps(cfg, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


class ThailandPostSharerApp(tk.Tk):
    """Main Tkinter desktop application."""

    def __init__(self) -> None:
        super().__init__()
        self.title("ไปรษณีย์ไทย Excel — ตั้งชื่ออัตโนมัติ & ส่ง LINE")
        self.geometry("680x710")
        self.minsize(640, 650)
        self.configure(bg="#F5F7FA")

        self.cfg = load_config()
        self.is_busy = False
        self.last_saved_file: Path | None = None
        self.latest_copyable_note: str = ""

        # Tk Variables
        self.receipt_var = tk.StringVar(value="1050111521667")
        self.tag_var = tk.StringVar(value=str(self.cfg.get("tag", "TLT")))
        self.template_label_var = tk.StringVar()
        self.custom_name_var = tk.StringVar(value="")
        self.preview_var = tk.StringVar(value="")
        self.recipient_var = tk.StringVar(
            value=str(self.cfg.get("line_recipient", "วิยะดา 🌹 ผช.ปณ.กลาง"))
        )
        self.output_dir_var = tk.StringVar(
            value=str(self.cfg.get("output_dir", str(DEFAULT_OUTPUT_DIR)))
        )
        self.status_var = tk.StringVar(value="พร้อมใช้งาน — ใส่เลขที่ใบรับเงินแล้วกดเริ่มทำงานได้เลย")
        self.remark_var = tk.StringVar(
            value="ยังไม่มีการตรวจสอบไฟล์ (จะตรวจอัตโนมัติหลังดึงหรือเลือกไฟล์)"
        )

        self._label_to_key = {label: key for key, label, _ in PRESET_TEMPLATES}
        self._key_to_label = {key: label for key, label, _ in PRESET_TEMPLATES}

        initial_key = str(self.cfg.get("template_key", "intl"))
        self.template_label_var.set(
            self._key_to_label.get(initial_key, PRESET_TEMPLATES[0][1])
        )

        self._build_styles()
        self._build_ui()
        self._bind_events()
        self._update_preview()

    def _build_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass

        default_font = ("Segoe UI", 10)
        bold_font = ("Segoe UI", 10, "bold")
        self.option_add("*Font", default_font)

        style.configure("Card.TLabelframe", background="#FFFFFF", padding=12)
        style.configure(
            "Card.TLabelframe.Label",
            background="#FFFFFF",
            foreground="#1E293B",
            font=bold_font,
        )
        style.configure("TLabel", background="#FFFFFF", foreground="#334155")
        style.configure("Preview.TLabel", background="#EFF6FF", foreground="#1D4ED8", font=bold_font)
        style.configure("Primary.TButton", font=bold_font, padding=(12, 8))
        style.configure("Line.TButton", font=bold_font, padding=(12, 8))
        style.configure("Action.TButton", padding=(10, 6))

    def _build_ui(self) -> None:
        container = tk.Frame(self, bg="#F5F7FA", padx=16, pady=14)
        container.pack(fill=tk.BOTH, expand=True)

        # Header
        header = tk.Frame(container, bg="#D9232E", padx=14, pady=10)
        header.pack(fill=tk.X, pady=(0, 12))
        tk.Label(
            header,
            text="📦 ดึง Excel ไปรษณีย์ไทย • ตั้งชื่อมืออาชีพ • ส่ง LINE ทันที",
            bg="#D9232E",
            fg="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")

        # Section 1: Receipt & Filename Settings
        sec1 = ttk.LabelFrame(container, text="1. ข้อมูลใบรับเงินและการตั้งชื่อไฟล์", style="Card.TLabelframe")
        sec1.pack(fill=tk.X, pady=(0, 10))
        sec1.columnconfigure(1, weight=1)

        ttk.Label(sec1, text="เลขที่ใบรับเงิน:").grid(row=0, column=0, sticky="w", padx=(0, 10), pady=4)
        self.receipt_entry = ttk.Entry(sec1, textvariable=self.receipt_var)
        self.receipt_entry.grid(row=0, column=1, sticky="ew", pady=4)

        ttk.Label(sec1, text="หัวข้อ / ชื่อลูกค้า:").grid(row=1, column=0, sticky="w", padx=(0, 10), pady=4)
        self.tag_entry = ttk.Entry(sec1, textvariable=self.tag_var)
        self.tag_entry.grid(row=1, column=1, sticky="ew", pady=4)

        ttk.Label(sec1, text="รูปแบบชื่อไฟล์:").grid(row=2, column=0, sticky="w", padx=(0, 10), pady=4)
        self.template_combo = ttk.Combobox(
            sec1,
            textvariable=self.template_label_var,
            values=[label for _, label, _ in PRESET_TEMPLATES],
            state="readonly",
        )
        self.template_combo.grid(row=2, column=1, sticky="ew", pady=4)

        ttk.Label(sec1, text="ตั้งชื่อเอง (ถ้าเลือกข้อ 5):").grid(
            row=3, column=0, sticky="w", padx=(0, 10), pady=4
        )
        self.custom_entry = ttk.Entry(sec1, textvariable=self.custom_name_var)
        self.custom_entry.grid(row=3, column=1, sticky="ew", pady=4)

        ttk.Label(sec1, text="ตัวอย่างชื่อไฟล์:").grid(row=4, column=0, sticky="w", padx=(0, 10), pady=(6, 2))
        preview_box = tk.Frame(sec1, bg="#EFF6FF", highlightbackground="#BFDBFE", highlightthickness=1, padx=8, pady=5)
        preview_box.grid(row=4, column=1, sticky="ew", pady=(6, 2))
        ttk.Label(preview_box, textvariable=self.preview_var, style="Preview.TLabel").pack(anchor="w")

        # Section 2: LINE Recipient & Output Folder
        sec2 = ttk.LabelFrame(container, text="2. ตั้งค่าผู้รับ LINE และโฟลเดอร์เก็บไฟล์", style="Card.TLabelframe")
        sec2.pack(fill=tk.X, pady=(0, 10))
        sec2.columnconfigure(1, weight=1)

        ttk.Label(sec2, text="ชื่อผู้รับใน LINE:").grid(row=0, column=0, sticky="w", padx=(0, 10), pady=4)
        self.recipient_entry = ttk.Entry(sec2, textvariable=self.recipient_var)
        self.recipient_entry.grid(row=0, column=1, columnspan=2, sticky="ew", pady=4)

        ttk.Label(sec2, text="โฟลเดอร์บันทึกไฟล์:").grid(row=1, column=0, sticky="w", padx=(0, 10), pady=4)
        self.output_entry = ttk.Entry(sec2, textvariable=self.output_dir_var)
        self.output_entry.grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(
            sec2, text="เลือกโฟลเดอร์...", command=self._choose_output_dir, style="Action.TButton"
        ).grid(row=1, column=2, padx=(8, 0), pady=4)

        # Section 3: Action Buttons
        sec3 = ttk.LabelFrame(container, text="3. ขั้นตอนการทำงาน", style="Card.TLabelframe")
        sec3.pack(fill=tk.X, pady=(0, 10))
        sec3.columnconfigure(0, weight=1)
        sec3.columnconfigure(1, weight=1)

        self.btn_login = ttk.Button(
            sec3,
            text="1. ล็อกอินไปรษณีย์ไทย (ครั้งแรก)",
            command=self._on_login,
            style="Action.TButton",
        )
        self.btn_login.grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=4)

        self.btn_manual = ttk.Button(
            sec3,
            text="หรือเลือกไฟล์ Excel ที่มีอยู่แล้ว",
            command=self._on_pick_existing_excel,
            style="Action.TButton",
        )
        self.btn_manual.grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=4)

        self.btn_fetch = ttk.Button(
            sec3,
            text="2. ดึง Excel & ตั้งชื่อใหม่ (อัตโนมัติ)",
            command=self._on_fetch_excel,
            style="Primary.TButton",
        )
        self.btn_fetch.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 4))

        self.btn_line = ttk.Button(
            sec3,
            text="3. เปิด LINE เพื่อส่งไฟล์ (คัดลอกไฟล์ลงคลิปบอร์ดแล้ว)",
            command=self._on_open_line,
            style="Line.TButton",
        )
        self.btn_line.grid(row=2, column=0, sticky="ew", padx=(0, 6), pady=(4, 2))

        self.btn_folder = ttk.Button(
            sec3,
            text="เปิดโฟลเดอร์เก็บไฟล์",
            command=self._on_open_folder,
            style="Action.TButton",
        )
        self.btn_folder.grid(row=2, column=1, sticky="ew", padx=(6, 0), pady=(4, 2))

        # Section 4: Excel Status Remark Panel
        self.remark_card = ttk.LabelFrame(
            container,
            text="หมายเหตุตรวจสอบสถานะในไฟล์ (รับฝาก / ใส่ของลงถุง)",
            style="Card.TLabelframe",
        )
        self.remark_card.pack(fill=tk.X, pady=(0, 10))
        self.remark_card.columnconfigure(0, weight=1)

        self.remark_box = tk.Frame(
            self.remark_card,
            bg="#F1F5F9",
            highlightbackground="#CBD5E1",
            highlightthickness=1,
            padx=10,
            pady=8,
        )
        self.remark_box.grid(row=0, column=0, sticky="ew")
        self.remark_box.columnconfigure(0, weight=1)

        self.remark_label = tk.Label(
            self.remark_box,
            textvariable=self.remark_var,
            bg="#F1F5F9",
            fg="#334155",
            wraplength=500,
            justify="left",
            anchor="w",
        )
        self.remark_label.grid(row=0, column=0, sticky="w")

        self.btn_copy_note = ttk.Button(
            self.remark_card,
            text="คัดลอกหมายเหตุ",
            command=self._on_copy_remark,
            style="Action.TButton",
            state="disabled",
        )
        self.btn_copy_note.grid(row=0, column=1, padx=(10, 0), sticky="ne")

        # Status Area
        status_frame = tk.Frame(container, bg="#E2E8F0", padx=10, pady=8)
        status_frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(
            status_frame,
            text="สถานะ:",
            bg="#E2E8F0",
            fg="#0F172A",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            status_frame,
            textvariable=self.status_var,
            bg="#E2E8F0",
            fg="#1E293B",
            wraplength=610,
            justify="left",
            anchor="nw",
        ).pack(fill=tk.BOTH, expand=True, pady=(2, 0))

    def _bind_events(self) -> None:
        for var in (
            self.receipt_var,
            self.tag_var,
            self.template_label_var,
            self.custom_name_var,
        ):
            var.trace_add("write", lambda *_: self._on_inputs_changed())

        self.recipient_var.trace_add("write", lambda *_: self._persist_settings())
        self.output_dir_var.trace_add("write", lambda *_: self._persist_settings())

    def _current_template_key(self) -> str:
        return self._label_to_key.get(self.template_label_var.get(), "intl")

    def _on_inputs_changed(self) -> None:
        self._update_preview()
        self._persist_settings()

    def _update_preview(self) -> None:
        key = self._current_template_key()
        self.custom_entry.configure(state="normal" if key == "custom" else "disabled")
        filename = format_filename(
            template_key=key,
            receipt_no=self.receipt_var.get(),
            tag=self.tag_var.get(),
            custom_name=self.custom_name_var.get(),
        )
        self.preview_var.set(filename)

    def _persist_settings(self) -> None:
        self.cfg["tag"] = self.tag_var.get().strip()
        self.cfg["template_key"] = self._current_template_key()
        self.cfg["line_recipient"] = self.recipient_var.get().strip()
        self.cfg["output_dir"] = self.output_dir_var.get().strip() or str(DEFAULT_OUTPUT_DIR)
        save_config(self.cfg)

    def _set_busy(self, busy: bool) -> None:
        self.is_busy = busy
        state = "disabled" if busy else "normal"
        for btn in (self.btn_login, self.btn_fetch, self.btn_manual):
            btn.configure(state=state)

    def _set_status(self, message: str) -> None:
        self.after(0, lambda: self.status_var.set(message))

    def _apply_analysis_result(self, result: AnalysisResult) -> None:
        self.remark_var.set(result.summary_text)
        self.latest_copyable_note = result.copyable_note
        if result.has_issue:
            bg, border, fg = "#FEF2F2", "#FCA5A5", "#B91C1C"
        elif result.total_items > 0:
            bg, border, fg = "#F0FDF4", "#86EFAC", "#15803D"
        else:
            bg, border, fg = "#F1F5F9", "#CBD5E1", "#334155"

        self.remark_box.configure(bg=bg, highlightbackground=border)
        self.remark_label.configure(bg=bg, fg=fg)
        self.btn_copy_note.configure(state="normal" if result.copyable_note else "disabled")

    def _inspect_and_update_remark(self, file_path: Path) -> None:
        result = analyze_excel(file_path)
        self.after(0, lambda: self._apply_analysis_result(result))

    def _on_copy_remark(self) -> None:
        if not self.latest_copyable_note:
            return
        self.clipboard_clear()
        self.clipboard_append(self.latest_copyable_note)
        self.update()
        self._set_status("📋 คัดลอกข้อความหมายเหตุลงคลิปบอร์ดแล้ว (หากต้องการวางไฟล์ Excel ให้กดปุ่ม '3. เปิด LINE เพื่อส่งไฟล์' อีกครั้ง)")

    def _choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(
            title="เลือกโฟลเดอร์สำหรับเก็บไฟล์ Excel",
            initialdir=self.output_dir_var.get() or str(DEFAULT_OUTPUT_DIR),
        )
        if chosen:
            self.output_dir_var.set(chosen)
            Path(chosen).mkdir(parents=True, exist_ok=True)
            self._persist_settings()

    def _on_login(self) -> None:
        if self.is_busy:
            return
        self._set_busy(True)

        def worker() -> None:
            try:
                open_login_browser(PROFILE_DIR, status_cb=self._set_status)
            except Exception as exc:
                self._set_status(f"เกิดข้อผิดพลาดขณะเปิดหน้าล็อกอิน: {exc}")
                self.after(0, lambda: messagebox.showerror("ข้อผิดพลาด", str(exc)))
            finally:
                self.after(0, lambda: self._set_busy(False))

        threading.Thread(target=worker, daemon=True).start()

    def _on_fetch_excel(self) -> None:
        if self.is_busy:
            return
        receipt_no = self.receipt_var.get().strip()
        if not receipt_no:
            messagebox.showwarning("แจ้งเตือน", "กรุณากรอกเลขที่ใบรับเงินก่อนครับ")
            return

        output_dir = Path(self.output_dir_var.get().strip() or DEFAULT_OUTPUT_DIR)
        output_dir.mkdir(parents=True, exist_ok=True)
        filename = format_filename(
            template_key=self._current_template_key(),
            receipt_no=receipt_no,
            tag=self.tag_var.get(),
            custom_name=self.custom_name_var.get(),
        )
        target_path = output_dir / filename

        self._set_busy(True)

        def worker() -> None:
            try:
                saved = download_receipt_excel(
                    profile_dir=PROFILE_DIR,
                    receipt_no=receipt_no,
                    target_path=target_path,
                    status_cb=self._set_status,
                )
                self.last_saved_file = saved
                self._inspect_and_update_remark(saved)
                ok, clip_msg = copy_file_to_clipboard(saved)
                recipient = self.recipient_var.get().strip() or "ผู้รับที่ตั้งไว้"
                if ok:
                    self._set_status(
                        f"✅ สำเร็จ! บันทึกไฟล์ '{saved.name}' และคัดลอกลงคลิปบอร์ดแล้ว\n"
                        f"กดปุ่ม '3. เปิด LINE เพื่อส่งไฟล์' แล้วกด Ctrl+V ในแชทของ \"{recipient}\""
                    )
                else:
                    self._set_status(f"✅ บันทึกไฟล์ '{saved.name}' แล้ว ({clip_msg})")
            except Exception as exc:
                self._set_status(f"❌ ไม่สำเร็จ: {exc}")
                self.after(0, lambda: messagebox.showerror("ดึงไฟล์ไม่สำเร็จ", str(exc)))
            finally:
                self.after(0, lambda: self._set_busy(False))

        threading.Thread(target=worker, daemon=True).start()

    def _on_pick_existing_excel(self) -> None:
        if self.is_busy:
            return
        picked = filedialog.askopenfilename(
            title="เลือกไฟล์ Excel ที่ดาวน์โหลดไว้แล้ว",
            filetypes=[("Excel files", "*.xlsx *.xls *.csv"), ("All files", "*.*")],
        )
        if not picked:
            return

        src = Path(picked)
        ext = src.suffix or ".xlsx"
        output_dir = Path(self.output_dir_var.get().strip() or DEFAULT_OUTPUT_DIR)
        output_dir.mkdir(parents=True, exist_ok=True)
        filename = format_filename(
            template_key=self._current_template_key(),
            receipt_no=self.receipt_var.get(),
            tag=self.tag_var.get(),
            custom_name=self.custom_name_var.get(),
            ext=ext,
        )
        dest = output_dir / filename

        try:
            if src.resolve() != dest.resolve():
                shutil.copy2(src, dest)
            self.last_saved_file = dest
            self._inspect_and_update_remark(dest)
            ok, clip_msg = copy_file_to_clipboard(dest)
            recipient = self.recipient_var.get().strip() or "ผู้รับที่ตั้งไว้"
            if ok:
                self._set_status(
                    f"✅ ตั้งชื่อไฟล์ใหม่เป็น '{dest.name}' และคัดลอกลงคลิปบอร์ดแล้ว\n"
                    f"กดปุ่ม '3. เปิด LINE เพื่อส่งไฟล์' แล้วกด Ctrl+V ในแชทของ \"{recipient}\""
                )
            else:
                self._set_status(f"✅ บันทึกไฟล์ '{dest.name}' แล้ว ({clip_msg})")
        except Exception as exc:
            messagebox.showerror("ข้อผิดพลาด", f"ไม่สามารถคัดลอกหรือเปลี่ยนชื่อไฟล์ได้:\n{exc}")

    def _on_open_line(self) -> None:
        recipient = self.recipient_var.get().strip() or "ผู้รับที่ตั้งไว้"
        if self.last_saved_file and self.last_saved_file.exists():
            ok_clip, clip_msg = copy_file_to_clipboard(self.last_saved_file)
            ok_line, line_msg = focus_or_open_line()
            if ok_clip and ok_line:
                self._set_status(
                    f"📋 คัดลอกไฟล์ '{self.last_saved_file.name}' และเปิด LINE แล้ว!\n"
                    f"👉 ไปที่แชทของ \"{recipient}\" แล้วกด Ctrl+V เพื่อส่งไฟล์ได้เลย"
                )
            else:
                self._set_status(f"{clip_msg} | {line_msg}\n👉 แชทเป้าหมาย: \"{recipient}\"")
        else:
            ok_line, line_msg = focus_or_open_line()
            self._set_status(
                f"{line_msg} (ยังไม่มีไฟล์ล่าสุด — กรุณาดึงหรือเลือกไฟล์ก่อน) | แชทเป้าหมาย: \"{recipient}\""
            )

    def _on_open_folder(self) -> None:
        if self.last_saved_file and self.last_saved_file.exists():
            open_file_in_explorer(self.last_saved_file)
        else:
            output_dir = Path(self.output_dir_var.get().strip() or DEFAULT_OUTPUT_DIR)
            output_dir.mkdir(parents=True, exist_ok=True)
            open_file_in_explorer(output_dir)


if __name__ == "__main__":
    app = ThailandPostSharerApp()
    app.mainloop()
