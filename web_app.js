/* Standalone client-side Thailand Post Excel renamer, status checker, and LINE share helper */

const STORAGE_KEYS = {
  tag: "thp_sharer_tag",
  template: "thp_sharer_template",
  recipient: "thp_sharer_recipient",
};

const THAI_SHORT_MONTHS = {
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
};

const THAI_MONTH_MAP = {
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
};

const TEMPLATE_PATTERNS = {
  intl: "THP_{office}_{tag}_{dd}.{mm}.{yyyy}",
  office: "ที่ทำการ_{office}_{tag}_{dd}.{mm}.{yyyy}",
  thai_line: "{tag} รับฝาก ลว. {dd} {th_month} {th_yy} ({office})",
  full: "{office}_{tag}_{receipt}_{dd}.{mm}.{yyyy}",
};

const TRACKING_RE = /\b[A-Z]{2}\d{9}[A-Z]{2}\b/;
const THAI_DATE_RE =
  /(\d{1,2})\s+(ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม)\s+(\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/;
const NUMERIC_DMY_RE =
  /(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/;
const ISO_YMD_RE =
  /(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/;

let uploadedFile = null;
let uploadedBytes = null;
let latestAnalysis = null;

const el = {
  receiptInput: document.getElementById("receiptInput"),
  tagInput: document.getElementById("tagInput"),
  templateSelect: document.getElementById("templateSelect"),
  customNameInput: document.getElementById("customNameInput"),
  filenamePreview: document.getElementById("filenamePreview"),
  btnCopyReceipt: document.getElementById("btnCopyReceipt"),
  dropZone: document.getElementById("dropZone"),
  fileInput: document.getElementById("fileInput"),
  selectedFileInfo: document.getElementById("selectedFileInfo"),
  remarkPanel: document.getElementById("remarkPanel"),
  remarkText: document.getElementById("remarkText"),
  btnCopyNote: document.getElementById("btnCopyNote"),
  recipientInput: document.getElementById("recipientInput"),
  btnDownload: document.getElementById("btnDownload"),
  btnShare: document.getElementById("btnShare"),
  btnLineNote: document.getElementById("btnLineNote"),
  statusLine: document.getElementById("statusLine"),
};

function extractOfficeCode(receiptNo) {
  const digits = (receiptNo || "").replace(/\D/g, "");
  return digits.length >= 5 ? digits.slice(0, 5) : "";
}

function sanitizeFilename(name) {
  return (name || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^[.\s]+|[.\s]+$/g, "");
}

function collapseEmptyTokens(stem) {
  return stem
    .replace(/\(\s*\)/g, "")
    .replace(/_{2,}/g, "_")
    .replace(/\s{2,}/g, " ")
    .replace(/^[ _-]+|[ _-]+$/g, "");
}

function getFileExtension() {
  if (!uploadedFile || !uploadedFile.name) return ".xlsx";
  const idx = uploadedFile.name.lastIndexOf(".");
  if (idx === -1) return ".xlsx";
  const ext = uploadedFile.name.slice(idx).toLowerCase();
  return [".xlsx", ".xls", ".xlsm", ".csv"].includes(ext) ? ext : ".xlsx";
}

function formatTargetFilename() {
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, "0");
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const yyyy = String(now.getFullYear());
  const thMonth = THAI_SHORT_MONTHS[now.getMonth() + 1];
  const thYy = String((now.getFullYear() + 543) % 100).padStart(2, "0");

  const ext = getFileExtension();
  const receiptClean = sanitizeFilename(el.receiptInput.value);
  const office = extractOfficeCode(el.receiptInput.value);
  const tagClean = sanitizeFilename(el.tagInput.value);
  const templateKey = el.templateSelect.value;

  if (templateKey === "custom") {
    let base = sanitizeFilename(el.customNameInput.value);
    if (!base) {
      base = receiptClean || `THP_${dd}.${mm}.${yyyy}`;
    }
    const lower = base.toLowerCase();
    if (lower.endsWith(".xlsx") || lower.endsWith(".xls") || lower.endsWith(".csv")) {
      return base;
    }
    return `${base}${ext}`;
  }

  const pattern = TEMPLATE_PATTERNS[templateKey] || TEMPLATE_PATTERNS.intl;
  const rendered = pattern
    .replace("{office}", office)
    .replace("{tag}", tagClean)
    .replace("{receipt}", receiptClean)
    .replace("{dd}", dd)
    .replace("{mm}", mm)
    .replace("{yyyy}", yyyy)
    .replace("{th_month}", thMonth)
    .replace("{th_yy}", thYy);

  const cleaned = collapseEmptyTokens(sanitizeFilename(rendered)) || `THP_${dd}.${mm}.${yyyy}`;
  return `${cleaned}${ext}`;
}

function normalizeYear(year) {
  let y = year;
  if (y < 100) {
    y = y >= 40 ? 2500 + y : 2000 + y;
  }
  if (y > 2400) {
    y -= 543;
  }
  return y;
}

function parseDateValue(val) {
  if (val === null || val === undefined || val === "") return null;

  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    const y = normalizeYear(val.getFullYear());
    return new Date(y, val.getMonth(), val.getDate(), val.getHours(), val.getMinutes(), val.getSeconds());
  }

  // Excel serial number fallback
  if (typeof val === "number" && val > 20000 && val < 90000 && window.XLSX?.SSF) {
    const parsed = window.XLSX.SSF.parse_date_code(val);
    if (parsed) {
      return new Date(
        normalizeYear(parsed.y),
        parsed.m - 1,
        parsed.d,
        parsed.H || 0,
        parsed.M || 0,
        parsed.S || 0
      );
    }
  }

  const text = String(val).trim();
  if (!text) return null;

  let m = THAI_DATE_RE.exec(text);
  if (m) {
    const day = parseInt(m[1], 10);
    const month = THAI_MONTH_MAP[m[2]];
    const year = normalizeYear(parseInt(m[3], 10));
    const hh = m[4] ? parseInt(m[4], 10) : 0;
    const min = m[5] ? parseInt(m[5], 10) : 0;
    const sec = m[6] ? parseInt(m[6], 10) : 0;
    return new Date(year, month - 1, day, hh, min, sec);
  }

  m = ISO_YMD_RE.exec(text);
  if (m) {
    const year = normalizeYear(parseInt(m[1], 10));
    const month = parseInt(m[2], 10);
    const day = parseInt(m[3], 10);
    const hh = m[4] ? parseInt(m[4], 10) : 0;
    const min = m[5] ? parseInt(m[5], 10) : 0;
    const sec = m[6] ? parseInt(m[6], 10) : 0;
    return new Date(year, month - 1, day, hh, min, sec);
  }

  m = NUMERIC_DMY_RE.exec(text);
  if (m) {
    const day = parseInt(m[1], 10);
    const month = parseInt(m[2], 10);
    const year = normalizeYear(parseInt(m[3], 10));
    const hh = m[4] ? parseInt(m[4], 10) : 0;
    const min = m[5] ? parseInt(m[5], 10) : 0;
    const sec = m[6] ? parseInt(m[6], 10) : 0;
    return new Date(year, month - 1, day, hh, min, sec);
  }

  return null;
}

function parseTimeOnly(val) {
  if (!val) return null;
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return { h: val.getHours(), m: val.getMinutes(), s: val.getSeconds() };
  }
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(String(val).trim());
  if (!m) return null;
  return { h: parseInt(m[1], 10), m: parseInt(m[2], 10), s: parseInt(m[3] || "0", 10) };
}

function detectColumns(rows) {
  const trackingKw = ["เลขที่", "รหัสสิ่งของ", "หมายเลขสิ่งของ", "รหัสพัสดุ", "barcode", "tracking", "item"];
  const statusKw = ["สถานะ", "รายละเอียด", "คำอธิบาย", "เหตุการณ์", "status", "description", "detail"];
  const dateKw = ["วันที่", "วัน", "date", "timestamp"];
  const timeKw = ["เวลา", "time"];

  const maxScan = Math.min(rows.length, 20);
  for (let r = 0; r < maxScan; r++) {
    const row = rows[r] || [];
    let tCol = null;
    let sCol = null;
    let dCol = null;
    let tmCol = null;

    for (let c = 0; c < row.length; c++) {
      const txt = String(row[c] ?? "").trim().toLowerCase();
      if (!txt) continue;
      if (tCol === null && trackingKw.some((k) => txt.includes(k))) tCol = c;
      if (sCol === null && statusKw.some((k) => txt.includes(k))) sCol = c;
      if (dCol === null && dateKw.some((k) => txt.includes(k))) dCol = c;
      else if (tmCol === null && timeKw.some((k) => txt.includes(k))) tmCol = c;
    }

    if (sCol !== null || tCol !== null) {
      return { startRow: r + 1, tCol, sCol, dCol, tmCol };
    }
  }
  return { startRow: 0, tCol: null, sCol: null, dCol: null, tmCol: null };
}

function sameLocalDate(a, b) {
  return (
    a.getFullYear() === b.getFullYear() &&
    a.getMonth() === b.getMonth() &&
    a.getDate() === b.getDate()
  );
}

function analyzeRows(rows, filename) {
  if (!rows || rows.length === 0) {
    return {
      hasIssue: false,
      totalItems: 0,
      summaryText: "ℹ️ ไม่พบข้อมูลในไฟล์",
      copyableNote: "",
    };
  }

  const { startRow, tCol, sCol, dCol, tmCol } = detectColumns(rows);
  const grouped = new Map();
  const allTrackings = new Set();

  for (let r = startRow; r < rows.length; r++) {
    const row = rows[r] || [];
    let tracking = "";
    if (tCol !== null && row[tCol] != null) {
      tracking = String(row[tCol]).trim();
    }
    if (!tracking) {
      for (const cell of row) {
        if (cell == null) continue;
        const m = TRACKING_RE.exec(String(cell).toUpperCase());
        if (m) {
          tracking = m[0];
          break;
        }
      }
    }
    if (tracking) allTrackings.add(tracking);

    let statusText = "";
    if (sCol !== null && row[sCol] != null) {
      statusText = String(row[sCol]).trim();
    }
    if (!statusText.includes("รับฝาก") && !statusText.includes("ใส่ของลงถุง")) {
      for (const cell of row) {
        if (cell == null) continue;
        const txt = String(cell).trim();
        if (txt.includes("รับฝาก") || txt.includes("ใส่ของลงถุง")) {
          statusText = txt;
          break;
        }
      }
    }

    const isDeposit = statusText.includes("รับฝาก");
    const isBagging = statusText.includes("ใส่ของลงถุง");
    if (!isDeposit && !isBagging) continue;

    let dt = null;
    if (dCol !== null) {
      dt = parseDateValue(row[dCol]);
      if (dt && tmCol !== null) {
        const tm = parseTimeOnly(row[tmCol]);
        if (tm && dt.getHours() === 0 && dt.getMinutes() === 0 && dt.getSeconds() === 0) {
          dt.setHours(tm.h, tm.m, tm.s, 0);
        }
      }
    }
    if (!dt) {
      for (const cell of row) {
        dt = parseDateValue(cell);
        if (dt) break;
      }
    }

    const key = tracking || "ไม่ระบุเลขสิ่งของ";
    if (!grouped.has(key)) grouped.set(key, []);
    grouped.get(key).push({ rowIdx: r, dt, statusText, isDeposit, isBagging });
  }

  const totalItems = allTrackings.size > 0 ? allTrackings.size : grouped.size;
  const issues = [];

  for (const [tracking, events] of grouped.entries()) {
    events.sort((a, b) => {
      if (a.dt && b.dt) return a.dt.getTime() - b.dt.getTime() || a.rowIdx - b.rowIdx;
      if (a.dt && !b.dt) return -1;
      if (!a.dt && b.dt) return 1;
      return a.rowIdx - b.rowIdx;
    });

    const deposits = events.filter((e) => e.isDeposit);
    const baggings = events.filter((e) => e.isBagging);
    const reasons = [];

    if (deposits.length > 0 && baggings.length > 0) {
      const firstDep = deposits[0];
      const firstBag = baggings[0];
      const bagBeforeDep =
        firstDep.dt && firstBag.dt
          ? firstBag.dt.getTime() < firstDep.dt.getTime()
          : firstBag.rowIdx < firstDep.rowIdx;
      if (bagBeforeDep) {
        reasons.push("มีสถานะ 'ใส่ของลงถุง' ก่อน 'รับฝาก'");
      }
    }

    let missingSameDay = false;
    for (const dep of deposits) {
      if (dep.dt) {
        const hasSameDayBag = baggings.some(
          (b) => b.dt && sameLocalDate(b.dt, dep.dt) && b.dt.getTime() >= dep.dt.getTime()
        );
        if (!hasSameDayBag) {
          missingSameDay = true;
          break;
        }
      } else {
        const hasBagAfter = baggings.some((b) => b.rowIdx > dep.rowIdx);
        if (!hasBagAfter) {
          missingSameDay = true;
          break;
        }
      }
    }

    if (missingSameDay) {
      reasons.push("รับฝากในวันนั้นแล้วไม่มี 'ใส่ของลงถุง'");
    }

    if (reasons.length > 0) {
      issues.push(`${tracking}: ${reasons.join(" และ ")}`);
    }
  }

  if (issues.length > 0) {
    const shown = issues.slice(0, 10);
    const extra = issues.length - shown.length;
    const summaryLines = [
      `⚠️ หมายเหตุ: ไฟล์นี้มีเหตุดังกล่าว (${issues.length} รายการ):`,
      ...shown.map((item) => `• ${item}`),
    ];
    if (extra > 0) summaryLines.push(`... และอีก ${extra} รายการ`);

    const copyLines = [
      `หมายเหตุ: ไฟล์ ${filename} พบสถานะรับฝาก/ใส่ของลงถุงผิดปกติ (${issues.length} รายการ)`,
      ...shown.map((item) => `- ${item}`),
    ];
    if (extra > 0) copyLines.push(`... และอีก ${extra} รายการ`);

    return {
      hasIssue: true,
      totalItems,
      summaryText: summaryLines.join("\n"),
      copyableNote: copyLines.join("\n"),
    };
  }

  if (totalItems > 0) {
    return {
      hasIssue: false,
      totalItems,
      summaryText: `✅ ตรวจสอบสถานะแล้ว (${totalItems} รายการ): พบรับฝากและใส่ของลงถุงตามลำดับปกติ`,
      copyableNote: "",
    };
  }

  return {
    hasIssue: false,
    totalItems: 0,
    summaryText: "ℹ️ ไม่พบข้อมูลรายการสถานะในไฟล์นี้",
    copyableNote: "",
  };
}

function renderAnalysis(result) {
  latestAnalysis = result;
  el.remarkText.textContent = result.summaryText;
  el.remarkPanel.classList.remove("remark-neutral", "remark-ok", "remark-warn");

  if (result.hasIssue) {
    el.remarkPanel.classList.add("remark-warn");
  } else if (result.totalItems > 0) {
    el.remarkPanel.classList.add("remark-ok");
  } else {
    el.remarkPanel.classList.add("remark-neutral");
  }
  el.btnCopyNote.disabled = !result.copyableNote;
}

async function handleSelectedFile(file) {
  if (!file) return;
  if (!window.XLSX) {
    el.statusLine.textContent = "⚠️ กำลังโหลดตัวอ่าน Excel กรุณารอสักครู่แล้วลองใหม่อีกครั้ง";
    return;
  }

  try {
    const buffer = await file.arrayBuffer();
    uploadedFile = file;
    uploadedBytes = buffer;

    const targetName = formatTargetFilename();
    el.selectedFileInfo.textContent = `ไฟล์ที่เลือก: ${file.name} (${Math.max(1, Math.round(file.size / 1024))} KB)`;
    el.filenamePreview.textContent = targetName;
    el.btnDownload.disabled = false;
    el.btnShare.disabled = false;

    const workbook = window.XLSX.read(buffer, { type: "array", cellDates: true });
    const firstSheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[firstSheetName];
    const rows = window.XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
    const result = analyzeRows(rows, targetName);
    renderAnalysis(result);

    el.statusLine.textContent = `✅ พร้อมดาวน์โหลดเป็น "${targetName}"`;
  } catch (err) {
    renderAnalysis({
      hasIssue: false,
      totalItems: 0,
      summaryText: `ไม่สามารถอ่านไฟล์เพื่อตรวจสอบสถานะได้: ${err.message || err}`,
      copyableNote: "",
    });
  }
}

function updatePreviewAndSave() {
  const key = el.templateSelect.value;
  el.customNameInput.disabled = key !== "custom";
  el.filenamePreview.textContent = formatTargetFilename();

  localStorage.setItem(STORAGE_KEYS.tag, el.tagInput.value);
  localStorage.setItem(STORAGE_KEYS.template, key);
  localStorage.setItem(STORAGE_KEYS.recipient, el.recipientInput.value);
}

function downloadRenamedFile() {
  if (!uploadedBytes || !uploadedFile) return;
  const targetName = formatTargetFilename();
  const blob = new Blob([uploadedBytes], {
    type: uploadedFile.type || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = targetName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  const recipient = el.recipientInput.value.trim() || "ผู้รับที่ตั้งไว้";
  el.statusLine.textContent = `⬇️ ดาวน์โหลดไฟล์ "${targetName}" แล้ว — นำไปวางส่งในแชทของ "${recipient}" ใน LINE ได้เลยครับ`;
}

async function shareRenamedFile() {
  if (!uploadedBytes || !uploadedFile) return;
  const targetName = formatTargetFilename();
  const fileObj = new File([uploadedBytes], targetName, {
    type: uploadedFile.type || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });

  if (navigator.canShare && navigator.canShare({ files: [fileObj] })) {
    try {
      await navigator.share({
        files: [fileObj],
        title: targetName,
        text: latestAnalysis?.copyableNote || `ส่งไฟล์ ${targetName}`,
      });
      el.statusLine.textContent = `📤 เปิดหน้าต่างแชร์ไฟล์ "${targetName}" แล้ว`;
      return;
    } catch (err) {
      if (err && err.name === "AbortError") return;
    }
  }

  downloadRenamedFile();
  el.statusLine.textContent =
    "⚠️ เบราว์เซอร์นี้ไม่รองรับการแชร์ไฟล์ตรง จึงดาวน์โหลดไฟล์ชื่อใหม่ให้แล้ว (ลากวางเข้า LINE ได้ทันที)";
}

function openLineWithNote() {
  const targetName = formatTargetFilename();
  const recipient = el.recipientInput.value.trim();
  const lines = [`ไฟล์: ${targetName}`];
  if (recipient) lines.push(`ถึง: ${recipient}`);
  if (latestAnalysis?.copyableNote) {
    lines.push("", latestAnalysis.copyableNote);
  }
  const url = `https://line.me/R/msg/text/?${encodeURIComponent(lines.join("\n"))}`;
  window.open(url, "_blank", "noopener,noreferrer");
}

function initApp() {
  const savedTag = localStorage.getItem(STORAGE_KEYS.tag);
  const savedTemplate = localStorage.getItem(STORAGE_KEYS.template);
  const savedRecipient = localStorage.getItem(STORAGE_KEYS.recipient);

  el.tagInput.value = savedTag !== null ? savedTag : "TLT";
  el.templateSelect.value =
    savedTemplate && (savedTemplate === "custom" || TEMPLATE_PATTERNS[savedTemplate])
      ? savedTemplate
      : "intl";
  el.recipientInput.value = savedRecipient !== null ? savedRecipient : "วิยะดา 🌹 ผช.ปณ.กลาง";

  updatePreviewAndSave();

  [el.receiptInput, el.tagInput, el.templateSelect, el.customNameInput, el.recipientInput].forEach(
    (node) => {
      node.addEventListener("input", updatePreviewAndSave);
      node.addEventListener("change", updatePreviewAndSave);
    }
  );

  el.btnCopyReceipt.addEventListener("click", async () => {
    const val = el.receiptInput.value.trim();
    if (!val) return;
    await navigator.clipboard.writeText(val);
    el.statusLine.textContent = `📋 คัดลอกเลขที่ "${val}" แล้ว`;
  });

  el.btnCopyNote.addEventListener("click", async () => {
    if (!latestAnalysis?.copyableNote) return;
    await navigator.clipboard.writeText(latestAnalysis.copyableNote);
    el.statusLine.textContent = "📋 คัดลอกข้อความหมายเหตุลงคลิปบอร์ดแล้ว";
  });

  el.dropZone.addEventListener("click", () => el.fileInput.click());
  el.dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      el.fileInput.click();
    }
  });

  el.fileInput.addEventListener("change", (e) => {
    const file = e.target.files?.[0];
    if (file) handleSelectedFile(file);
  });

  el.dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    el.dropZone.classList.add("drag-over");
  });
  el.dropZone.addEventListener("dragleave", () => {
    el.dropZone.classList.remove("drag-over");
  });
  el.dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    el.dropZone.classList.remove("drag-over");
    const file = e.dataTransfer?.files?.[0];
    if (file) handleSelectedFile(file);
  });

  el.btnDownload.addEventListener("click", downloadRenamedFile);
  el.btnShare.addEventListener("click", shareRenamedFile);
  el.btnLineNote.addEventListener("click", openLineWithNote);
}

document.addEventListener("DOMContentLoaded", initApp);
