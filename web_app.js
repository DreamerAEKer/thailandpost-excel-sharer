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

let activeMode = "single"; // "single" | "merge"
let uploadedFile = null;
let uploadedBytes = null;
let regState = null; // { file, rows }
let emsState = null; // { file, rows }
let mergedBytes = null;
let latestAnalysis = null;

const el = {
  receiptInput: document.getElementById("receiptInput"),
  tagInput: document.getElementById("tagInput"),
  receiptDateInput: document.getElementById("receiptDateInput"),
  templateSelect: document.getElementById("templateSelect"),
  customNameInput: document.getElementById("customNameInput"),
  filenamePreview: document.getElementById("filenamePreview"),
  btnCopyReceipt: document.getElementById("btnCopyReceipt"),
  tagPills: document.querySelectorAll(".tag-pill"),
  tabSingleMode: document.getElementById("tabSingleMode"),
  tabMergeMode: document.getElementById("tabMergeMode"),
  singleModePanel: document.getElementById("singleModePanel"),
  mergeModePanel: document.getElementById("mergeModePanel"),
  dropZone: document.getElementById("dropZone"),
  fileInput: document.getElementById("fileInput"),
  selectedFileInfo: document.getElementById("selectedFileInfo"),
  dropZoneReg: document.getElementById("dropZoneReg"),
  fileInputReg: document.getElementById("fileInputReg"),
  selectedRegInfo: document.getElementById("selectedRegInfo"),
  dropZoneEms: document.getElementById("dropZoneEms"),
  fileInputEms: document.getElementById("fileInputEms"),
  selectedEmsInfo: document.getElementById("selectedEmsInfo"),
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
  if (activeMode === "merge") return ".xlsx";
  if (!uploadedFile || !uploadedFile.name) return ".xlsx";
  const idx = uploadedFile.name.lastIndexOf(".");
  if (idx === -1) return ".xlsx";
  const ext = uploadedFile.name.slice(idx).toLowerCase();
  return [".xlsx", ".xls", ".xlsm", ".csv"].includes(ext) ? ext : ".xlsx";
}

function getSelectedDate() {
  const raw = el.receiptDateInput?.value || "";
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(raw);
  if (m) {
    return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
  }
  return new Date();
}

function formatTargetFilename() {
  const now = getSelectedDate();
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
  const trackingKw = ["เลขที่", "เลขพัสดุ", "รหัสสิ่งของ", "หมายเลขสิ่งของ", "รหัสพัสดุ", "barcode", "tracking", "item"];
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
    if (
      !statusText.includes("รับฝาก") &&
      !statusText.includes("ใส่ของลงถุง") &&
      !statusText.includes("สิ่งของส่งออกจาก")
    ) {
      for (const cell of row) {
        if (cell == null) continue;
        const txt = String(cell).trim();
        if (
          txt.includes("รับฝาก") ||
          txt.includes("ใส่ของลงถุง") ||
          txt.includes("สิ่งของส่งออกจาก")
        ) {
          statusText = txt;
          break;
        }
      }
    }

    const isDeposit = statusText.includes("รับฝาก");
    const isBagging =
      statusText.includes("ใส่ของลงถุง") || statusText.includes("สิ่งของส่งออกจาก");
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
    return formatIssuesResult(issues, totalItems, filename);
  }

  if (totalItems > 0) {
    return {
      hasIssue: false,
      totalItems,
      issues: [],
      summaryText: `✅ ตรวจสอบสถานะแล้ว (${totalItems} รายการ): พบรับฝากและใส่ของลงถุงตามลำดับปกติ`,
      copyableNote: "",
    };
  }

  return {
    hasIssue: false,
    totalItems: 0,
    issues: [],
    summaryText: "ℹ️ ไม่พบข้อมูลรายการสถานะในไฟล์นี้",
    copyableNote: "",
  };
}

function formatIssuesResult(issues, totalItems, filename) {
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
    issues,
    summaryText: summaryLines.join("\n"),
    copyableNote: copyLines.join("\n"),
  };
}

function buildMergedWorkbookBytes(regRows, emsRows) {
  const aoa = [];
  if (regRows && regRows.length > 0) {
    aoa.push(["=== ลงทะเบียน ==="]);
    for (const row of regRows) {
      aoa.push(row);
    }
  }
  if (regRows && regRows.length > 0 && emsRows && emsRows.length > 0) {
    aoa.push([]);
    aoa.push([]);
  }
  if (emsRows && emsRows.length > 0) {
    aoa.push(["=== EMS ==="]);
    for (const row of emsRows) {
      aoa.push(row);
    }
  }
  const wb = window.XLSX.utils.book_new();
  const ws = window.XLSX.utils.aoa_to_sheet(aoa);
  window.XLSX.utils.book_append_sheet(wb, ws, "รวมรายการ");
  const out = window.XLSX.write(wb, { bookType: "xlsx", type: "array" });
  return new Uint8Array(out);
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

async function readWorkbookRows(file) {
  const buffer = await file.arrayBuffer();
  const workbook = window.XLSX.read(buffer, { type: "array", cellDates: true });
  const firstSheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[firstSheetName];
  const rows = window.XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
  return { buffer, rows };
}

function updateActionButtonsState() {
  const ready =
    activeMode === "single"
      ? Boolean(uploadedBytes && uploadedFile)
      : Boolean(mergedBytes && (regState || emsState));
  el.btnDownload.disabled = !ready;
  el.btnShare.disabled = !ready;
}

async function handleSelectedFile(file) {
  if (!file) return;
  if (!window.XLSX) {
    el.statusLine.textContent = "⚠️ กำลังโหลดตัวอ่าน Excel กรุณารอสักครู่แล้วลองใหม่อีกครั้ง";
    return;
  }

  try {
    const { buffer, rows } = await readWorkbookRows(file);
    uploadedFile = file;
    uploadedBytes = buffer;

    const targetName = formatTargetFilename();
    el.selectedFileInfo.textContent = `ไฟล์ที่เลือก: ${file.name} (${Math.max(1, Math.round(file.size / 1024))} KB)`;
    el.dropZone.classList.add("has-file");
    el.filenamePreview.textContent = targetName;
    updateActionButtonsState();

    const result = analyzeRows(rows, targetName);
    renderAnalysis(result);

    el.statusLine.textContent = `✅ พร้อมดาวน์โหลดเป็น "${targetName}"`;
  } catch (err) {
    renderAnalysis({
      hasIssue: false,
      totalItems: 0,
      issues: [],
      summaryText: `ไม่สามารถอ่านไฟล์เพื่อตรวจสอบสถานะได้: ${err.message || err}`,
      copyableNote: "",
    });
  }
}

async function handleMergeFile(slot, file) {
  if (!file) return;
  if (!window.XLSX) {
    el.statusLine.textContent = "⚠️ กำลังโหลดตัวอ่าน Excel กรุณารอสักครู่แล้วลองใหม่อีกครั้ง";
    return;
  }

  try {
    const { rows } = await readWorkbookRows(file);
    const infoText = `${file.name} (${rows.length} แถว)`;
    if (slot === "reg") {
      regState = { file, rows };
      el.selectedRegInfo.textContent = `✅ ${infoText}`;
      el.dropZoneReg.classList.add("has-file");
    } else {
      emsState = { file, rows };
      el.selectedEmsInfo.textContent = `✅ ${infoText}`;
      el.dropZoneEms.classList.add("has-file");
    }
    refreshMergeState();
  } catch (err) {
    renderAnalysis({
      hasIssue: false,
      totalItems: 0,
      issues: [],
      summaryText: `ไม่สามารถอ่านไฟล์ได้: ${err.message || err}`,
      copyableNote: "",
    });
  }
}

function refreshMergeState() {
  const targetName = formatTargetFilename();
  el.filenamePreview.textContent = targetName;

  if (!regState && !emsState) {
    mergedBytes = null;
    updateActionButtonsState();
    renderAnalysis({
      hasIssue: false,
      totalItems: 0,
      issues: [],
      summaryText: "ยังไม่มีการตรวจสอบไฟล์ (กรุณาเลือกไฟล์ลงทะเบียนและ/หรือไฟล์ EMS)",
      copyableNote: "",
    });
    return;
  }

  mergedBytes = buildMergedWorkbookBytes(regState?.rows || null, emsState?.rows || null);
  updateActionButtonsState();

  const resReg = regState ? analyzeRows(regState.rows, targetName) : null;
  const resEms = emsState ? analyzeRows(emsState.rows, targetName) : null;

  const combinedIssues = [
    ...(resReg?.issues || []).map((x) => `[ลงทะเบียน] ${x}`),
    ...(resEms?.issues || []).map((x) => `[EMS] ${x}`),
  ];
  const totalItems = (resReg?.totalItems || 0) + (resEms?.totalItems || 0);

  if (combinedIssues.length > 0) {
    renderAnalysis(formatIssuesResult(combinedIssues, totalItems, targetName));
  } else if (totalItems > 0) {
    renderAnalysis({
      hasIssue: false,
      totalItems,
      issues: [],
      summaryText: `✅ ตรวจสอบสถานะแล้ว (${totalItems} รายการ): พบรับฝากและใส่ของลงถุงตามลำดับปกติ`,
      copyableNote: "",
    });
  } else {
    renderAnalysis({
      hasIssue: false,
      totalItems: 0,
      issues: [],
      summaryText: "ℹ️ ไม่พบข้อมูลรายการสถานะในไฟล์ที่เลือก",
      copyableNote: "",
    });
  }

  if (regState && emsState) {
    el.statusLine.textContent = `✅ รวมไฟล์ลงทะเบียน + EMS เรียบร้อย พร้อมดาวน์โหลดเป็น "${targetName}"`;
  } else if (regState) {
    el.statusLine.textContent = `📄 โหลดไฟล์ลงทะเบียนแล้ว (เพิ่มไฟล์ EMS เพื่อรวมเป็นไฟล์เดียว หรือดาวน์โหลดได้เลย)`;
  } else {
    el.statusLine.textContent = `⚡ โหลดไฟล์ EMS แล้ว (เพิ่มไฟล์ลงทะเบียนเพื่อรวมเป็นไฟล์เดียว หรือดาวน์โหลดได้เลย)`;
  }
}

function setMode(mode) {
  activeMode = mode === "merge" ? "merge" : "single";
  const isMerge = activeMode === "merge";

  el.tabSingleMode.classList.toggle("active", !isMerge);
  el.tabSingleMode.setAttribute("aria-selected", String(!isMerge));
  el.tabMergeMode.classList.toggle("active", isMerge);
  el.tabMergeMode.setAttribute("aria-selected", String(isMerge));

  el.singleModePanel.hidden = isMerge;
  el.mergeModePanel.hidden = !isMerge;

  updatePreviewAndSave();
  updateActionButtonsState();
  if (isMerge) {
    refreshMergeState();
  }
}

function updateTagPillsUI() {
  const current = el.tagInput.value.trim().toUpperCase();
  el.tagPills.forEach((pill) => {
    const tag = (pill.dataset.tag || "").toUpperCase();
    pill.classList.toggle("active", current === tag);
  });
}

function updatePreviewAndSave() {
  const key = el.templateSelect.value;
  el.customNameInput.disabled = key !== "custom";
  el.filenamePreview.textContent = formatTargetFilename();
  updateTagPillsUI();

  localStorage.setItem(STORAGE_KEYS.tag, el.tagInput.value);
  localStorage.setItem(STORAGE_KEYS.template, key);
  localStorage.setItem(STORAGE_KEYS.recipient, el.recipientInput.value);
}

function getExportPayload() {
  const targetName = formatTargetFilename();
  if (activeMode === "merge") {
    if (!mergedBytes) return null;
    return {
      bytes: mergedBytes,
      mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      targetName,
    };
  }
  if (!uploadedBytes || !uploadedFile) return null;
  return {
    bytes: uploadedBytes,
    mime: uploadedFile.type || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    targetName,
  };
}

function downloadRenamedFile() {
  const payload = getExportPayload();
  if (!payload) return;
  const blob = new Blob([payload.bytes], { type: payload.mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = payload.targetName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  const recipient = el.recipientInput.value.trim() || "ผู้รับที่ตั้งไว้";
  el.statusLine.textContent = `⬇️ ดาวน์โหลดไฟล์ "${payload.targetName}" แล้ว — นำไปวางส่งในแชทของ "${recipient}" ใน LINE ได้เลยครับ`;
}

async function shareRenamedFile() {
  const payload = getExportPayload();
  if (!payload) return;
  const fileObj = new File([payload.bytes], payload.targetName, { type: payload.mime });

  if (navigator.canShare && navigator.canShare({ files: [fileObj] })) {
    try {
      await navigator.share({
        files: [fileObj],
        title: payload.targetName,
        text: latestAnalysis?.copyableNote || `ส่งไฟล์ ${payload.targetName}`,
      });
      el.statusLine.textContent = `📤 เปิดหน้าต่างแชร์ไฟล์ "${payload.targetName}" แล้ว`;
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

function bindDropZone(zoneEl, inputEl, onFile) {
  zoneEl.addEventListener("click", () => inputEl.click());
  zoneEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      inputEl.click();
    }
  });

  inputEl.addEventListener("change", (e) => {
    const file = e.target.files?.[0];
    if (file) onFile(file);
  });

  zoneEl.addEventListener("dragover", (e) => {
    e.preventDefault();
    zoneEl.classList.add("drag-over");
  });
  zoneEl.addEventListener("dragleave", () => {
    zoneEl.classList.remove("drag-over");
  });
  zoneEl.addEventListener("drop", (e) => {
    e.preventDefault();
    zoneEl.classList.remove("drag-over");
    const file = e.dataTransfer?.files?.[0];
    if (file) onFile(file);
  });
}

function getDefaultReceiptDate(today = new Date()) {
  const d = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const dayOfWeek = d.getDay(); // 0=Sun, 1=Mon, ..., 6=Sat
  const offset = dayOfWeek === 1 ? 3 : dayOfWeek === 0 ? 2 : 1;
  d.setDate(d.getDate() - offset);
  return d;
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

  const defaultDate = getDefaultReceiptDate();
  const yyyy = defaultDate.getFullYear();
  const mm = String(defaultDate.getMonth() + 1).padStart(2, "0");
  const dd = String(defaultDate.getDate()).padStart(2, "0");
  el.receiptDateInput.value = `${yyyy}-${mm}-${dd}`;

  updatePreviewAndSave();
  updateActionButtonsState();

  [
    el.receiptInput,
    el.tagInput,
    el.receiptDateInput,
    el.templateSelect,
    el.customNameInput,
    el.recipientInput,
  ].forEach((node) => {
    node.addEventListener("input", updatePreviewAndSave);
    node.addEventListener("change", updatePreviewAndSave);
  });

  el.tagPills.forEach((pill) => {
    pill.addEventListener("click", () => {
      el.tagInput.value = pill.dataset.tag || "";
      updatePreviewAndSave();
    });
  });

  el.tabSingleMode.addEventListener("click", () => setMode("single"));
  el.tabMergeMode.addEventListener("click", () => setMode("merge"));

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

  bindDropZone(el.dropZone, el.fileInput, handleSelectedFile);
  bindDropZone(el.dropZoneReg, el.fileInputReg, (file) => handleMergeFile("reg", file));
  bindDropZone(el.dropZoneEms, el.fileInputEms, (file) => handleMergeFile("ems", file));

  el.btnDownload.addEventListener("click", downloadRenamedFile);
  el.btnShare.addEventListener("click", shareRenamedFile);
  el.btnLineNote.addEventListener("click", openLineWithNote);
}

document.addEventListener("DOMContentLoaded", initApp);
