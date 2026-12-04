/* Background service worker: captures Excel exports, merges Registered + EMS, checks status, and saves 1 final file */

importScripts("lib/xlsx.full.min.js");

const DASHBOARD_URL = "https://track.thailandpost.co.th/dashboard";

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

const TRACKING_RE = /\b[A-Z]{2}\d{9}[A-Z]{2}\b/;
const THAI_DATE_RE =
  /(\d{1,2})\s+(ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม)\s+(\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/;
const NUMERIC_DMY_RE =
  /(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/;
const ISO_YMD_RE =
  /(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/;

let isAutoRunning = false;
let isCapturingRaw = false;

async function setRunState(patch) {
  const prev = (await chrome.storage.local.get("autoRunState")).autoRunState || {};
  const next = { ...prev, ...patch, updatedAt: Date.now() };
  await chrome.storage.local.set({ autoRunState: next });
  return next;
}

async function appendExportHistory(entry) {
  const prev = (await chrome.storage.local.get("exportHistory")).exportHistory;
  const list = Array.isArray(prev) ? prev : [];
  const next = [entry, ...list].slice(0, 30);
  await chrome.storage.local.set({ exportHistory: next });
}

async function clearStaleRunState() {
  const state = (await chrome.storage.local.get("autoRunState")).autoRunState || null;
  if (!isAutoRunning && state && state.running) {
    return setRunState({
      running: false,
      isError: false,
      statusText: "พร้อมใช้งาน — กดเริ่มดึง & รวมไฟล์ Excel อัตโนมัติได้เลย",
    });
  }
  return state;
}

chrome.runtime.onInstalled.addListener(() => {
  void clearStaleRunState();
});

chrome.runtime.onStartup.addListener(() => {
  void clearStaleRunState();
});

void clearStaleRunState();

// Cancel intermediate raw downloads from the page while we capture Blob bytes in memory
chrome.downloads.onCreated.addListener((item) => {
  if (!isCapturingRaw) return;
  chrome.downloads.cancel(item.id, () => {
    void chrome.runtime.lastError;
    chrome.downloads.erase({ id: item.id }, () => {
      void chrome.runtime.lastError;
    });
  });
});

function base64ToUint8Array(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function uint8ArrayToBase64(bytes) {
  const chunkSize = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode.apply(null, slice);
  }
  return btoa(binary);
}

function normalizeYear(year) {
  let y = year;
  if (y < 100) y = y >= 40 ? 2500 + y : 2000 + y;
  if (y > 2400) y -= 543;
  return y;
}

function parseDateValue(val) {
  if (val === null || val === undefined || val === "") return null;
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    const y = normalizeYear(val.getFullYear());
    return new Date(y, val.getMonth(), val.getDate(), val.getHours(), val.getMinutes(), val.getSeconds());
  }
  if (typeof val === "number" && val > 20000 && val < 90000 && self.XLSX?.SSF) {
    const parsed = self.XLSX.SSF.parse_date_code(val);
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
    return new Date(
      normalizeYear(parseInt(m[3], 10)),
      THAI_MONTH_MAP[m[2]] - 1,
      parseInt(m[1], 10),
      m[4] ? parseInt(m[4], 10) : 0,
      m[5] ? parseInt(m[5], 10) : 0,
      m[6] ? parseInt(m[6], 10) : 0
    );
  }
  m = ISO_YMD_RE.exec(text);
  if (m) {
    return new Date(
      normalizeYear(parseInt(m[1], 10)),
      parseInt(m[2], 10) - 1,
      parseInt(m[3], 10),
      m[4] ? parseInt(m[4], 10) : 0,
      m[5] ? parseInt(m[5], 10) : 0,
      m[6] ? parseInt(m[6], 10) : 0
    );
  }
  m = NUMERIC_DMY_RE.exec(text);
  if (m) {
    return new Date(
      normalizeYear(parseInt(m[3], 10)),
      parseInt(m[2], 10) - 1,
      parseInt(m[1], 10),
      m[4] ? parseInt(m[4], 10) : 0,
      m[5] ? parseInt(m[5], 10) : 0,
      m[6] ? parseInt(m[6], 10) : 0
    );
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

function isDepositStatus(txt) {
  return txt.includes("รับฝาก");
}

function isBaggingOrDespatchStatus(txt) {
  return txt.includes("ใส่ของลงถุง") || txt.includes("สิ่งของส่งออกจาก");
}

function analyzeRows(rows) {
  if (!rows || rows.length === 0) {
    return { totalItems: 0, issues: [] };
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
    if (tracking && TRACKING_RE.test(tracking.toUpperCase())) {
      allTrackings.add(tracking.toUpperCase());
    }

    let statusText = "";
    if (sCol !== null && row[sCol] != null) {
      statusText = String(row[sCol]).trim();
    }
    if (!isDepositStatus(statusText) && !isBaggingOrDespatchStatus(statusText)) {
      for (const cell of row) {
        if (cell == null) continue;
        const txt = String(cell).trim();
        if (isDepositStatus(txt) || isBaggingOrDespatchStatus(txt)) {
          statusText = txt;
          break;
        }
      }
    }

    const isDeposit = isDepositStatus(statusText);
    const isBagging = isBaggingOrDespatchStatus(statusText);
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
        reasons.push("มีสถานะ 'ใส่ของลงถุง/ส่งออก' ก่อน 'รับฝาก'");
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
      reasons.push("รับฝากในวันนั้นแล้วไม่มี 'ใส่ของลงถุง/ส่งออก'");
    }

    if (reasons.length > 0) {
      issues.push(`${tracking}: ${reasons.join(" และ ")}`);
    }
  }

  return { totalItems, issues };
}

function formatAnalysisResult(issues, totalItems, filename) {
  if (issues.length > 0) {
    const shown = issues.slice(0, 10);
    const extra = issues.length - shown.length;
    const summaryLines = [
      `⚠️ หมายเหตุ: ไฟล์นี้มีเหตุดังกล่าว (${issues.length} รายการ จาก ${totalItems} ชิ้น):`,
      ...shown.map((item) => `• ${item}`),
    ];
    if (extra > 0) summaryLines.push(`... และอีก ${extra} รายการ`);

    const copyLines = [
      `หมายเหตุ: ไฟล์ ${filename} พบสถานะรับฝาก/ส่งออกผิดปกติ (${issues.length} รายการ)`,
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
      summaryText: `✅ ตรวจสอบสถานะแล้ว (${totalItems} รายการ): รับฝากและใส่ของลงถุง/ส่งออกตามลำดับปกติ`,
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

function extractRowsFromBase64(base64) {
  const bytes = base64ToUint8Array(base64);
  const wb = self.XLSX.read(bytes, { type: "array", cellDates: false });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = self.XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });
  return { bytes, rows };
}

function extractTrackingSet(rows) {
  const codes = new Set();
  if (!rows || rows.length === 0) return codes;
  for (const row of rows) {
    for (const cell of row) {
      if (cell == null) continue;
      const m = TRACKING_RE.exec(String(cell).toUpperCase());
      if (m) codes.add(m[0]);
    }
  }
  return codes;
}

function countUniqueItems(rows) {
  return extractTrackingSet(rows).size;
}

function verifyExportAgainstWeb(label, rows, pageSnapshot) {
  const issues = [];
  if (!pageSnapshot) return issues;
  const trackingSet = extractTrackingSet(rows);

  if (pageSnapshot.expectedCount != null && pageSnapshot.expectedCount !== trackingSet.size) {
    issues.push(
      `[รีเช็คหน้าเว็บ - ${label}] จำนวนชิ้นไม่ตรงกัน (หน้าเว็บ ${pageSnapshot.expectedCount} ชิ้น แต่ใน Excel มี ${trackingSet.size} ชิ้น)`
    );
  }
  if (pageSnapshot.firstCode && !trackingSet.has(pageSnapshot.firstCode.toUpperCase())) {
    issues.push(
      `[รีเช็คหน้าเว็บ - ${label}] ไม่พบเลขพัสดุแรกจากหน้าเว็บ (${pageSnapshot.firstCode}) ในไฟล์ Excel (อาจเป็นข้อมูลค้างจากรอบก่อน)`
    );
  }
  return issues;
}

function buildWorkbookBase64(regRows, emsRows, regCount, emsCount, includeCount) {
  const aoa = [];
  if (includeCount) {
    const total = regCount + emsCount;
    aoa.push([
      "สรุปจำนวนชิ้น",
      `ลงทะเบียน: ${regCount} ชิ้น`,
      `EMS: ${emsCount} ชิ้น`,
      `รวมทั้งหมด: ${total} ชิ้น`,
    ]);
    aoa.push([]);
  }
  if (regRows && regRows.length > 0) {
    aoa.push([includeCount ? `=== ลงทะเบียน (${regCount} ชิ้น) ===` : "=== ลงทะเบียน ==="]);
    for (const row of regRows) aoa.push(row);
  }
  if (regRows && regRows.length > 0 && emsRows && emsRows.length > 0) {
    aoa.push([]);
    aoa.push([]);
  }
  if (emsRows && emsRows.length > 0) {
    aoa.push([includeCount ? `=== EMS (${emsCount} ชิ้น) ===` : "=== EMS ==="]);
    for (const row of emsRows) aoa.push(row);
  }
  const wb = self.XLSX.utils.book_new();
  const ws = self.XLSX.utils.aoa_to_sheet(aoa);
  self.XLSX.utils.book_append_sheet(wb, ws, "รวมรายการ");
  const out = self.XLSX.write(wb, { bookType: "xlsx", type: "array" });
  return uint8ArrayToBase64(new Uint8Array(out));
}

function downloadBase64File(base64, filename) {
  return new Promise((resolve, reject) => {
    const dataUrl = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${base64}`;
    chrome.downloads.download(
      { url: dataUrl, filename, conflictAction: "uniquify" },
      (downloadId) => {
        if (chrome.runtime.lastError || !downloadId) {
          reject(new Error(chrome.runtime.lastError?.message || "ดาวน์โหลดไฟล์ไม่สำเร็จ"));
          return;
        }
        resolve(downloadId);
      }
    );
  });
}

async function ensureScriptsInjected(tabId) {
  await chrome.scripting.executeScript({
    target: { tabId },
    files: ["page_capture.js"],
    world: "MAIN",
  });
  try {
    const pong = await chrome.tabs.sendMessage(tabId, { type: "PING" });
    if (pong && pong.ok) return true;
  } catch (_) {
    // Not injected yet
  }
  await chrome.scripting.executeScript({
    target: { tabId },
    files: ["content.js"],
  });
  return true;
}

async function findThailandPostTab() {
  const [activeTab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (activeTab && activeTab.url && activeTab.url.startsWith("https://track.thailandpost.co.th/")) {
    return activeTab;
  }
  const tabs = await chrome.tabs.query({ url: "https://track.thailandpost.co.th/*" });
  if (tabs && tabs.length > 0) {
    await chrome.tabs.update(tabs[0].id, { active: true });
    return tabs[0];
  }
  return null;
}

async function handleAutoDownload(payload) {
  if (isAutoRunning) {
    return { ok: false, error: "กำลังทำงานอยู่ กรุณารอสักครู่" };
  }

  const steps = Array.isArray(payload?.steps) ? payload.steps : [];
  const finalFilename = payload?.finalFilename || "THP_export.xlsx";
  const includeCount = payload?.includeCount !== false;
  if (steps.length === 0) {
    return { ok: false, error: "กรุณากรอกเลขใบรับเงินอย่างน้อย 1 ช่อง" };
  }

  const tab = await findThailandPostTab();
  if (!tab) {
    await chrome.tabs.create({ url: DASHBOARD_URL, active: true });
    const msg = "เปิดหน้าเว็บไปรษณีย์ไทยให้แล้ว — กรุณาล็อกอิน (หากยังไม่ได้เข้า) แล้วกดปุ่มเริ่มใหม่อีกครั้ง";
    await setRunState({ running: false, isError: false, statusText: msg, analysis: null, finalDownloadId: null });
    return { ok: false, error: msg };
  }

  if ((tab.url || "").toLowerCase().includes("/login")) {
    const msg = "กรุณาล็อกอินในหน้าเว็บไปรษณีย์ไทยก่อน แล้วกดปุ่มเริ่มใหม่อีกครั้ง";
    await setRunState({ running: false, isError: true, statusText: msg, analysis: null, finalDownloadId: null });
    return { ok: false, error: msg };
  }

  isAutoRunning = true;
  isCapturingRaw = true;
  const capturedByKey = {};
  const snapshotByKey = {};

  try {
    await ensureScriptsInjected(tab.id);

    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      await setRunState({
        running: true,
        isError: false,
        statusText: `(${i + 1}/${steps.length}) กำลังค้นหาและดึงข้อมูล [${step.label}] เลขที่ ${step.receiptNo}...`,
        analysis: null,
        finalDownloadId: null,
      });

      const res = await chrome.tabs.sendMessage(tab.id, {
        type: "RUN_SEARCH_AND_EXPORT",
        receiptNo: step.receiptNo,
        stepIndex: i,
      });

      if (!res || !res.ok || !res.base64) {
        const errText = res?.error || `ดึงไฟล์ [${step.label}] ไม่สำเร็จ`;
        await setRunState({
          running: false,
          isError: true,
          statusText: `❌ ${errText}`,
        });
        return { ok: false, error: errText };
      }

      capturedByKey[step.key] = res.base64;
      snapshotByKey[step.key] = res.pageSnapshot || null;
    }

    await setRunState({
      running: true,
      isError: false,
      statusText: "กำลังรวมไฟล์และตรวจสอบสถานะรับฝาก / ใส่ของลงถุง...",
    });

    const regParsed = capturedByKey.reg ? extractRowsFromBase64(capturedByKey.reg) : null;
    const emsParsed = capturedByKey.ems ? extractRowsFromBase64(capturedByKey.ems) : null;
    const regTrackings = regParsed ? extractTrackingSet(regParsed.rows) : new Set();
    const emsTrackings = emsParsed ? extractTrackingSet(emsParsed.rows) : new Set();
    const regCount = regTrackings.size;
    const emsCount = emsTrackings.size;
    const totalCount = regCount + emsCount;

    const regStep = steps.find((s) => s.key === "reg");
    const emsStep = steps.find((s) => s.key === "ems");

    const crossCheckIssues = [];
    if (regParsed) {
      crossCheckIssues.push(
        ...verifyExportAgainstWeb("ลงทะเบียน", regParsed.rows, snapshotByKey.reg)
      );
    }
    if (emsParsed) {
      crossCheckIssues.push(
        ...verifyExportAgainstWeb("EMS", emsParsed.rows, snapshotByKey.ems)
      );
    }
    if (regParsed && emsParsed && regStep?.receiptNo !== emsStep?.receiptNo) {
      const sameSet =
        regTrackings.size > 0 &&
        regTrackings.size === emsTrackings.size &&
        Array.from(regTrackings).every((code) => emsTrackings.has(code));
      if (sameSet) {
        crossCheckIssues.push(
          `[รีเช็คหน้าเว็บ] ข้อมูลลงทะเบียนและ EMS ซ้ำกันทั้งหมด (${regTrackings.size} ชิ้น) แม้เลขใบรับเงินต่างกัน — กรุณารีเฟรชหน้าเว็บ (F5) แล้วดึงใหม่`
        );
      }
    }

    let finalBase64;
    if ((regParsed && emsParsed) || includeCount) {
      finalBase64 = buildWorkbookBase64(
        regParsed?.rows || null,
        emsParsed?.rows || null,
        regCount,
        emsCount,
        includeCount
      );
    } else {
      finalBase64 = capturedByKey.reg || capturedByKey.ems;
    }

    const combinedIssues = [...crossCheckIssues];
    let totalItems = 0;
    if (regParsed) {
      const r = analyzeRows(regParsed.rows);
      totalItems += r.totalItems;
      r.issues.forEach((item) => combinedIssues.push(emsParsed ? `[ลงทะเบียน] ${item}` : item));
    }
    if (emsParsed) {
      const r = analyzeRows(emsParsed.rows);
      totalItems += r.totalItems;
      r.issues.forEach((item) => combinedIssues.push(regParsed ? `[EMS] ${item}` : item));
    }

    const analysis = formatAnalysisResult(combinedIssues, totalItems, finalFilename);

    // Disable raw download cancellation before saving our single final file
    isCapturingRaw = false;
    const finalDownloadId = await downloadBase64File(finalBase64, finalFilename);

    await appendExportHistory({
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      timestamp: new Date().toLocaleString("th-TH", {
        day: "2-digit",
        month: "2-digit",
        year: "2-digit",
        hour: "2-digit",
        minute: "2-digit",
      }),
      filename: finalFilename,
      regNo: regStep ? regStep.receiptNo : "",
      emsNo: emsStep ? emsStep.receiptNo : "",
      totalItems: analysis.totalItems,
      hasIssue: analysis.hasIssue,
      downloadId: finalDownloadId,
    });

    const countLine = `ลงทะเบียน ${regCount} ชิ้น | EMS ${emsCount} ชิ้น | รวม ${totalCount} ชิ้น`;
    const statusText =
      crossCheckIssues.length > 0
        ? `⚠️ ดาวน์โหลดแล้วแต่รีเช็คกับหน้าเว็บพบข้อมูลไม่ตรง (${countLine})\n📄 ${finalFilename}`
        : regParsed && emsParsed
          ? `✅ สำเร็จครบจบในขั้นตอนเดียว! (${countLine}) • รีเช็คตรงกับหน้าเว็บ ✓\n📄 ${finalFilename}`
          : `✅ ดาวน์โหลดสำเร็จ (${countLine}) • รีเช็คตรงกับหน้าเว็บ ✓\n📄 ${finalFilename}`;

    await setRunState({
      running: false,
      isError: false,
      statusText,
      analysis,
      finalFilename,
      finalDownloadId,
    });
    return { ok: true, finalFilename, finalDownloadId, analysis };
  } catch (err) {
    const errText = err?.message || String(err);
    await setRunState({
      running: false,
      isError: true,
      statusText: `❌ เกิดข้อผิดพลาด: ${errText}`,
    });
    return { ok: false, error: errText };
  } finally {
    isCapturingRaw = false;
    isAutoRunning = false;
  }
}

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (!message || !message.type) return false;

  if (message.type === "GET_STATUS") {
    clearStaleRunState()
      .then((state) => sendResponse({ running: isAutoRunning, state }))
      .catch(() => sendResponse({ running: isAutoRunning, state: null }));
    return true;
  }

  if (message.type === "START_AUTO_DOWNLOAD") {
    handleAutoDownload(message.payload)
      .then((res) => sendResponse(res))
      .catch((err) => sendResponse({ ok: false, error: err?.message || String(err) }));
    return true;
  }

  if (message.type === "SHOW_DOWNLOAD" && message.downloadId) {
    chrome.downloads.show(message.downloadId);
    sendResponse({ ok: true });
    return false;
  }

  return false;
});
