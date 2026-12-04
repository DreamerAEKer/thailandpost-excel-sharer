/* Popup logic for ไปรษณีย์ไทย Excel Auto (all-in-one extension) */

const DASHBOARD_URL = "https://track.thailandpost.co.th/dashboard";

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

const TEMPLATE_PATTERNS = {
  intl: "THP_{office}_{tag}_{dd}.{mm}.{yyyy}",
  office: "ที่ทำการ_{office}_{tag}_{dd}.{mm}.{yyyy}",
  thai_line: "{tag} รับฝาก ลว. {dd} {th_month} {th_yy} ({office})",
  full: "{office}_{tag}_{receipt}_{dd}.{mm}.{yyyy}",
};

let latestAnalysis = null;
let latestDownloadId = null;
let includeCountByTag = {};

const el = {
  regReceiptInput: document.getElementById("regReceiptInput"),
  emsReceiptInput: document.getElementById("emsReceiptInput"),
  tagInput: document.getElementById("tagInput"),
  receiptDateInput: document.getElementById("receiptDateInput"),
  templateSelect: document.getElementById("templateSelect"),
  customNameRow: document.getElementById("customNameRow"),
  customNameInput: document.getElementById("customNameInput"),
  includeCountCheckbox: document.getElementById("includeCountCheckbox"),
  previewBox: document.getElementById("previewBox"),
  btnStart: document.getElementById("btnStart"),
  btnShowFile: document.getElementById("btnShowFile"),
  btnOpenWeb: document.getElementById("btnOpenWeb"),
  remarkPanel: document.getElementById("remarkPanel"),
  remarkText: document.getElementById("remarkText"),
  btnCopyNote: document.getElementById("btnCopyNote"),
  statusBox: document.getElementById("statusBox"),
  historyList: document.getElementById("historyList"),
  btnClearHistory: document.getElementById("btnClearHistory"),
  pillButtons: document.querySelectorAll(".pill-btn"),
};

function getDefaultReceiptDate(today = new Date()) {
  const d = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const dayOfWeek = d.getDay();
  const offset = dayOfWeek === 1 ? 3 : dayOfWeek === 0 ? 2 : 1;
  d.setDate(d.getDate() - offset);
  return d;
}

function getSelectedDate() {
  const raw = (el.receiptDateInput.value || "").trim();
  const dmy = /^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})$/.exec(raw);
  if (dmy) {
    const day = parseInt(dmy[1], 10);
    const month = parseInt(dmy[2], 10);
    let year = parseInt(dmy[3], 10);
    if (year < 100) year = year >= 40 ? 2500 + year : 2000 + year;
    if (year > 2400) year -= 543;
    const candidate = new Date(year, month - 1, day);
    if (
      candidate.getFullYear() === year &&
      candidate.getMonth() === month - 1 &&
      candidate.getDate() === day
    ) {
      return candidate;
    }
  }
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(raw);
  if (iso) {
    return new Date(parseInt(iso[1], 10), parseInt(iso[2], 10) - 1, parseInt(iso[3], 10));
  }
  return getDefaultReceiptDate();
}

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

function buildFinalFilename(primaryReceiptNo) {
  const dt = getSelectedDate();
  const dd = String(dt.getDate()).padStart(2, "0");
  const mm = String(dt.getMonth() + 1).padStart(2, "0");
  const yyyy = String(dt.getFullYear());
  const thMonth = THAI_SHORT_MONTHS[dt.getMonth() + 1];
  const thYy = String((dt.getFullYear() + 543) % 100).padStart(2, "0");

  const key = el.templateSelect.value;
  const receiptClean = sanitizeFilename(primaryReceiptNo);
  const office = extractOfficeCode(primaryReceiptNo);
  const tagClean = sanitizeFilename(el.tagInput.value);

  if (key === "custom") {
    let base = sanitizeFilename(el.customNameInput.value);
    base = base.replace(/\.(xlsx|xls|xlsm|csv)$/i, "");
    const stem = base || receiptClean || `THP_${dd}.${mm}.${yyyy}`;
    return `${stem}.xlsx`;
  }

  const pattern = TEMPLATE_PATTERNS[key] || TEMPLATE_PATTERNS.intl;
  const rendered = pattern
    .replace("{office}", office)
    .replace("{tag}", tagClean)
    .replace("{receipt}", receiptClean)
    .replace("{dd}", dd)
    .replace("{mm}", mm)
    .replace("{yyyy}", yyyy)
    .replace("{th_month}", thMonth)
    .replace("{th_yy}", thYy);

  const stem = collapseEmptyTokens(sanitizeFilename(rendered)) || `THP_${dd}.${mm}.${yyyy}`;
  return `${stem}.xlsx`;
}

function buildPayload() {
  const regNo = el.regReceiptInput.value.trim();
  const emsNo = el.emsReceiptInput.value.trim();
  const steps = [];
  if (regNo) steps.push({ key: "reg", label: "ลงทะเบียน", receiptNo: regNo });
  if (emsNo) steps.push({ key: "ems", label: "EMS", receiptNo: emsNo });

  const primary = regNo || emsNo;
  const finalFilename = primary ? buildFinalFilename(primary) : "";
  const includeCount = Boolean(el.includeCountCheckbox?.checked);
  return { steps, finalFilename, includeCount };
}

function updateUI() {
  const isCustom = el.templateSelect.value === "custom";
  el.customNameRow.hidden = !isCustom;

  const tagUpper = el.tagInput.value.trim().toUpperCase();
  el.pillButtons.forEach((btn) => {
    btn.classList.toggle("active", (btn.dataset.tag || "").toUpperCase() === tagUpper);
  });

  const { steps, finalFilename } = buildPayload();
  if (steps.length === 0) {
    el.previewBox.textContent = "กรุณากรอกเลขใบรับเงินอย่างน้อย 1 ช่อง";
  } else {
    el.previewBox.textContent = finalFilename;
  }

  chrome.storage.local.set({
    extSettings: {
      tag: el.tagInput.value,
      template: el.templateSelect.value,
      customName: el.customNameInput.value,
      includeCount: Boolean(el.includeCountCheckbox?.checked),
      includeCountByTag,
    },
  });
}

function renderRunState(state) {
  if (!state) return;
  el.btnStart.disabled = Boolean(state.running);
  el.statusBox.textContent = state.statusText || "พร้อมใช้งาน";
  el.statusBox.classList.remove("is-error", "is-ok");

  if (state.isError) {
    el.statusBox.classList.add("is-error");
  } else if (!state.running && state.finalDownloadId) {
    el.statusBox.classList.add("is-ok");
  }

  latestDownloadId = state.finalDownloadId || null;
  el.btnShowFile.disabled = !latestDownloadId;

  latestAnalysis = state.analysis || null;
  el.remarkPanel.classList.remove("remark-neutral", "remark-ok", "remark-warn");
  if (latestAnalysis) {
    el.remarkText.textContent = latestAnalysis.summaryText;
    if (latestAnalysis.hasIssue) {
      el.remarkPanel.classList.add("remark-warn");
    } else if (latestAnalysis.totalItems > 0) {
      el.remarkPanel.classList.add("remark-ok");
    } else {
      el.remarkPanel.classList.add("remark-neutral");
    }
    el.btnCopyNote.disabled = !latestAnalysis.copyableNote;
  } else {
    el.remarkPanel.classList.add("remark-neutral");
    el.remarkText.textContent = "ยังไม่มีการตรวจสอบ (ระบบจะตรวจอัตโนมัติหลังดึงข้อมูล)";
    el.btnCopyNote.disabled = true;
  }
}

async function deleteHistoryEntry(entryId) {
  if (!entryId) return;
  const stored = await chrome.storage.local.get({ exportHistory: [] });
  const current = Array.isArray(stored.exportHistory) ? stored.exportHistory : [];
  const next = current.filter((item) => item.id !== entryId);
  await chrome.storage.local.set({ exportHistory: next });
  renderHistory(next);
}

function renderHistory(entries) {
  const list = Array.isArray(entries) ? entries : [];
  el.historyList.textContent = "";
  el.btnClearHistory.disabled = list.length === 0;

  if (list.length === 0) {
    const empty = document.createElement("div");
    empty.className = "history-empty";
    empty.textContent = "ยังไม่มีประวัติการดึงไฟล์";
    el.historyList.appendChild(empty);
    return;
  }

  for (const entry of list) {
    const row = document.createElement("div");
    row.className = "history-item";
    row.title = "กดค้างเพื่อลบรายการนี้";

    let pressTimer = null;
    const cancelLongPress = () => {
      if (pressTimer !== null) {
        clearTimeout(pressTimer);
        pressTimer = null;
      }
      row.classList.remove("pressing");
    };

    row.addEventListener("pointerdown", (event) => {
      if (event.target.closest("button")) return;
      if (event.pointerType === "mouse" && event.button !== 0) return;

      cancelLongPress();
      row.classList.add("pressing");
      pressTimer = setTimeout(() => {
        cancelLongPress();
        const label = entry.filename || "THP_export.xlsx";
        const confirmed = window.confirm(
          `ต้องการลบรายการประวัตินี้ออกหรือไม่?\n${label}${entry.timestamp ? ` (${entry.timestamp})` : ""}`
        );
        if (confirmed) {
          void deleteHistoryEntry(entry.id);
        }
      }, 650);
    });

    row.addEventListener("pointerup", cancelLongPress);
    row.addEventListener("pointerleave", cancelLongPress);
    row.addEventListener("pointercancel", cancelLongPress);

    const info = document.createElement("div");
    info.className = "history-info";

    const top = document.createElement("div");
    top.className = "history-top";

    const fileSpan = document.createElement("span");
    fileSpan.className = "history-file";
    fileSpan.textContent = entry.filename || "THP_export.xlsx";

    const badge = document.createElement("span");
    badge.className = `history-badge ${entry.hasIssue ? "warn" : "ok"}`;
    badge.textContent = entry.hasIssue
      ? "⚠️ พบเหตุผิดปกติ"
      : `✅ ปกติ (${entry.totalItems || 0})`;

    top.appendChild(fileSpan);
    top.appendChild(badge);

    const meta = document.createElement("div");
    meta.className = "history-meta";
    const parts = [];
    if (entry.timestamp) parts.push(entry.timestamp);
    if (entry.regNo) parts.push(`ลทบ: ${entry.regNo}`);
    if (entry.emsNo) parts.push(`EMS: ${entry.emsNo}`);
    meta.textContent = parts.join(" • ");

    info.appendChild(top);
    info.appendChild(meta);

    const openBtn = document.createElement("button");
    openBtn.type = "button";
    openBtn.className = "copy-btn";
    openBtn.textContent = "📂 เปิด";
    openBtn.disabled = !entry.downloadId;
    openBtn.addEventListener("click", () => {
      if (!entry.downloadId) return;
      chrome.runtime.sendMessage({ type: "SHOW_DOWNLOAD", downloadId: entry.downloadId });
    });

    row.appendChild(info);
    row.appendChild(openBtn);
    el.historyList.appendChild(row);
  }
}

async function initPopup() {
  const data = await chrome.storage.local.get(["extSettings", "autoRunState", "exportHistory"]);
  const s = data.extSettings || {};

  el.regReceiptInput.value = "105011153";
  el.emsReceiptInput.value = "105011153";
  el.tagInput.value = s.tag !== undefined ? s.tag : "TLT";
  el.templateSelect.value =
    s.template && (s.template === "custom" || TEMPLATE_PATTERNS[s.template]) ? s.template : "intl";
  el.customNameInput.value = s.customName || "";
  includeCountByTag =
    s.includeCountByTag && typeof s.includeCountByTag === "object"
      ? { ...s.includeCountByTag }
      : {};
  const initialTag = el.tagInput.value.trim().toUpperCase();
  if (initialTag && initialTag in includeCountByTag) {
    el.includeCountCheckbox.checked = Boolean(includeCountByTag[initialTag]);
  } else {
    el.includeCountCheckbox.checked = s.includeCount !== undefined ? Boolean(s.includeCount) : true;
  }

  const d = getDefaultReceiptDate();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  el.receiptDateInput.value = `${dd}/${mm}/${yyyy}`;

  updateUI();
  renderHistory(data.exportHistory);
  try {
    const live = await chrome.runtime.sendMessage({ type: "GET_STATUS" });
    if (live && live.state) {
      renderRunState({ ...live.state, running: Boolean(live.running) });
    }
  } catch (_) {
    if (data.autoRunState) {
      renderRunState({ ...data.autoRunState, running: false });
    }
  }

  [
    el.regReceiptInput,
    el.emsReceiptInput,
    el.receiptDateInput,
    el.templateSelect,
    el.customNameInput,
  ].forEach((node) => {
    node.addEventListener("input", updateUI);
    node.addEventListener("change", updateUI);
  });

  const handleTagChanged = () => {
    const t = el.tagInput.value.trim().toUpperCase();
    if (t && t in includeCountByTag) {
      el.includeCountCheckbox.checked = Boolean(includeCountByTag[t]);
    }
    updateUI();
  };
  el.tagInput.addEventListener("input", handleTagChanged);
  el.tagInput.addEventListener("change", handleTagChanged);

  el.includeCountCheckbox.addEventListener("change", () => {
    const t = el.tagInput.value.trim().toUpperCase();
    if (t) {
      includeCountByTag[t] = Boolean(el.includeCountCheckbox.checked);
    }
    updateUI();
  });

  el.pillButtons.forEach((btn) => {
    btn.addEventListener("click", () => {
      el.tagInput.value = btn.dataset.tag || "";
      handleTagChanged();
    });
  });

  el.btnOpenWeb.addEventListener("click", () => {
    chrome.tabs.create({ url: DASHBOARD_URL, active: true });
  });

  el.btnShowFile.addEventListener("click", () => {
    if (!latestDownloadId) return;
    chrome.runtime.sendMessage({ type: "SHOW_DOWNLOAD", downloadId: latestDownloadId });
  });

  el.btnCopyNote.addEventListener("click", async () => {
    if (!latestAnalysis?.copyableNote) return;
    await navigator.clipboard.writeText(latestAnalysis.copyableNote);
    el.statusBox.textContent = "📋 คัดลอกข้อความหมายเหตุลงคลิปบอร์ดแล้ว";
  });

  el.btnClearHistory.addEventListener("click", async () => {
    await chrome.storage.local.set({ exportHistory: [] });
    renderHistory([]);
  });

  el.btnStart.addEventListener("click", async () => {
    const payload = buildPayload();
    if (payload.steps.length === 0) {
      renderRunState({
        running: false,
        isError: true,
        statusText: "❌ กรุณากรอกเลขใบรับเงินอย่างน้อย 1 ช่อง",
      });
      return;
    }

    el.btnStart.disabled = true;
    el.btnShowFile.disabled = true;
    el.statusBox.classList.remove("is-error", "is-ok");
    el.statusBox.textContent = "กำลังเริ่มทำงานบนหน้าเว็บไปรษณีย์ไทย...";

    try {
      const response = await chrome.runtime.sendMessage({
        type: "START_AUTO_DOWNLOAD",
        payload,
      });
      if (response && !response.ok && response.error) {
        renderRunState({ running: false, isError: true, statusText: `❌ ${response.error}` });
      }
    } catch (err) {
      renderRunState({
        running: false,
        isError: true,
        statusText: `❌ ${err?.message || String(err)}`,
      });
    }
  });

  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === "local" && changes.autoRunState) {
      renderRunState(changes.autoRunState.newValue);
    }
    if (area === "local" && changes.exportHistory) {
      renderHistory(changes.exportHistory.newValue);
    }
  });
}

document.addEventListener("DOMContentLoaded", initPopup);
