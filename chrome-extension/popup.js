/* Popup logic for ไปรษณีย์ไทย Excel Auto Chrome Extension */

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

const el = {
  regReceiptInput: document.getElementById("regReceiptInput"),
  emsReceiptInput: document.getElementById("emsReceiptInput"),
  tagInput: document.getElementById("tagInput"),
  receiptDateInput: document.getElementById("receiptDateInput"),
  templateSelect: document.getElementById("templateSelect"),
  customNameRow: document.getElementById("customNameRow"),
  customNameInput: document.getElementById("customNameInput"),
  previewBox: document.getElementById("previewBox"),
  btnStart: document.getElementById("btnStart"),
  btnOpenWeb: document.getElementById("btnOpenWeb"),
  statusBox: document.getElementById("statusBox"),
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
  const raw = el.receiptDateInput.value || "";
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(raw);
  if (m) {
    return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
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

function buildStem(receiptNo) {
  const dt = getSelectedDate();
  const dd = String(dt.getDate()).padStart(2, "0");
  const mm = String(dt.getMonth() + 1).padStart(2, "0");
  const yyyy = String(dt.getFullYear());
  const thMonth = THAI_SHORT_MONTHS[dt.getMonth() + 1];
  const thYy = String((dt.getFullYear() + 543) % 100).padStart(2, "0");

  const key = el.templateSelect.value;
  const receiptClean = sanitizeFilename(receiptNo);
  const office = extractOfficeCode(receiptNo);
  const tagClean = sanitizeFilename(el.tagInput.value);

  if (key === "custom") {
    let base = sanitizeFilename(el.customNameInput.value);
    base = base.replace(/\.(xlsx|xls|xlsm|csv)$/i, "");
    return base || receiptClean || `THP_${dd}.${mm}.${yyyy}`;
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

  return collapseEmptyTokens(sanitizeFilename(rendered)) || `THP_${dd}.${mm}.${yyyy}`;
}

function buildSteps() {
  const regNo = el.regReceiptInput.value.trim();
  const emsNo = el.emsReceiptInput.value.trim();
  const both = Boolean(regNo && emsNo);
  const steps = [];

  if (regNo) {
    const stem = buildStem(regNo);
    steps.push({
      key: "reg",
      label: "ลงทะเบียน",
      receiptNo: regNo,
      filename: both ? `${stem}_ลงทะเบียน.xlsx` : `${stem}.xlsx`,
    });
  }
  if (emsNo) {
    const stem = buildStem(emsNo);
    steps.push({
      key: "ems",
      label: "EMS",
      receiptNo: emsNo,
      filename: both ? `${stem}_EMS.xlsx` : `${stem}.xlsx`,
    });
  }
  return steps;
}

function updateUI() {
  const isCustom = el.templateSelect.value === "custom";
  el.customNameRow.hidden = !isCustom;

  const tagUpper = el.tagInput.value.trim().toUpperCase();
  el.pillButtons.forEach((btn) => {
    btn.classList.toggle("active", (btn.dataset.tag || "").toUpperCase() === tagUpper);
  });

  const steps = buildSteps();
  if (steps.length === 0) {
    el.previewBox.textContent = "กรุณากรอกเลขใบรับเงินอย่างน้อย 1 ช่อง";
  } else {
    el.previewBox.textContent = steps.map((s) => s.filename).join("\n");
  }

  chrome.storage.local.set({
    extSettings: {
      regReceipt: el.regReceiptInput.value,
      emsReceipt: el.emsReceiptInput.value,
      tag: el.tagInput.value,
      template: el.templateSelect.value,
      customName: el.customNameInput.value,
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
  } else if (!state.running && state.completedFiles && state.completedFiles.length > 0) {
    el.statusBox.classList.add("is-ok");
  }
}

async function initPopup() {
  const data = await chrome.storage.local.get(["extSettings", "autoRunState"]);
  const s = data.extSettings || {};

  el.regReceiptInput.value = s.regReceipt !== undefined ? s.regReceipt : "1050111533128";
  el.emsReceiptInput.value = s.emsReceipt !== undefined ? s.emsReceipt : "1050111533112";
  el.tagInput.value = s.tag !== undefined ? s.tag : "TLT";
  el.templateSelect.value =
    s.template && (s.template === "custom" || TEMPLATE_PATTERNS[s.template]) ? s.template : "intl";
  el.customNameInput.value = s.customName || "";

  const d = getDefaultReceiptDate();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  el.receiptDateInput.value = `${yyyy}-${mm}-${dd}`;

  updateUI();
  if (data.autoRunState) {
    renderRunState(data.autoRunState);
  }

  [
    el.regReceiptInput,
    el.emsReceiptInput,
    el.tagInput,
    el.receiptDateInput,
    el.templateSelect,
    el.customNameInput,
  ].forEach((node) => {
    node.addEventListener("input", updateUI);
    node.addEventListener("change", updateUI);
  });

  el.pillButtons.forEach((btn) => {
    btn.addEventListener("click", () => {
      el.tagInput.value = btn.dataset.tag || "";
      updateUI();
    });
  });

  el.btnOpenWeb.addEventListener("click", () => {
    chrome.tabs.create({ url: DASHBOARD_URL, active: true });
  });

  el.btnStart.addEventListener("click", async () => {
    const steps = buildSteps();
    if (steps.length === 0) {
      renderRunState({
        running: false,
        isError: true,
        statusText: "❌ กรุณากรอกเลขใบรับเงินอย่างน้อย 1 ช่อง",
      });
      return;
    }

    el.btnStart.disabled = true;
    el.statusBox.classList.remove("is-error", "is-ok");
    el.statusBox.textContent = "กำลังเริ่มทำงานบนหน้าเว็บไปรษณีย์ไทย...";

    try {
      const response = await chrome.runtime.sendMessage({
        type: "START_AUTO_DOWNLOAD",
        payload: { steps },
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
  });
}

document.addEventListener("DOMContentLoaded", initPopup);
