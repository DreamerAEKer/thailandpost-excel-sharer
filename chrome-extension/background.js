/* Background service worker for sequential Excel export and clean file naming */

const DASHBOARD_URL = "https://track.thailandpost.co.th/dashboard";

let isAutoRunning = false;
let pendingFilename = null;
let currentDownloadId = null;
let downloadResolver = null;

async function setRunState(patch) {
  const prev = (await chrome.storage.local.get("autoRunState")).autoRunState || {};
  const next = { ...prev, ...patch, updatedAt: Date.now() };
  await chrome.storage.local.set({ autoRunState: next });
}

function getExtensionFromPath(filename) {
  const idx = (filename || "").lastIndexOf(".");
  if (idx === -1) return ".xlsx";
  const ext = filename.slice(idx).toLowerCase();
  return [".xlsx", ".xls", ".xlsm", ".csv"].includes(ext) ? ext : ".xlsx";
}

chrome.downloads.onDeterminingFilename.addListener((item, suggest) => {
  if (!isAutoRunning || !pendingFilename) {
    return false;
  }
  const actualExt = getExtensionFromPath(item.filename);
  const desiredBase = pendingFilename.replace(/\.(xlsx|xls|xlsm|csv)$/i, "");
  const finalName = `${desiredBase}${actualExt}`;
  currentDownloadId = item.id;
  suggest({ filename: finalName, conflictAction: "uniquify" });
  return false;
});

chrome.downloads.onCreated.addListener((item) => {
  if (isAutoRunning && currentDownloadId === null) {
    currentDownloadId = item.id;
  }
});

chrome.downloads.onChanged.addListener((delta) => {
  if (!isAutoRunning || !downloadResolver) return;
  if (currentDownloadId !== null && delta.id !== currentDownloadId) return;
  if (delta.state && (delta.state.current === "complete" || delta.state.current === "interrupted")) {
    const resolve = downloadResolver;
    downloadResolver = null;
    resolve(delta.state.current);
  }
});

function waitForDownloadComplete(timeoutMs = 25000) {
  return new Promise((resolve) => {
    const timer = setTimeout(() => {
      if (downloadResolver) {
        downloadResolver = null;
        resolve("timeout");
      }
    }, timeoutMs);

    downloadResolver = (state) => {
      clearTimeout(timer);
      resolve(state);
    };
  });
}

async function ensureContentScript(tabId) {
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
  if (steps.length === 0) {
    return { ok: false, error: "กรุณากรอกเลขใบรับเงินอย่างน้อย 1 ช่อง" };
  }

  const tab = await findThailandPostTab();
  if (!tab) {
    await chrome.tabs.create({ url: DASHBOARD_URL, active: true });
    const msg = "เปิดหน้าเว็บไปรษณีย์ไทยให้แล้ว — กรุณาล็อกอิน (หากยังไม่ได้เข้า) แล้วกดปุ่มเริ่มใหม่อีกครั้ง";
    await setRunState({ running: false, isError: false, statusText: msg, completedFiles: [] });
    return { ok: false, error: msg };
  }

  if ((tab.url || "").toLowerCase().includes("/login")) {
    const msg = "กรุณาล็อกอินในหน้าเว็บไปรษณีย์ไทยก่อน แล้วกดปุ่มเริ่มใหม่อีกครั้ง";
    await setRunState({ running: false, isError: true, statusText: msg, completedFiles: [] });
    return { ok: false, error: msg };
  }

  isAutoRunning = true;
  const completedFiles = [];

  try {
    await ensureContentScript(tab.id);

    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      await setRunState({
        running: true,
        isError: false,
        statusText: `(${i + 1}/${steps.length}) กำลังค้นหาและดาวน์โหลด [${step.label}] เลขที่ ${step.receiptNo}...`,
        completedFiles,
      });

      pendingFilename = step.filename;
      currentDownloadId = null;
      const downloadPromise = waitForDownloadComplete(25000);

      const res = await chrome.tabs.sendMessage(tab.id, {
        type: "RUN_SEARCH_AND_EXPORT",
        receiptNo: step.receiptNo,
        stepLabel: step.label,
      });

      if (!res || !res.ok) {
        const errText = res?.error || `ดึงไฟล์ [${step.label}] ไม่สำเร็จ`;
        await setRunState({
          running: false,
          isError: true,
          statusText: `❌ ${errText}`,
          completedFiles,
        });
        return { ok: false, error: errText };
      }

      const dlState = await downloadPromise;
      if (dlState === "interrupted") {
        const errText = `การดาวน์โหลดไฟล์ [${step.label}] ถูกยกเลิก`;
        await setRunState({
          running: false,
          isError: true,
          statusText: `❌ ${errText}`,
          completedFiles,
        });
        return { ok: false, error: errText };
      }

      completedFiles.push(step.filename);
      pendingFilename = null;
      currentDownloadId = null;
    }

    const doneText =
      completedFiles.length === 2
        ? `✅ ดาวน์โหลดครบ 2 ไฟล์แล้ว!\n• ${completedFiles[0]}\n• ${completedFiles[1]}\nกดปุ่ม 2 ในโปรแกรมคอม (run.bat) เพื่อรวมเป็นไฟล์เดียวและส่ง LINE ได้เลย`
        : `✅ ดาวน์โหลดสำเร็จ: ${completedFiles[0]}\nพร้อมส่ง LINE หรือเปิดรวม/ตรวจสถานะในโปรแกรมได้ทันที`;

    await setRunState({
      running: false,
      isError: false,
      statusText: doneText,
      completedFiles,
    });
    return { ok: true, completedFiles };
  } catch (err) {
    const errText = err?.message || String(err);
    await setRunState({
      running: false,
      isError: true,
      statusText: `❌ เกิดข้อผิดพลาด: ${errText}`,
      completedFiles,
    });
    return { ok: false, error: errText };
  } finally {
    isAutoRunning = false;
    pendingFilename = null;
    currentDownloadId = null;
    downloadResolver = null;
  }
}

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (!message || message.type !== "START_AUTO_DOWNLOAD") return false;
  handleAutoDownload(message.payload)
    .then((res) => sendResponse(res))
    .catch((err) => sendResponse({ ok: false, error: err?.message || String(err) }));
  return true;
});
