/* Content script for https://track.thailandpost.co.th/* */

if (!window.__thpAutoListenerAttached) {
  window.__thpAutoListenerAttached = true;

  const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

  function isVisible(el) {
    if (!el) return false;
    const style = window.getComputedStyle(el);
    if (style.display === "none" || style.visibility === "hidden" || style.opacity === "0") {
      return false;
    }
    const rect = el.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
  }

  function findTabElement() {
    const candidates = Array.from(document.querySelectorAll("button, a, div, span, li"));
    for (const el of candidates) {
      if (!isVisible(el)) continue;
      const txt = (el.textContent || "").trim();
      if (txt === "ติดตามด้วยใบรับเงิน") {
        return el;
      }
    }
    return (
      candidates.find(
        (el) => isVisible(el) && (el.textContent || "").includes("ติดตามด้วยใบรับเงิน")
      ) || null
    );
  }

  function findReceiptInput() {
    const inputs = Array.from(document.querySelectorAll("input")).filter((inp) => {
      const t = (inp.getAttribute("type") || "text").toLowerCase();
      if (["hidden", "checkbox", "radio", "submit", "button", "file"].includes(t)) {
        return false;
      }
      return isVisible(inp) && !inp.disabled && !inp.readOnly;
    });

    if (inputs.length === 0) return null;

    const byPlaceholder = inputs.find((inp) => {
      const ph = (inp.getAttribute("placeholder") || "").toLowerCase();
      return (
        ph.includes("101214128375") ||
        ph.includes("เลข") ||
        ph.includes("ใบรับเงิน") ||
        ph.includes("รหัส")
      );
    });
    if (byPlaceholder) return byPlaceholder;

    inputs.sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top);
    return inputs[0];
  }

  function findSearchButton() {
    const buttons = Array.from(document.querySelectorAll("button, [role='button']"));
    const exact = buttons.find((b) => isVisible(b) && (b.textContent || "").trim() === "ค้นหา");
    if (exact) return exact;
    return buttons.find((b) => isVisible(b) && (b.textContent || "").includes("ค้นหา")) || null;
  }

  function findExcelButton() {
    const candidates = Array.from(
      document.querySelectorAll("button, a, [role='button'], div, span, label, p")
    ).filter((el) => {
      if (!isVisible(el)) return false;
      const txt = (el.textContent || "").trim().toLowerCase();
      return txt === "excel" && !txt.includes("ผลการค้นหา");
    });

    if (candidates.length === 0) return null;

    candidates.sort((a, b) => {
      const diff = a.children.length - b.children.length;
      if (diff !== 0) return diff;
      const ra = a.getBoundingClientRect();
      const rb = b.getBoundingClientRect();
      return ra.width * ra.height - rb.width * rb.height;
    });

    const match = candidates[0];
    const parent = match.parentElement;
    if (parent && isVisible(parent)) {
      const parentTag = parent.tagName.toLowerCase();
      const parentCursor = window.getComputedStyle(parent).cursor;
      if (
        parentTag === "button" ||
        parentTag === "a" ||
        parent.getAttribute("role") === "button" ||
        parentCursor === "pointer"
      ) {
        return parent;
      }
    }
    return match;
  }

  function setNativeInputValue(input, value) {
    const proto = window.HTMLInputElement.prototype;
    const descriptor = Object.getOwnPropertyDescriptor(proto, "value");
    if (descriptor && descriptor.set) {
      descriptor.set.call(input, value);
    } else {
      input.value = value;
    }
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
    input.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true, key: "Enter" }));
  }

  function getResultsSnapshot() {
    const bodyText = document.body ? document.body.innerText || "" : "";
    const countMatch = bodyText.match(/รายการค้นหา\s+(\d+)\s+รายการ/);
    const codeMatch = bodyText.match(/[A-Z]{2}\d{9}TH/);
    return {
      countStr: countMatch ? countMatch[0] : "",
      expectedCount: countMatch ? parseInt(countMatch[1], 10) : null,
      firstCode: codeMatch ? codeMatch[0] : "",
    };
  }

  function isLoadingVisible() {
    const loaders = document.querySelectorAll(
      ".loading, .spinner, .el-loading-mask, [aria-busy='true']"
    );
    for (const el of loaders) {
      if (isVisible(el)) return true;
    }
    const textEls = document.querySelectorAll("div, span, p");
    for (const el of textEls) {
      if (!isVisible(el)) continue;
      const txt = (el.textContent || "").trim();
      if (/^(loading\s*\.{0,3}|กำลังโหลด\s*\.{0,3})$/i.test(txt)) {
        return true;
      }
    }
    return false;
  }

  function waitForCapturedBlob(timeoutMs = 25000) {
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        window.removeEventListener("message", onMsg);
        window.postMessage({ type: "THP_ARM_CAPTURE", armed: false }, "*");
        resolve({ ok: false, error: "หมดเวลารอข้อมูลไฟล์ Excel จากหน้าเว็บ" });
      }, timeoutMs);

      function onMsg(event) {
        if (event.source !== window || !event.data) return;
        if (event.data.source !== "THP_PAGE_CAPTURE") return;
        clearTimeout(timer);
        window.removeEventListener("message", onMsg);
        resolve(event.data);
      }

      window.addEventListener("message", onMsg);
    });
  }

  async function runSearchAndExport(receiptNo, stepIndex = 0) {
    const url = location.href.toLowerCase();
    if (url.includes("/login") || url.includes("/signin")) {
      return { ok: false, error: "กรุณาล็อกอินในหน้าเว็บไปรษณีย์ไทยก่อนครับ" };
    }

    const tabEl = findTabElement();
    if (!tabEl) {
      return {
        ok: false,
        error: "ไม่พบแท็บ 'ติดตามด้วยใบรับเงิน' (กรุณาเปิดหน้า Dashboard และล็อกอินก่อน)",
      };
    }

    tabEl.click();
    await sleep(450);

    const input = findReceiptInput();
    if (!input) {
      return { ok: false, error: "ไม่พบช่องกรอกเลขที่ใบรับเงินบนหน้าเว็บ" };
    }

    const prev = getResultsSnapshot();
    const hadPreviousResults = Boolean(prev.firstCode || prev.countStr);

    input.focus();
    setNativeInputValue(input, "");
    await sleep(100);
    setNativeInputValue(input, receiptNo);
    await sleep(200);

    const searchBtn = findSearchButton();
    if (!searchBtn) {
      return { ok: false, error: "ไม่พบปุ่ม 'ค้นหา' บนหน้าเว็บ" };
    }

    searchBtn.click();

    // Wait for results to update cleanly
    const deadline = Date.now() + 30000;
    let excelBtn = null;

    await sleep(1000);
    while (Date.now() < deadline) {
      const loading = isLoadingVisible();
      const cur = getResultsSnapshot();
      const cand = findExcelButton();

      if (!loading && cand) {
        if (hadPreviousResults) {
          // Wait until the first tracking code or count actually changes from previous results
          if (
            (cur.firstCode && cur.firstCode !== prev.firstCode) ||
            (cur.countStr && cur.countStr !== prev.countStr)
          ) {
            excelBtn = cand;
            break;
          }
        } else if (cur.firstCode || cur.countStr) {
          excelBtn = cand;
          break;
        }
      }
      await sleep(300);
    }

    if (!excelBtn) {
      if (isLoadingVisible()) {
        return {
          ok: false,
          error: `หน้าเว็บยังโหลดข้อมูลของใบรับเงิน ${receiptNo} ไม่เสร็จ (Loading ค้าง) กรุณารีเฟรชหน้าเว็บ (F5) แล้วลองใหม่`,
        };
      }
      if (hadPreviousResults) {
        return {
          ok: false,
          error: `ผลลัพธ์บนหน้าเว็บยังไม่เปลี่ยนจากรายการก่อนหน้าสำหรับใบรับเงิน ${receiptNo} (ป้องกันการดึงข้อมูลซ้ำ) กรุณารีเฟรชหน้าเว็บ (F5) แล้วลองใหม่`,
        };
      }
      return {
        ok: false,
        error: `ไม่พบปุ่ม Excel หลังค้นหาเลขที่ ${receiptNo} (กรุณาตรวจสอบเลขที่ใบรับเงิน)`,
      };
    }

    // Extra settle delay so SPA export state matches the newly rendered table
    await sleep(1200);
    if (isLoadingVisible()) {
      return {
        ok: false,
        error: `หน้าเว็บยังโหลดข้อมูลของใบรับเงิน ${receiptNo} ไม่เสร็จ (Loading ค้าง) กรุณารีเฟรชหน้าเว็บ (F5) แล้วลองใหม่`,
      };
    }

    const pageSnapshot = getResultsSnapshot();

    const capturePromise = waitForCapturedBlob(25000);
    window.postMessage({ type: "THP_ARM_CAPTURE", armed: true }, "*");
    await sleep(50);
    excelBtn.click();

    const captured = await capturePromise;
    window.postMessage({ type: "THP_ARM_CAPTURE", armed: false }, "*");

    if (!captured || !captured.ok || !captured.base64) {
      return {
        ok: false,
        error: captured?.error || `ไม่สามารถจับข้อมูลไฟล์ Excel ของเลขที่ ${receiptNo} ได้`,
      };
    }

    return { ok: true, base64: captured.base64, pageSnapshot };
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (!message || !message.type) return false;

    if (message.type === "PING") {
      sendResponse({ ok: true, url: location.href });
      return false;
    }

    if (message.type === "RUN_SEARCH_AND_EXPORT") {
      runSearchAndExport(message.receiptNo, message.stepIndex || 0)
        .then((res) => sendResponse(res))
        .catch((err) => sendResponse({ ok: false, error: err?.message || String(err) }));
      return true;
    }

    return false;
  });
}
