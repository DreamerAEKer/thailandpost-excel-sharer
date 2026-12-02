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
    return candidates.find(
      (el) => isVisible(el) && (el.textContent || "").includes("ติดตามด้วยใบรับเงิน")
    ) || null;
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

    // Prefer input with receipt-related placeholder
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

    // Otherwise pick the topmost visible input (the search-by-receipt input sits above the filter box)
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

    // Pick deepest element (fewest children, smallest area)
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

  function getResultsSignature() {
    const bodyText = document.body ? document.body.innerText || "" : "";
    const countMatch = bodyText.match(/รายการค้นหา\s+\d+\s+รายการ/);
    const codeMatch = bodyText.match(/[A-Z]{2}\d{9}TH/);
    const countStr = countMatch ? countMatch[0] : "";
    const codeStr = codeMatch ? codeMatch[0] : "";
    return `${countStr}|${codeStr}`;
  }

  function isLoadingVisible() {
    const loaders = document.querySelectorAll(
      ".loading, .spinner, .el-loading-mask, [aria-busy='true']"
    );
    for (const el of loaders) {
      if (isVisible(el)) return true;
    }
    return false;
  }

  async function runSearchAndExport(receiptNo) {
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

    const prevSig = getResultsSignature();

    input.focus();
    setNativeInputValue(input, "");
    await sleep(80);
    setNativeInputValue(input, receiptNo);
    await sleep(150);

    const searchBtn = findSearchButton();
    if (!searchBtn) {
      return { ok: false, error: "ไม่พบปุ่ม 'ค้นหา' บนหน้าเว็บ" };
    }

    searchBtn.click();

    // Wait for results to update / settle and Excel button to become visible
    const deadline = Date.now() + 20000;
    let settledAfterClick = false;
    let excelBtn = null;

    await sleep(900);
    while (Date.now() < deadline) {
      const loading = isLoadingVisible();
      const curSig = getResultsSignature();
      const cand = findExcelButton();

      if (!loading && cand) {
        if (curSig !== prevSig || Date.now() > deadline - 17500) {
          excelBtn = cand;
          settledAfterClick = true;
          break;
        }
      }
      await sleep(300);
    }

    if (!settledAfterClick || !excelBtn) {
      excelBtn = findExcelButton();
    }

    if (!excelBtn) {
      return {
        ok: false,
        error: `ไม่พบปุ่ม Excel หลังค้นหาเลขที่ ${receiptNo} (กรุณาตรวจสอบเลขที่ใบรับเงิน)`,
      };
    }

    excelBtn.click();
    return { ok: true };
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (!message || !message.type) return false;

    if (message.type === "PING") {
      sendResponse({ ok: true, url: location.href });
      return false;
    }

    if (message.type === "RUN_SEARCH_AND_EXPORT") {
      runSearchAndExport(message.receiptNo)
        .then((res) => sendResponse(res))
        .catch((err) => sendResponse({ ok: false, error: err?.message || String(err) }));
      return true;
    }

    return false;
  });
}
