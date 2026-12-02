/* Runs in page MAIN world to capture Excel Blobs created during automated export */

(() => {
  if (window.__thpPageCaptureInstalled) return;
  window.__thpPageCaptureInstalled = true;

  let armed = false;

  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    const chunkSize = 0x8000;
    let binary = "";
    for (let i = 0; i < bytes.length; i += chunkSize) {
      const slice = bytes.subarray(i, i + chunkSize);
      binary += String.fromCharCode.apply(null, slice);
    }
    return btoa(binary);
  }

  window.addEventListener("message", (event) => {
    if (event.source !== window || !event.data) return;
    if (event.data.type === "THP_ARM_CAPTURE") {
      armed = Boolean(event.data.armed);
    }
  });

  const origCreateObjectURL = URL.createObjectURL.bind(URL);
  URL.createObjectURL = function (obj) {
    const url = origCreateObjectURL(obj);
    if (armed && obj instanceof Blob) {
      armed = false;
      obj
        .arrayBuffer()
        .then((buf) => {
          const base64 = arrayBufferToBase64(buf);
          window.postMessage(
            { source: "THP_PAGE_CAPTURE", ok: true, base64, size: buf.byteLength },
            "*"
          );
        })
        .catch((err) => {
          window.postMessage(
            { source: "THP_PAGE_CAPTURE", ok: false, error: err?.message || String(err) },
            "*"
          );
        });
    }
    return url;
  };
})();
