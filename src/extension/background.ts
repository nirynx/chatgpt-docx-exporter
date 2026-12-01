import { ExtensionRequest, ExtensionResponse } from "../types/messages";

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    parts.push(String.fromCharCode(...bytes.subarray(i, i + chunkSize)));
  }
  return btoa(parts.join(""));
}

chrome.runtime.onMessage.addListener(
  (
    message: ExtensionRequest,
    _sender: chrome.runtime.MessageSender,
    sendResponse: (response: ExtensionResponse) => void,
  ) => {
    if (message.type === "FETCH_IMAGE_BASE64") {
      fetch(message.url, { credentials: "include" })
        .catch(() => fetch(message.url, { credentials: "omit" }))
        .then(async (resp) => {
          if (!resp.ok) {
            throw new Error(`HTTP ${resp.status}`);
          }
          const buf = await resp.arrayBuffer();
          const mimeType = resp.headers.get("content-type")?.split(";")[0]?.trim();
          sendResponse({
            ok: true,
            base64: arrayBufferToBase64(buf),
            mimeType,
          });
        })
        .catch((err) => {
          sendResponse({
            ok: false,
            error: err instanceof Error ? err.message : String(err),
          });
        });
      return true;
    }

    if (message.type === "DOWNLOAD_DOCX") {
      chrome.downloads.download(
        {
          url: message.dataUrl,
          filename: message.filename,
          saveAs: false,
        },
        (downloadId) => {
          if (chrome.runtime.lastError) {
            sendResponse({
              ok: false,
              error: chrome.runtime.lastError.message ?? "Download failed",
            });
          } else {
            sendResponse({ ok: true, downloadId });
          }
        },
      );
      return true;
    }

    return false;
  },
);
