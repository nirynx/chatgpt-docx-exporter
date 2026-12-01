import { ExtensionRequest, ExtensionResponse } from "../types/messages";

function uint8ToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    parts.push(String.fromCharCode(...slice));
  }
  return btoa(parts.join(""));
}

export async function downloadDocxBytes(
  bytes: Uint8Array,
  filename: string,
): Promise<void> {
  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  if (typeof document !== "undefined" && typeof URL !== "undefined" && URL.createObjectURL) {
    const objectUrl = URL.createObjectURL(blob);
    try {
      const a = document.createElement("a");
      a.href = objectUrl;
      a.download = filename;
      a.style.display = "none";
      a.setAttribute("data-cgpt-docx-ui", "true");
      document.body.appendChild(a);
      a.click();
      a.remove();
      // Delay revocation so large files finish streaming to disk
      setTimeout(() => URL.revokeObjectURL(objectUrl), 60_000);
      return;
    } catch {
      URL.revokeObjectURL(objectUrl);
      // Fall through to chrome.downloads
    }
  }

  if (typeof chrome !== "undefined" && chrome.runtime?.sendMessage) {
    const dataUrl = `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${uint8ToBase64(bytes)}`;
    const req: ExtensionRequest = { type: "DOWNLOAD_DOCX", dataUrl, filename };
    const res = (await chrome.runtime.sendMessage(req)) as ExtensionResponse | undefined;
    if (!res || !res.ok) {
      throw new Error((res && !res.ok && res.error) || "Download failed");
    }
    return;
  }

  throw new Error("No supported download mechanism available");
}
