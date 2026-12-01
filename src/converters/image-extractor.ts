import { BlockNode, ConversationDocument, ImageBlock, ResolvedImageData } from "../types/ast";
import { ExtensionRequest, ExtensionResponse } from "../types/messages";
import { logWarn } from "../core/error-handler";

type SupportedDocxMime = ResolvedImageData["mimeType"];

export function detectImageMimeFromBytes(bytes: Uint8Array): string | null {
  if (bytes.length < 12) return null;

  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    return "image/png";
  }

  // JPEG: FF D8 FF
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return "image/jpeg";
  }

  // GIF: GIF87a / GIF89a
  if (
    bytes[0] === 0x47 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x38
  ) {
    return "image/gif";
  }

  // BMP: BM
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
    return "image/bmp";
  }

  // WEBP: RIFF....WEBP
  if (
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return "image/webp";
  }

  // SVG check (starts with <svg or <?xml)
  const head = new TextDecoder().decode(bytes.slice(0, 128)).trim().toLowerCase();
  if (head.startsWith("<svg") || (head.startsWith("<?xml") && head.includes("<svg"))) {
    return "image/svg+xml";
  }

  return null;
}

function isDocxNativeMime(mime: string | null): mime is SupportedDocxMime {
  return (
    mime === "image/png" ||
    mime === "image/jpeg" ||
    mime === "image/gif" ||
    mime === "image/bmp"
  );
}

function parsePngDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 24) return null;
  if (bytes[0] !== 0x89 || bytes[1] !== 0x50 || bytes[2] !== 0x4e || bytes[3] !== 0x47) {
    return null;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return {
    width: view.getUint32(16, false),
    height: view.getUint32(20, false),
  };
}

function parseJpegDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  let i = 2;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  while (i + 9 < bytes.length) {
    if (bytes[i] !== 0xff) {
      i++;
      continue;
    }
    const marker = bytes[i + 1];
    // SOF0..SOF3, SOF5..SOF7, SOF9..SOF11, SOF13..SOF15
    if (
      (marker >= 0xc0 && marker <= 0xc3) ||
      (marker >= 0xc5 && marker <= 0xc7) ||
      (marker >= 0xc9 && marker <= 0xcb) ||
      (marker >= 0xcd && marker <= 0xcf)
    ) {
      const height = view.getUint16(i + 5, false);
      const width = view.getUint16(i + 7, false);
      return { width, height };
    }
    if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      i += 2;
      continue;
    }
    const len = view.getUint16(i + 2, false);
    if (len < 2) break;
    i += 2 + len;
  }
  return null;
}

function parseGifDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 10) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return {
    width: view.getUint16(6, true),
    height: view.getUint16(8, true),
  };
}

function extractDimensionsFromBytes(
  bytes: Uint8Array,
  mime: SupportedDocxMime,
  hintW?: number,
  hintH?: number,
): { width: number; height: number } {
  let parsed: { width: number; height: number } | null = null;
  if (mime === "image/png") parsed = parsePngDimensions(bytes);
  else if (mime === "image/jpeg") parsed = parseJpegDimensions(bytes);
  else if (mime === "image/gif") parsed = parseGifDimensions(bytes);

  if (parsed && parsed.width > 0 && parsed.height > 0) {
    return parsed;
  }
  return {
    width: hintW && hintW > 0 ? hintW : 600,
    height: hintH && hintH > 0 ? hintH : 400,
  };
}

async function decodeDataUrl(dataUrl: string): Promise<{ bytes: Uint8Array; mime: string } | null> {
  const match = dataUrl.match(/^data:([^;,]+)?(?:;charset=[^;,]+)?(;base64)?,([\s\S]*)$/i);
  if (!match) return null;
  const mime = (match[1] || "application/octet-stream").toLowerCase();
  const isBase64 = Boolean(match[2]);
  const payload = match[3] ?? "";

  if (isBase64) {
    const bin = atob(payload);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
      bytes[i] = bin.charCodeAt(i);
    }
    return { bytes, mime };
  }

  const decoded = decodeURIComponent(payload);
  return { bytes: new TextEncoder().encode(decoded), mime };
}

async function transcodeBlobToPng(
  blob: Blob,
  hintW?: number,
  hintH?: number,
): Promise<{ bytes: Uint8Array; width: number; height: number }> {
  if (typeof createImageBitmap !== "undefined" && typeof OffscreenCanvas !== "undefined") {
    try {
      const bitmap = await createImageBitmap(blob);
      const w = bitmap.width || hintW || 600;
      const h = bitmap.height || hintH || 400;
      const canvas = new OffscreenCanvas(w, h);
      const ctx = canvas.getContext("2d");
      if (ctx) {
        ctx.drawImage(bitmap, 0, 0, w, h);
        bitmap.close();
        const outBlob = await canvas.convertToBlob({ type: "image/png" });
        return {
          bytes: new Uint8Array(await outBlob.arrayBuffer()),
          width: w,
          height: h,
        };
      }
      bitmap.close();
    } catch {
      // Fall through to HTMLImageElement + canvas
    }
  }

  const objectUrl = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = (e) => reject(e);
      el.src = objectUrl;
    });
    const w = img.naturalWidth || hintW || 600;
    const h = img.naturalHeight || hintH || 400;
    const canvas = document.createElement("canvas");
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("Canvas 2D context unavailable");
    ctx.drawImage(img, 0, 0, w, h);
    const outBlob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob((b) => resolve(b), "image/png"),
    );
    if (!outBlob) throw new Error("PNG encoding returned null");
    return {
      bytes: new Uint8Array(await outBlob.arrayBuffer()),
      width: w,
      height: h,
    };
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

async function captureLoadedDomImage(src: string): Promise<Blob | null> {
  if (typeof document === "undefined") return null;
  const img = Array.from(document.querySelectorAll<HTMLImageElement>("img")).find(
    (i) => (i.currentSrc || i.getAttribute("src") || i.src) === src && i.complete && i.naturalWidth > 0,
  );
  if (!img) return null;

  try {
    const canvas = document.createElement("canvas");
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;
    ctx.drawImage(img, 0, 0);
    return await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/png"));
  } catch {
    // Tainted cross-origin canvas; caller will try background fetch
    return null;
  }
}

async function fetchViaBackgroundProxy(
  url: string,
): Promise<{ bytes: Uint8Array; mimeType?: string } | null> {
  if (typeof chrome === "undefined" || !chrome.runtime?.sendMessage) {
    return null;
  }
  try {
    const req: ExtensionRequest = { type: "FETCH_IMAGE_BASE64", url };
    const res = (await chrome.runtime.sendMessage(req)) as ExtensionResponse | undefined;
    if (res && res.ok && "base64" in res && res.base64) {
      const bin = atob(res.base64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) {
        bytes[i] = bin.charCodeAt(i);
      }
      return { bytes, mimeType: res.mimeType };
    }
  } catch (err) {
    logWarn("image", `Background fetch failed for ${url}`, err);
  }
  return null;
}

async function fetchImageBytes(
  src: string,
): Promise<{ bytes: Uint8Array; contentType?: string }> {
  // 1. Data URL
  if (src.startsWith("data:")) {
    const decoded = await decodeDataUrl(src);
    if (!decoded) throw new Error("Malformed data URL");
    return { bytes: decoded.bytes, contentType: decoded.mime };
  }

  // 2. Blob URL or relative URL or same-origin authenticated URL
  if (typeof fetch !== "undefined") {
    try {
      const resp = await fetch(src, { credentials: "include" });
      if (resp.ok) {
        const buf = await resp.arrayBuffer();
        return {
          bytes: new Uint8Array(buf),
          contentType: resp.headers.get("content-type") ?? undefined,
        };
      }
    } catch {
      // Try without credentials in case CORS wildcard rejects credentials: include
      try {
        const resp = await fetch(src, { credentials: "omit" });
        if (resp.ok) {
          const buf = await resp.arrayBuffer();
          return {
            bytes: new Uint8Array(buf),
            contentType: resp.headers.get("content-type") ?? undefined,
          };
        }
      } catch {
        // Fall through to background proxy / DOM canvas
      }
    }
  }

  // 3. Background service worker fetch (bypasses CORS for permitted origins)
  if (src.startsWith("http://") || src.startsWith("https://")) {
    const proxied = await fetchViaBackgroundProxy(src);
    if (proxied) {
      return { bytes: proxied.bytes, contentType: proxied.mimeType };
    }
  }

  // 4. Last-resort DOM canvas capture if already rendered without taint
  const canvasBlob = await captureLoadedDomImage(src);
  if (canvasBlob) {
    return {
      bytes: new Uint8Array(await canvasBlob.arrayBuffer()),
      contentType: "image/png",
    };
  }

  throw new Error("Unable to retrieve image from source or browser cache");
}

export async function resolveImageBlock(
  block: ImageBlock,
  cache: Map<string, Promise<ResolvedImageData>>,
): Promise<ResolvedImageData> {
  const existing = cache.get(block.src);
  if (existing) return existing;

  const promise = (async (): Promise<ResolvedImageData> => {
    try {
      const { bytes, contentType } = await fetchImageBytes(block.src);
      const detectedMime =
        detectImageMimeFromBytes(bytes) ?? contentType?.split(";")[0]?.trim().toLowerCase() ?? null;

      if (isDocxNativeMime(detectedMime)) {
        const dims = extractDimensionsFromBytes(
          bytes,
          detectedMime,
          block.naturalWidth,
          block.naturalHeight,
        );
        return {
          bytes,
          mimeType: detectedMime,
          width: dims.width,
          height: dims.height,
          originalSrc: block.src,
        };
      }

      // Transcode WebP / AVIF / SVG / other formats to lossless PNG
      const blob = new Blob([bytes.buffer as ArrayBuffer], {
        type: detectedMime || "image/webp",
      });
      const png = await transcodeBlobToPng(blob, block.naturalWidth, block.naturalHeight);
      return {
        bytes: png.bytes,
        mimeType: "image/png",
        width: png.width,
        height: png.height,
        originalSrc: block.src,
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      logWarn("image", `Could not resolve image (${block.src.slice(0, 80)}): ${msg}`);
      return {
        bytes: new Uint8Array(),
        mimeType: "image/png",
        width: block.naturalWidth || 400,
        height: block.naturalHeight || 300,
        originalSrc: block.src,
        error: msg,
      };
    }
  })();

  cache.set(block.src, promise);
  return promise;
}

function collectImageBlocks(blocks: BlockNode[], out: ImageBlock[]): void {
  for (const b of blocks) {
    if (b.type === "image") {
      out.push(b);
    } else if (b.type === "blockquote") {
      collectImageBlocks(b.blocks, out);
    } else if (b.type === "list") {
      for (const item of b.items) {
        collectImageBlocks(item.blocks, out);
      }
    } else if (b.type === "table") {
      for (const row of b.rows) {
        for (const cell of row.cells) {
          collectImageBlocks(cell.blocks, out);
        }
      }
    }
  }
}

export async function resolveAllImagesInDocument(
  doc: ConversationDocument,
  onProgress?: (resolvedCount: number, totalCount: number) => void,
): Promise<void> {
  const imageBlocks: ImageBlock[] = [];
  for (const msg of doc.messages) {
    collectImageBlocks(msg.blocks, imageBlocks);
  }

  if (imageBlocks.length === 0) return;

  const cache = new Map<string, Promise<ResolvedImageData>>();
  let done = 0;

  // Bounded concurrency (4) to avoid spiking browser memory on image-heavy chats
  const concurrency = 4;
  let cursor = 0;

  const worker = async () => {
    while (cursor < imageBlocks.length) {
      const idx = cursor++;
      const block = imageBlocks[idx];
      block.resolvedData = await resolveImageBlock(block, cache);
      done++;
      onProgress?.(done, imageBlocks.length);
    }
  };

  await Promise.all(
    Array.from({ length: Math.min(concurrency, imageBlocks.length) }, () => worker()),
  );
}
