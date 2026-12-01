import temml from "temml";
import { ResolvedImageData } from "../types/ast";
import { logWarn } from "../core/error-handler";
import { normalizeLatex } from "./latex-normalizer";

/**
 * High-resolution transparent PNG fallback renderer for equations that cannot
 * be converted into OMML. Uses Chromium's native MathML rendering inside SVG
 * foreignObject at 3x scale so equations remain crisp when zooming or printing,
 * and NEVER outputs raw LaTeX text as the final equation.
 */
export async function renderEquationFallbackPng(
  latex: string,
  displayMode: boolean,
  domMathml?: string,
): Promise<ResolvedImageData | null> {
  if (typeof document === "undefined" || typeof Image === "undefined") {
    return null;
  }

  const clean = normalizeLatex(latex);
  let mathml = domMathml ?? "";
  if (!mathml && clean) {
    try {
      mathml = temml.renderToString(clean, {
        displayMode,
        xml: true,
        throwOnError: false,
      });
    } catch {
      mathml = "";
    }
  }

  if (!mathml) {
    return null;
  }

  try {
    // Measure rendered MathML dimensions offscreen in DOM
    const probe = document.createElement("div");
    probe.setAttribute("data-cgpt-docx-ui", "true");
    probe.style.cssText =
      "position:fixed;left:-99999px;top:-99999px;visibility:hidden;display:inline-block;padding:8px 12px;font-size:18px;font-family:'Cambria Math','STIX Two Math',serif;color:#111111;background:transparent;";
    probe.innerHTML = mathml;
    document.body.appendChild(probe);

    const rect = probe.getBoundingClientRect();
    const width = Math.max(40, Math.ceil(rect.width));
    const height = Math.max(24, Math.ceil(rect.height));
    probe.remove();

    const scale = 3; // 288 DPI equivalent for crisp zoom & print
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">
      <foreignObject width="100%" height="100%">
        <div xmlns="http://www.w3.org/1999/xhtml" style="margin:0;padding:8px 12px;font-size:18px;font-family:'Cambria Math','STIX Two Math',serif;color:#111111;background:transparent;display:inline-block;">
          ${mathml}
        </div>
      </foreignObject>
    </svg>`;

    const dataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
    const img = await loadHtmlImage(dataUrl);

    const canvas = document.createElement("canvas");
    canvas.width = width * scale;
    canvas.height = height * scale;
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;

    ctx.scale(scale, scale);
    ctx.clearRect(0, 0, width, height);
    ctx.drawImage(img, 0, 0, width, height);

    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob((b) => resolve(b), "image/png"),
    );
    if (!blob) return null;

    const bytes = new Uint8Array(await blob.arrayBuffer());
    return {
      bytes,
      mimeType: "image/png",
      width: Math.round(width * 0.75),
      height: Math.round(height * 0.75),
      originalSrc: "math-fallback",
    };
  } catch (err) {
    logWarn("math-fallback", "Equation PNG fallback rendering failed", err);
    return null;
  }
}

function loadHtmlImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = (e) => reject(e);
    img.src = src;
  });
}
