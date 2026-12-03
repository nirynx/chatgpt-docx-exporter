import { describe, it, expect } from "vitest";
import { JSDOM } from "jsdom";
import katex from "katex";
import JSZip from "jszip";
import fs from "fs";
import path from "path";
import zlib from "zlib";
import { extractFullConversation } from "../src/dom/conversation-extractor";
import { resolveAllImagesInDocument } from "../src/converters/image-extractor";
import { generateDocxBytes } from "../src/converters/docx-generator";
import { DEFAULT_EXPORT_SETTINGS, ExportSettings } from "../src/types/settings";

function makeTestPngDataUrl(width: number, height: number): string {
  const raw = Buffer.alloc(height * (1 + width * 4));
  for (let y = 0; y < height; y++) {
    const row = y * (1 + width * 4);
    raw[row] = 0;
    for (let x = 0; x < width; x++) {
      const p = row + 1 + x * 4;
      raw[p] = Math.round((x / width) * 220) + 20; // R
      raw[p + 1] = Math.round((y / height) * 180) + 40; // G
      raw[p + 2] = 200; // B
      raw[p + 3] = 255; // A
    }
  }
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const t = Buffer.from(type, "ascii");
    const combined = Buffer.concat([t, data]);
    let crc = 0xffffffff;
    for (let i = 0; i < combined.length; i++) {
      crc = crcTable[(crc ^ combined[i]) & 0xff] ^ (crc >>> 8);
    }
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE((crc ^ 0xffffffff) >>> 0, 0);
    return Buffer.concat([len, t, data, crcBuf]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const png = Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlib.deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
  return `data:image/png;base64,${png.toString("base64")}`;
}

function katexHtml(tex: string, display: boolean): string {
  return katex.renderToString(tex, { displayMode: display, throwOnError: false });
}

describe("End-to-end ChatGPT DOM to DOCX pipeline", () => {
  it("exports mixed rich content, math, tables, code, images, Unicode/emojis into valid OOXML", async () => {
    const sampleImgDataUrl = makeTestPngDataUrl(320, 180);

    const html = `
      <!DOCTYPE html>
      <html>
        <head><title>Numerical Methods &amp; Systems Guide - ChatGPT</title></head>
        <body>
          <main>
            <article data-testid="conversation-turn-1">
              <div data-message-author-role="user" data-message-id="u1">
                <time datetime="2026-11-28T10:15:00Z">10:15 AM</time>
                <button type="button"><img src="${sampleImgDataUrl}" alt="User uploaded chart" width="320" height="180" /></button>
                <div class="whitespace-pre-wrap">Explain the quadratic formula $x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}$, show Python code, a comparison table, and an integral!
Budget note: costs $50 to $100.</div>
              </div>
            </article>
            <article data-testid="conversation-turn-2">
              <div data-message-author-role="assistant" data-message-id="a1">
                <time datetime="2026-11-28T10:15:12Z">10:15 AM</time>
                <div class="markdown prose">
                  <h1>1. Mathematical Foundations</h1>
                  <p>For a quadratic equation ${katexHtml(String.raw`ax^2 + bx + c = 0`, false)} with ${katexHtml(String.raw`a \neq 0`, false)}, the roots are given by:</p>
                  ${katexHtml(String.raw`x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}`, true)}
                  <h2>1.1 Matrices, Limits, and Integrals</h2>
                  <p>Here is a matrix determinant, Gaussian integral, and piecewise function:</p>
                  ${katexHtml(String.raw`\det(A) = \begin{vmatrix} a & b \\ c & d \end{vmatrix}, \quad \int_0^\infty e^{-x^2}\,dx = \frac{\sqrt{\pi}}{2}`, true)}
                  ${katexHtml(String.raw`f(x) = \begin{cases} x^2 & \text{if } x \ge 0 \\ -x & \text{if } x < 0 \end{cases}`, true)}
                  <h3>1.2 Formatting &amp; Nested Lists</h3>
                  <p>Supports <strong>bold</strong>, <em>italic</em>, <u>underline</u>, <s>strikethrough</s>, H<sub>2</sub>O, 2<sup>10</sup>, <code>inline_var</code>, Unicode (∑, →, ≠, café, 日本語), and emojis 🧪🚀.</p>
                  <ul>
                    <li>Outer bullet item
                      <ol>
                        <li>Nested numbered one</li>
                        <li>Nested numbered two</li>
                      </ol>
                    </li>
                    <li>Second bullet with <a href="https://openai.com">OpenAI link</a></li>
                  </ul>
                  <blockquote><p>Key takeaway: Always verify numerical stability before dividing by small discriminants.</p></blockquote>
                  <hr />
                  <h2>2. Python Implementation</h2>
                  <pre><div><span>python</span><button>Copy code</button></div><code class="language-python">import math\n\ndef solve_quadratic(a: float, b: float, c: float) -> tuple:\n\t# Compute discriminant\n\td = b * b - 4 * a * c\n\treturn ((-b + math.sqrt(d)) / (2 * a), (-b - math.sqrt(d)) / (2 * a))\n</code></pre>
                  <h2>3. Performance Comparison Table</h2>
                  <table>
                    <thead>
                      <tr>
                        <th>Method</th>
                        <th style="text-align:center">Complexity</th>
                        <th style="text-align:right">Accuracy</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td><strong>Quadratic Formula</strong></td>
                        <td style="text-align:center">${katexHtml(String.raw`O(1)`, false)}</td>
                        <td style="text-align:right">Exact (analytic)</td>
                      </tr>
                      <tr>
                        <td>Newton–Raphson</td>
                        <td style="text-align:center">${katexHtml(String.raw`O(k)`, false)}</td>
                        <td style="text-align:right">Quadratic convergence</td>
                      </tr>
                    </tbody>
                  </table>
                  <figure>
                    <img src="${sampleImgDataUrl}" alt="Generated Visualization" width="320" height="180" />
                    <figcaption>Figure 1: Generated phase portrait</figcaption>
                  </figure>
                  <figure>
                    <img src="https://invalid.local/does-not-exist.png" alt="Broken external diagram" width="200" height="100" />
                  </figure>
                </div>
              </div>
            </article>
          </main>
        </body>
      </html>
    `;

    const dom = new JSDOM(html, { url: "https://chatgpt.com/c/e2e-test" });
    (globalThis as Record<string, unknown>).Node = dom.window.Node;
    (globalThis as Record<string, unknown>).window = dom.window;

    const conv = await extractFullConversation({ doc: dom.window.document, scrollSettleMs: 0 });
    expect(conv.messages).toHaveLength(2);

    await resolveAllImagesInDocument(conv);

    // Build Light theme DOCX
    const lightBytes = await generateDocxBytes(conv, DEFAULT_EXPORT_SETTINGS);
    expect(lightBytes.byteLength).toBeGreaterThan(5000);

    // Inspect OOXML inside the generated ZIP
    const zip = await JSZip.loadAsync(lightBytes);
    const docXml = await zip.file("word/document.xml")!.async("string");
    const relsXml = await zip.file("word/_rels/document.xml.rels")!.async("string");

    // Verify native Word OMML equations exist
    expect(docXml).toContain("<m:oMathPara");
    expect(docXml).toContain("<m:oMath");
    expect(docXml).not.toContain("\\frac{-b");
    expect(docXml).not.toContain("Copy code");

    // Verify assistant header has no green highlighting, shading, or green vertical bar
    expect(docXml).toContain(">Assistant<");
    expect(docXml).not.toContain("F2F9F6");
    expect(docXml).not.toContain("0F5C4D");
    expect(docXml).not.toContain("059669");
    expect(docXml).not.toContain("0F766E");

    // Verify editable Word tables exist (code block + comparison table)
    expect(docXml).toContain("<w:tbl>");
    expect(docXml).toContain("Quadratic Formula");

    // Verify images embedded & missing image placeholder present
    expect(relsXml).toContain("media/");
    expect(docXml).toContain("[Image unavailable: Broken external diagram");

    // Verify Unicode & emojis preserved
    expect(docXml).toContain("🚀");
    expect(docXml).toContain("日本語");
    expect(docXml).toContain("café");

    // Verify Dark code theme + filter settings work too
    const darkSettings: ExportSettings = {
      ...DEFAULT_EXPORT_SETTINGS,
      codeBlockTheme: "dark",
      documentStyle: "modern",
      includeUserMessages: false,
    };
    const darkBytes = await generateDocxBytes(conv, darkSettings);
    const darkZip = await JSZip.loadAsync(darkBytes);
    const darkXml = await darkZip.file("word/document.xml")!.async("string");
    expect(darkXml).toContain("1E222A"); // Dark code background hex
    expect(darkXml).not.toContain(">User<"); // User message excluded

    // Save comprehensive sample for Microsoft Word COM verification
    const scratchDir =
      "C:\\Users\\Admin\\.gemini\\antigravity\\brain\\563a3cc7-1ce2-40ab-90e8-18518abcbab7\\scratch";
    fs.writeFileSync(path.join(scratchDir, "e2e_comprehensive_light.docx"), lightBytes);
    fs.writeFileSync(path.join(scratchDir, "e2e_comprehensive_dark.docx"), darkBytes);
  });
});
