import { describe, it, expect } from "vitest";
import { JSDOM } from "jsdom";
import katex from "katex";
import JSZip from "jszip";
import fs from "fs";
import path from "path";
import { extractFullConversation } from "../src/dom/conversation-extractor";
import { generateDocxBytes } from "../src/converters/docx-generator";
import { tryConvertMathToTableBlock } from "../src/converters/mathml-to-omml";
import { DEFAULT_EXPORT_SETTINGS } from "../src/types/settings";

function katexBlock(tex: string): string {
  return katex.renderToString(tex, { displayMode: true, throwOnError: false });
}

describe("Table conversion & LaTeX array table regression tests", () => {
  it("preserves HTML tables (3-column, bold/italic, mixed LaTeX, long wrapping text) and converts bordered LaTeX array tables into genuine Word tables with OMML math", async () => {
    const statArrayTex = String.raw`\begin{array}{|l|c|c|c|c|c|}
\hline
\text{Distribution} & \mathbb{E}[X] & \text{Var}(X) & \text{PDF} & \text{Support} & \text{Parameters} \\
\hline
\text{Normal} & \mu & \sigma^2 & \frac{1}{\sqrt{2\pi\sigma^2}} e^{-\frac{(x-\mu)^2}{2\sigma^2}} & \mathbb{R} & \mu, \sigma > 0 \\
\hline
\text{Exponential} & \frac{1}{\lambda} & \frac{1}{\lambda^2} & \lambda e^{-\lambda x} & [0, \infty) & \lambda > 0 \\
\hline
\text{Uniform} & \frac{a+b}{2} & \frac{(b-a)^2}{12} & \frac{1}{b-a} & [a, b] & a < b \\
\hline
\text{Poisson} & \lambda & \lambda & \frac{\lambda^k e^{-\lambda}}{k!} & \mathbb{N}_0 & \lambda > 0 \\
\hline
\end{array}`;

    const stressArrayTex = String.raw`\begin{array}{|c|c|c|c|}
\hline
\text{Index} & \text{Integral} & \text{Series} & \text{Matrix expression} \\
\hline
1 & \int_0^\infty x^{a-1} e^{-bx}\,dx & \sum_{n=1}^\infty \frac{1}{n^s} & \begin{pmatrix} a & b \\ c & d \end{pmatrix} \\
\hline
2 & \int_0^1 \frac{\ln x}{1+x^2}\,dx & \sum_{n=0}^N (-1)^n \binom{N}{n} & \begin{pmatrix} 1 & 0 & 0 \\ 0 & 1 & 0 \\ 0 & 0 & 1 \end{pmatrix} \\
\hline
3 & \oint_\Gamma \frac{f(z)}{(z-z_0)^2}\,dz & \prod_{k=1}^n \left(1 + \frac{1}{k^2}\right) & \begin{pmatrix} \lambda_1 & 0 & 0 \\ 0 & \lambda_2 & 0 \\ 0 & 0 & \lambda_3 \end{pmatrix} \\
\hline
4 & \iiint_\Omega \nabla \cdot \mathbf{F}\,dV & \lim_{n\to\infty}\left(1 + \frac{x}{n}\right)^n & \begin{pmatrix} a_{11} & a_{12} & \cdots \\ a_{21} & a_{22} & \cdots \\ \vdots & \vdots & \ddots \end{pmatrix} \\
\hline
\end{array}`;

    const dom = new JSDOM(
      `<!DOCTYPE html>
      <html>
        <head><title>Table Regression Suite - ChatGPT</title></head>
        <body>
          <main>
            <article data-testid="conversation-turn-1">
              <div data-message-author-role="assistant" data-message-id="a-1">
                <div class="markdown prose">
                  <h2>1. Simple 3-Column HTML Table with Bold, Italic &amp; Wrapping</h2>
                  <table>
                    <thead>
                      <tr>
                        <th>Feature</th>
                        <th style="text-align:center">Equation</th>
                        <th style="text-align:right">Detailed Description</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td><strong>Quadratic</strong></td>
                        <td style="text-align:center">${katex.renderToString(String.raw`\frac{-b\pm\sqrt{b^2-4ac}}{2a}`, { displayMode: false })}</td>
                        <td style="text-align:right"><em>Standard closed-form solution</em> for second-degree polynomials with real or complex roots that wraps cleanly across lines inside the cell.</td>
                      </tr>
                      <tr>
                        <td><strong>Gaussian</strong></td>
                        <td style="text-align:center">${katex.renderToString(String.raw`\int_{-\infty}^{\infty} e^{-x^2}\,dx = \sqrt{\pi}`, { displayMode: false })}</td>
                        <td style="text-align:right">Improper integral evaluated via polar coordinates and Jacobian transformation.</td>
                      </tr>
                    </tbody>
                  </table>

                  <h2>7. Large statistical comparison table</h2>
                  ${katexBlock(statArrayTex)}

                  <h2>8. Ultimate table stress test</h2>
                  ${katexBlock(stressArrayTex)}
                </div>
              </div>
            </article>
          </main>
        </body>
      </html>`,
      { url: "https://chatgpt.com/c/table-test" },
    );

    (globalThis as Record<string, unknown>).Node = dom.window.Node;

    // Non-bordered matrices & aligned equations must NOT be converted to TableBlock
    expect(tryConvertMathToTableBlock({ type: "math", latex: String.raw`\begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}` })).toBeNull();
    expect(tryConvertMathToTableBlock({ type: "math", latex: String.raw`\begin{aligned} a &= b \\ c &= d \end{aligned}` })).toBeNull();

    const conv = await extractFullConversation({ doc: dom.window.document, scrollSettleMs: 0 });
    const bytes = await generateDocxBytes(conv, DEFAULT_EXPORT_SETTINGS);

    const zip = await JSZip.loadAsync(bytes);
    const docXml = await zip.file("word/document.xml")!.async("string");

    // Must contain 3 genuine Word <w:tbl> tables (1 HTML + 2 bordered LaTeX array tables)
    const tblCount = (docXml.match(/<w:tbl>/g) ?? []).length;
    expect(tblCount).toBe(3);

    // Must contain cell borders and native OMML math inside table cells
    expect(docXml).toContain("<w:tcBorders>");
    expect(docXml).toContain("<m:oMath");
    expect(docXml).toContain("Distribution");
    expect(docXml).toContain("Exponential");
    expect(docXml).toContain("Matrix expression");
    expect(docXml).toContain("Standard closed-form solution");

    const scratchDir =
      "C:\\Users\\Admin\\.gemini\\antigravity\\brain\\563a3cc7-1ce2-40ab-90e8-18518abcbab7\\scratch";
    fs.writeFileSync(path.join(scratchDir, "table_regression_test.docx"), bytes);
  });

  it("scales long equations inside table cells without shrinking short ones", async () => {
    const html = `<!doctype html><html><head><title>Wide Derivative Table</title></head><body><main>
      <div data-message-author-role="assistant">
        <div class="markdown">
          <table>
            <thead>
              <tr><th>Function</th><th>First Derivative</th><th>Second Derivative (Long)</th></tr>
            </thead>
            <tbody>
              <tr>
                <td><span class="katex"><annotation encoding="application/x-tex">g(x) = \\frac{u(x)}{v(x)}</annotation></span></td>
                <td><span class="katex"><annotation encoding="application/x-tex">g'(x) = \\frac{u'(x)v(x) - u(x)v'(x)}{[v(x)]^2}</annotation></span></td>
                <td><span class="katex"><annotation encoding="application/x-tex">g''(x) = \\frac{u''(x)[v(x)]^2 - 2u'(x)v'(x)v(x) - u(x)v''(x)v(x) + 2u(x)[v'(x)]^2}{[v(x)]^3}</annotation></span></td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </main></body></html>`;

    const dom = new JSDOM(html, { url: "https://chatgpt.com/c/wide-table" });
    const conv = await extractFullConversation({ doc: dom.window.document, scrollSettleMs: 0 });
    const bytes = await generateDocxBytes(conv, DEFAULT_EXPORT_SETTINGS);

    const zip = await JSZip.loadAsync(bytes);
    const docXml = await zip.file("word/document.xml")!.async("string");

    // Long equation (>= 90 chars) gets 7.5pt (15 half-pt) OMML sizing
    expect(docXml).toContain('<w:sz w:val="15"/>');
    // Column widths are allocated proportionally so column 3 is wider than column 1
    const gridCols = [...docXml.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]));
    expect(gridCols).toHaveLength(3);
    expect(gridCols[2]).toBeGreaterThan(gridCols[0]);
  });
});
