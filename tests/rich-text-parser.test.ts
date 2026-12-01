import { describe, it, expect, beforeEach } from "vitest";
import { JSDOM } from "jsdom";
import katex from "katex";
import { extractMessagesFromTurn } from "../src/dom/message-extractor";
import { detectTurnElements, extractConversationTitle } from "../src/dom/dom-detector";

function katexSpan(latex: string, displayMode: boolean): string {
  return katex.renderToString(latex, { displayMode, throwOnError: false });
}

describe("ChatGPT DOM rich-text parser", () => {
  let dom: JSDOM;

  beforeEach(() => {
    dom = new JSDOM("<!DOCTYPE html><html><head><title>Quantum & Calculus Notes - ChatGPT</title></head><body><main></main></body></html>", {
      url: "https://chatgpt.com/c/abc123",
    });
    // Expose Node globals needed by parser
    (globalThis as Record<string, unknown>).Node = dom.window.Node;
  });

  it("extracts title from document.title or sidebar", () => {
    expect(extractConversationTitle(dom.window.document)).toBe("Quantum & Calculus Notes");
  });

  it("parses user prompt with uploaded image, raw LaTeX, and currency safely", () => {
    const doc = dom.window.document;
    const main = doc.querySelector("main")!;
    main.innerHTML = `
      <article data-testid="conversation-turn-1">
        <div data-message-author-role="user" data-message-id="u-1">
          <button type="button"><img src="data:image/png;base64,iVBORw0KGgo=" alt="Uploaded diagram" width="400" height="300" /></button>
          <div class="whitespace-pre-wrap">Please solve $x^2 - 5x + 6 = 0$ and compare $50 vs $100 budgets.
Also explain:
$$\\int_0^1 x^2\\,dx$$</div>
        </div>
        <button data-testid="copy-turn-action-button">Copy</button>
      </article>
    `;

    const { turns } = detectTurnElements(doc);
    expect(turns).toHaveLength(1);
    const msgs = extractMessagesFromTurn(turns[0].element, turns[0].turnIndex, turns[0].turnKey);
    expect(msgs).toHaveLength(1);
    const msg = msgs[0];
    expect(msg.role).toBe("user");
    expect(msg.blocks[0].type).toBe("image");
    const p1 = msg.blocks[1];
    expect(p1.type).toBe("paragraph");
    if (p1.type === "paragraph") {
      // First math expression detected as inlineMath
      expect(p1.children.some((c) => c.type === "inlineMath" && c.latex.includes("x^2 - 5x + 6 = 0"))).toBe(true);
      // Currency "$50 vs $100" stays plain text, NOT converted to inlineMath
      const fullText = p1.children.filter((c) => c.type === "text").map((c) => c.text).join("");
      expect(fullText).toContain("$50");
      expect(fullText).toContain("$100");
    }
    expect(msg.blocks.some((b) => b.type === "math" && b.latex.includes("\\int_0^1"))).toBe(true);
  });

  it("parses assistant markdown with headings, nested lists, code blocks (stripping Copy UI), KaTeX math, tables, and Unicode/emojis without duplicating .katex-html", () => {
    const doc = dom.window.document;
    const main = doc.querySelector("main")!;
    const inlineKatex = katexSpan(String.raw`\alpha^2 + \beta^2 = \gamma^2`, false);
    const displayKatex = katexSpan(String.raw`x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}`, true);

    main.innerHTML = `
      <article data-testid="conversation-turn-2">
        <div data-message-author-role="assistant" data-message-id="a-2">
          <div class="markdown prose">
            <h1>Main Derivation</h1>
            <p>Consider the identity ${inlineKatex} with <strong>bold</strong>, <em>italic</em>, <u>underlined</u>, <del>strike</del>, and <code>inline_fn()</code> 🚀.</p>
            ${displayKatex}
            <h2>Steps</h2>
            <ol start="3">
              <li>First step
                <ul>
                  <li>Nested bullet A</li>
                  <li>Nested bullet B</li>
                </ul>
              </li>
              <li>Second step with <a href="https://example.com/paper">reference link</a></li>
            </ol>
            <blockquote><p>Important note with café &amp; ∑ symbols.</p></blockquote>
            <pre><div><div>python</div><button>Copy code</button><button>Edit</button></div><code class="language-python">def quad(a, b, c):\n\treturn (-b + (b**2 - 4*a*c)**0.5) / (2*a)\n</code></pre>
            <table>
              <thead>
                <tr><th>Variable</th><th style="text-align:right">Value</th></tr>
              </thead>
              <tbody>
                <tr><td><strong>Alpha</strong></td><td style="text-align:right">${katexSpan(String.raw`\frac{1}{2}`, false)}</td></tr>
              </tbody>
            </table>
            <figure>
              <img src="https://files.oaiusercontent.com/sample.png" alt="Generated Plot" width="640" height="480" />
              <figcaption>Figure 1: Solution curve</figcaption>
            </figure>
          </div>
        </div>
        <div class="actions">
          <button data-testid="copy-turn-action-button">Copy</button>
          <button data-testid="good-response-turn-action-button">Good</button>
        </div>
      </article>
    `;

    const { turns } = detectTurnElements(doc);
    const msgs = extractMessagesFromTurn(turns[0].element, turns[0].turnIndex, turns[0].turnKey);
    expect(msgs).toHaveLength(1);
    const blocks = msgs[0].blocks;

    expect(blocks[0]).toMatchObject({ type: "heading", level: 1 });
    expect(blocks[1].type).toBe("paragraph");
    if (blocks[1].type === "paragraph") {
      expect(blocks[1].children.some((c) => c.type === "inlineMath")).toBe(true);
      const rawText = blocks[1].children.filter((c) => c.type === "text").map((c) => c.text).join("");
      expect(rawText).toContain("🚀");
      // Ensure .katex-html didn't leak duplicated text
      expect(rawText).not.toContain("α2");
    }

    expect(blocks[2]).toMatchObject({ type: "math" });
    expect(blocks[3]).toMatchObject({ type: "heading", level: 2 });

    const listBlock = blocks[4];
    expect(listBlock.type).toBe("list");
    if (listBlock.type === "list") {
      expect(listBlock.ordered).toBe(true);
      expect(listBlock.start).toBe(3);
      expect(listBlock.items).toHaveLength(2);
      expect(listBlock.items[0].blocks.some((b) => b.type === "list" && !b.ordered)).toBe(true);
    }

    expect(blocks[5].type).toBe("blockquote");

    const codeBlock = blocks[6];
    expect(codeBlock.type).toBe("code");
    if (codeBlock.type === "code") {
      expect(codeBlock.language).toBe("python");
      expect(codeBlock.code).toContain("\treturn (-b");
      expect(codeBlock.code).not.toContain("Copy code");
    }

    const tableBlock = blocks[7];
    expect(tableBlock.type).toBe("table");
    if (tableBlock.type === "table") {
      expect(tableBlock.rows).toHaveLength(2);
      expect(tableBlock.rows[0].isHeader).toBe(true);
      expect(tableBlock.rows[1].cells[1].alignment).toBe("right");
    }

    const imgBlock = blocks[8];
    expect(imgBlock).toMatchObject({
      type: "image",
      src: "https://files.oaiusercontent.com/sample.png",
      caption: "Figure 1: Solution curve",
    });
  });

  it("detects modern ChatGPT data-turn / data-turn-id elements and Writing ProseMirror blocks while ignoring composer #prompt-textarea", () => {
    const doc = dom.window.document;
    doc.body.innerHTML = `
      <nav><a href="/c/abc123" aria-current="page">Write ChatGPT Exporter Prompt</a></nav>
      <div class="thread-root">
        <article data-turn-id="t-1" data-turn="user">
          <div class="whitespace-pre-wrap">Write a detailed plan.</div>
        </article>
        <article data-turn-id="t-2" data-turn="assistant">
          <div class="writing-card">
            <div class="ProseMirror">
              <h3>13. Development Workflow</h3>
              <ol>
                <li>Inspect DOM</li>
                <li>Build extension</li>
              </ol>
            </div>
          </div>
        </article>
      </div>
      <form>
        <div id="prompt-textarea" class="ProseMirror" contenteditable="true"><p>Ask ChatGPT</p></div>
      </form>
    `;

    const { turns, strategy } = detectTurnElements(doc);
    expect(strategy).toBe("data-turn");
    expect(turns).toHaveLength(2);
    expect(turns[0].role).toBe("user");
    expect(turns[1].role).toBe("assistant");

    const msg2 = extractMessagesFromTurn(turns[1].element, turns[1].turnIndex, turns[1].turnKey);
    expect(msg2).toHaveLength(1);
    expect(msg2[0].blocks[0]).toMatchObject({ type: "heading", level: 3 });
    expect(msg2[0].blocks[1]).toMatchObject({ type: "list", ordered: true });
  });

  it("detects standalone Writing ProseMirror block when turn attributes are absent and excludes composer", () => {
    const doc = dom.window.document;
    doc.body.innerHTML = `
      <div class="canvas-panel">
        <div class="ProseMirror">
          <h2>14. Final Deliverables</h2>
          <ul><li>Complete extension source code</li></ul>
        </div>
      </div>
      <form>
        <div id="prompt-textarea" class="ProseMirror" contenteditable="true"><p>Draft</p></div>
      </form>
    `;

    const { turns, strategy } = detectTurnElements(doc);
    expect(strategy).toBe("writing-block");
    expect(turns).toHaveLength(1);
    const msgs = extractMessagesFromTurn(turns[0].element, turns[0].turnIndex, turns[0].turnKey);
    expect(msgs).toHaveLength(1);
    expect(msgs[0].blocks[0]).toMatchObject({ type: "heading", level: 2 });
  });
});
