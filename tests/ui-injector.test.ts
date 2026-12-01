import { describe, it, expect, beforeEach, afterEach } from "vitest";
import { JSDOM } from "jsdom";
import katex from "katex";
import { detectTurnElements } from "../src/dom/dom-detector";
import { extractFullConversation } from "../src/dom/conversation-extractor";
import { ChatGptUiInjector } from "../src/extension/ui-injector";

function setupDomGlobals(dom: JSDOM): void {
  (globalThis as Record<string, unknown>).window = dom.window;
  (globalThis as Record<string, unknown>).document = dom.window.document;
  (globalThis as Record<string, unknown>).Element = dom.window.Element;
  (globalThis as Record<string, unknown>).HTMLElement = dom.window.HTMLElement;
  (globalThis as Record<string, unknown>).Node = dom.window.Node;
  (globalThis as Record<string, unknown>).MutationObserver = dom.window.MutationObserver;
}

describe("UI injector & New Chat composer isolation", () => {
  let injector: ChatGptUiInjector | null = null;

  afterEach(() => {
    injector?.stop();
    injector = null;
  });

  it("ignores composer ProseMirror and prose wrappers on a New Chat page even without #prompt-textarea or <form>", () => {
    const dom = new JSDOM(
      `<!DOCTYPE html>
      <html>
        <head><title>ChatGPT</title></head>
        <body>
          <header><button aria-label="Share">Share</button></header>
          <main>
            <div class="welcome-screen">What can I help with?</div>
            <div class="composer-shell prose">
              <textarea name="prompt-textarea" style="display:none"></textarea>
              <div class="ProseMirror" contenteditable="true">
                <p>Ask anything</p>
              </div>
              <button data-testid="send-button">Send</button>
            </div>
            <form>
              <div class="ProseMirror" contenteditable="true"><p>Draft in form</p></div>
            </form>
          </main>
        </body>
      </html>`,
      { url: "https://chatgpt.com/" },
    );
    setupDomGlobals(dom);

    const { turns, strategy } = detectTurnElements(dom.window.document);
    expect(strategy).toBe("none");
    expect(turns).toHaveLength(0);

    injector = new ChatGptUiInjector({
      onExportConversation: async () => {},
      onExportMessage: async () => {},
    });
    injector.injectAll();
    injector.injectAll();
    injector.injectAll();

    // Never injects per-message buttons into the composer
    expect(dom.window.document.querySelectorAll("[data-cgpt-docx-msg-btn]")).toHaveLength(0);
    expect(dom.window.document.querySelectorAll(".cgpt-docx-msg-corner-wrap")).toHaveLength(0);
    expect(dom.window.document.querySelector(".ProseMirror")?.textContent?.trim()).toBe("Ask anything");
  });

  it("never injects inside an editable Writing ProseMirror block and does not duplicate on repeated injectAll()", () => {
    const dom = new JSDOM(
      `<!DOCTYPE html>
      <html>
        <head><title>Writing Canvas - ChatGPT</title></head>
        <body>
          <header><button data-testid="share-chat-button">Share</button></header>
          <main>
            <div class="canvas-wrapper">
              <div class="ProseMirror" contenteditable="true">
                <h2>Document Section</h2>
                <p>Canvas content here.</p>
              </div>
            </div>
          </main>
        </body>
      </html>`,
      { url: "https://chatgpt.com/c/canvas-123" },
    );
    setupDomGlobals(dom);

    const { turns, strategy } = detectTurnElements(dom.window.document);
    expect(strategy).toBe("writing-block");
    expect(turns).toHaveLength(1);

    injector = new ChatGptUiInjector({
      onExportConversation: async () => {},
      onExportMessage: async () => {},
    });

    injector.injectAll();
    injector.injectAll();
    injector.injectAll();

    const proseMirror = dom.window.document.querySelector(".ProseMirror")!;
    // Critically: nothing injected INSIDE the contenteditable ProseMirror element
    expect(proseMirror.querySelector("[data-cgpt-docx-ui]")).toBeNull();
    expect(proseMirror.textContent).not.toContain("Export .docx");

    // Button placed cleanly OUTSIDE right after ProseMirror, exactly once
    const btns = dom.window.document.querySelectorAll("[data-cgpt-docx-msg-btn]");
    expect(btns).toHaveLength(1);
    expect(proseMirror.nextElementSibling?.classList.contains("cgpt-docx-msg-corner-wrap")).toBe(true);
  });

  it("handles standard turns cleanly without duplicating buttons across multiple injectAll passes", () => {
    const dom = new JSDOM(
      `<!DOCTYPE html>
      <html>
        <head><title>Standard Chat - ChatGPT</title></head>
        <body>
          <header><button data-testid="share-chat-button">Share</button></header>
          <main>
            <article data-testid="conversation-turn-1">
              <div data-message-author-role="user">
                <div class="whitespace-pre-wrap">Hello!</div>
              </div>
            </article>
            <article data-testid="conversation-turn-2">
              <div data-message-author-role="assistant">
                <div class="markdown prose"><p>Hi there!</p></div>
              </div>
              <div class="actions">
                <button data-testid="copy-turn-action-button">Copy</button>
              </div>
            </article>
          </main>
        </body>
      </html>`,
      { url: "https://chatgpt.com/c/std-123" },
    );
    setupDomGlobals(dom);

    injector = new ChatGptUiInjector({
      onExportConversation: async () => {},
      onExportMessage: async () => {},
    });
    injector.injectAll();
    injector.injectAll();

    expect(dom.window.document.querySelectorAll("[data-cgpt-docx-header-btn]")).toHaveLength(1);
    expect(dom.window.document.querySelectorAll("[data-cgpt-docx-msg-btn]")).toHaveLength(2);
  });

  it("detects and exports turns via thread-structure when main=2 (one hidden) and standard attributes/classes are absent", async () => {
    const integralKatex = katex.renderToString(String.raw`I = \int (3x^2 + 4x + 5)\,dx`, {
      displayMode: true,
      throwOnError: false,
    });
    const dom = new JSDOM(
      `<!DOCTYPE html>
      <html>
        <head><title>Integral solution - ChatGPT</title></head>
        <body>
          <div style="display: none">
            <nav><a>Home</a></nav>
            <main>
              <div>What can I help with?</div>
              <form><div class="ProseMirror" contenteditable="true"><p>Ask anything</p></div></form>
            </main>
          </div>
          <div>
            <nav><a href="/c/int-1" aria-current="page">Integral solution</a></nav>
            <main>
              <div id="thread">
                <div role="presentation" class="composer-parent flex flex-col">
                  <header id="page-header">
                    <span>Integral solution</span>
                    <button aria-label="Share">Share</button>
                  </header>
                  <div class="scroll-area">
                    <div class="thread-list">
                      <div class="msg-row items-end">
                        <div class="bubble" dir="auto">give an integral and its solution</div>
                      </div>
                      <div class="msg-row">
                        <div class="markdown prose">
                          <p><strong>Evaluate the following integral:</strong></p>
                          ${integralKatex}
                          <p><strong>Solution:</strong></p>
                          <p>Final Answer</p>
                        </div>
                      </div>
                    </div>
                  </div>
                  <div class="scroll-btn-wrap"><button aria-label="Scroll down">↓</button></div>
                  <div id="thread-bottom-container">
                    <form>
                      <div class="ProseMirror" contenteditable="true"><p>Ask ChatGPT</p></div>
                      <button data-testid="send-button">Send</button>
                    </form>
                  </div>
                </div>
              </div>
            </main>
          </div>
        </body>
      </html>`,
      { url: "https://chatgpt.com/c/int-1" },
    );
    setupDomGlobals(dom);

    const { turns, strategy } = detectTurnElements(dom.window.document);
    expect(strategy).toBe("thread-structure");
    expect(turns).toHaveLength(2);
    expect(turns[0].role).toBe("user");
    expect(turns[1].role).toBe("assistant");

    const conv = await extractFullConversation({ doc: dom.window.document, scrollSettleMs: 0 });
    expect(conv.title).toBe("Integral solution");
    expect(conv.messages).toHaveLength(2);
    expect(conv.messages[0].role).toBe("user");
    expect(conv.messages[1].role).toBe("assistant");
    expect(conv.messages[1].blocks.some((b) => b.type === "math")).toBe(true);

    injector = new ChatGptUiInjector({
      onExportConversation: async () => {},
      onExportMessage: async () => {},
    });
    injector.injectAll();
    expect(dom.window.document.querySelectorAll("[data-cgpt-docx-msg-btn]")).toHaveLength(2);
  });

  it("detects plain-text conversation inside .composer-parent without math/code/tables", async () => {
    const dom = new JSDOM(
      `<!DOCTYPE html>
      <html>
        <head><title>Quick Greeting - ChatGPT</title></head>
        <body>
          <main>
            <div class="composer-parent">
              <div class="thread-scroll">
                <div class="turns">
                  <div class="msg items-end"><div dir="auto">hi there</div></div>
                  <div class="msg"><div><p>Hello! How can I help you today?</p></div></div>
                </div>
              </div>
              <div class="bottom-bar">
                <form>
                  <div class="ProseMirror" contenteditable="true"><p>Ask ChatGPT</p></div>
                  <button data-testid="send-button">Send</button>
                </form>
              </div>
            </div>
          </main>
        </body>
      </html>`,
      { url: "https://chatgpt.com/c/plain-1" },
    );
    setupDomGlobals(dom);

    const { turns, strategy } = detectTurnElements(dom.window.document);
    expect(strategy).toBe("thread-structure");
    expect(turns).toHaveLength(2);
    expect(turns[0].role).toBe("user");
    expect(turns[1].role).toBe("assistant");
  });
});
