import { describe, it, expect, beforeEach } from "vitest";
import { JSDOM } from "jsdom";
import {
  extractFullConversation,
  extractSingleMessageDocument,
} from "../src/dom/conversation-extractor";

describe("Conversation extractor & virtualization handling", () => {
  let dom: JSDOM;

  beforeEach(() => {
    dom = new JSDOM("<!DOCTYPE html><html><head><title>Long Chat - ChatGPT</title></head><body><main><div id='scroll-box'></div></main></body></html>", {
      url: "https://chatgpt.com/c/virt-test",
    });
    (globalThis as Record<string, unknown>).Node = dom.window.Node;
  });

  it("collects virtualized turns across scroll steps in exact chronological order without duplicates and restores scrollTop", async () => {
    const doc = dom.window.document;
    const scrollBox = doc.getElementById("scroll-box") as HTMLElement;

    const makeTurnHtml = (n: number, role: "user" | "assistant", text: string) => `
      <article data-testid="conversation-turn-${n}">
        <div data-message-author-role="${role}" data-message-id="m-${n}">
          <div class="${role === "user" ? "whitespace-pre-wrap" : "markdown prose"}">${role === "user" ? text : `<p>${text}</p>`}</div>
        </div>
      </article>
    `;

    // Simulate a virtualized container where only turns near scrollTop are mounted
    let currentScrollTop = 900;
    const renderForScroll = (top: number) => {
      if (top < 400) {
        scrollBox.innerHTML =
          makeTurnHtml(1, "user", "Prompt 1") +
          makeTurnHtml(2, "assistant", "Answer 1");
      } else if (top < 900) {
        scrollBox.innerHTML =
          makeTurnHtml(2, "assistant", "Answer 1") +
          makeTurnHtml(3, "user", "Prompt 2") +
          makeTurnHtml(4, "assistant", "Answer 2");
      } else {
        scrollBox.innerHTML =
          makeTurnHtml(4, "assistant", "Answer 2") +
          makeTurnHtml(5, "user", "Prompt 3") +
          makeTurnHtml(6, "assistant", "Answer 3");
      }
    };

    Object.defineProperty(scrollBox, "scrollHeight", { get: () => 1800 });
    Object.defineProperty(scrollBox, "clientHeight", { get: () => 500 });
    Object.defineProperty(scrollBox, "scrollTop", {
      get: () => currentScrollTop,
      set: (val: number) => {
        currentScrollTop = val;
        renderForScroll(val);
      },
    });
    dom.window.getComputedStyle = () => ({ overflowY: "auto" } as CSSStyleDeclaration);
    (globalThis as Record<string, unknown>).window = dom.window;

    renderForScroll(currentScrollTop);

    const result = await extractFullConversation({ doc, scrollSettleMs: 0 });

    expect(result.title).toBe("Long Chat");
    expect(result.messages).toHaveLength(6);
    expect(result.messages.map((m) => m.turnIndex)).toEqual([1, 2, 3, 4, 5, 6]);
    expect(result.messages.map((m) => m.role)).toEqual([
      "user",
      "assistant",
      "user",
      "assistant",
      "user",
      "assistant",
    ]);
    // Original scrollTop restored
    expect(currentScrollTop).toBe(900);
  });

  it("extracts a single user or assistant message cleanly", () => {
    const doc = dom.window.document;
    const scrollBox = doc.getElementById("scroll-box")!;
    scrollBox.innerHTML = `
      <article data-testid="conversation-turn-7">
        <div data-message-author-role="user" data-message-id="u-7">
          <div class="whitespace-pre-wrap">Single message test</div>
        </div>
      </article>
    `;
    const turnEl = doc.querySelector<HTMLElement>('[data-testid="conversation-turn-7"]')!;
    const single = extractSingleMessageDocument(turnEl, 7, "conversation-turn-7", doc);
    expect(single.messages).toHaveLength(1);
    expect(single.messages[0].role).toBe("user");
  });
});
