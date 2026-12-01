import { ConversationDocument, ConversationMessage, MessageRole } from "../types/ast";
import { ExporterError } from "../core/error-handler";
import {
  detectTurnElements,
  extractConversationTitle,
  findScrollContainer,
} from "./dom-detector";
import { extractMessagesFromTurn } from "./message-extractor";

export interface ExtractionProgress {
  phase: "collecting" | "images" | "generating";
  message: string;
  percent: number;
}

export type ProgressCallback = (progress: ExtractionProgress) => void;

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function nextFrame(): Promise<void> {
  if (typeof requestAnimationFrame === "undefined") {
    return Promise.resolve();
  }
  return new Promise((resolve) => requestAnimationFrame(() => resolve()));
}

async function waitForVisibleImages(root: Document, timeoutMs = 450): Promise<void> {
  const imgs = Array.from(root.querySelectorAll<HTMLImageElement>("img")).filter(
    (img) => !img.complete && img.getAttribute("src"),
  );
  if (imgs.length === 0) return;

  await Promise.race([
    Promise.all(
      imgs.map(
        (img) =>
          new Promise<void>((resolve) => {
            const done = () => resolve();
            img.addEventListener("load", done, { once: true });
            img.addEventListener("error", done, { once: true });
          }),
      ),
    ),
    sleep(timeoutMs),
  ]);
}

export interface ExtractConversationOptions {
  doc?: Document;
  onProgress?: ProgressCallback;
  scrollSettleMs?: number;
}

/**
 * Extracts the entire currently loaded conversation, performing a non-destructive
 * scroll sweep when the conversation is taller than the viewport so virtualized
 * or lazy-rendered turns and images are reliably captured in chronological order.
 */
export async function extractFullConversation(
  options: ExtractConversationOptions = {},
): Promise<ConversationDocument> {
  const doc = options.doc ?? document;
  const onProgress = options.onProgress;
  const settleMs = options.scrollSettleMs ?? 90;

  const title = extractConversationTitle(doc);
  const collected = new Map<string, ConversationMessage>();

  const harvestVisibleTurns = () => {
    const { turns } = detectTurnElements(doc);
    for (const turn of turns) {
      const extracted = extractMessagesFromTurn(
        turn.element,
        turn.turnIndex,
        turn.turnKey,
        turn.role,
      );
      for (const msg of extracted) {
        // Key by turnKey + role + sub-index so virtualized DOM re-renders don't duplicate
        const dedupKey = `${turn.turnIndex.toFixed(2)}::${msg.id}`;
        const existing = collected.get(dedupKey);
        if (!existing || msg.blocks.length >= existing.blocks.length) {
          collected.set(dedupKey, msg);
        }
      }
    }
  };

  onProgress?.({
    phase: "collecting",
    message: "Scanning conversation messages...",
    percent: 10,
  });

  harvestVisibleTurns();

  const scrollContainer = findScrollContainer(doc);
  const canScroll =
    scrollContainer &&
    scrollContainer.scrollHeight > scrollContainer.clientHeight + 40 &&
    scrollContainer.clientHeight > 0;

  if (canScroll && scrollContainer) {
    const originalScrollTop = scrollContainer.scrollTop;
    try {
      const step = Math.max(280, Math.floor(scrollContainer.clientHeight * 0.72));
      let pos = 0;

      // Scroll from top to bottom to force any virtualized/lazy turns & images to mount
      while (true) {
        const maxScroll = Math.max(0, scrollContainer.scrollHeight - scrollContainer.clientHeight);
        const target = Math.min(pos, maxScroll);
        scrollContainer.scrollTop = target;
        await nextFrame();
        if (settleMs > 0) await sleep(settleMs);
        await waitForVisibleImages(doc, 350);
        harvestVisibleTurns();

        const pct = maxScroll > 0 ? Math.min(45, 10 + Math.round((target / maxScroll) * 35)) : 45;
        onProgress?.({
          phase: "collecting",
          message: `Collected ${collected.size} messages...`,
          percent: pct,
        });

        if (target >= maxScroll) break;
        pos += step;
      }
    } finally {
      scrollContainer.scrollTop = originalScrollTop;
    }
  }

  const messages = Array.from(collected.values()).sort((a, b) => a.turnIndex - b.turnIndex);

  if (messages.length === 0) {
    throw new ExporterError(
      "NO_MESSAGES",
      "No messages found in the current ChatGPT conversation.",
    );
  }

  return {
    title,
    url: typeof window !== "undefined" ? window.location.href : "https://chatgpt.com/",
    exportedAt: new Date().toISOString(),
    messages,
  };
}

/**
 * Extracts a single message turn into a standalone ConversationDocument.
 */
export function extractSingleMessageDocument(
  turnElement: HTMLElement,
  turnIndex: number,
  turnKey: string,
  doc: Document = document,
  hintedRole?: MessageRole | "mixed",
): ConversationDocument {
  const title = extractConversationTitle(doc);
  const messages = extractMessagesFromTurn(turnElement, turnIndex, turnKey, hintedRole);

  if (messages.length === 0) {
    throw new ExporterError(
      "NO_MESSAGES",
      "Could not extract any content from the selected message.",
    );
  }

  return {
    title,
    url: typeof window !== "undefined" ? window.location.href : "https://chatgpt.com/",
    exportedAt: new Date().toISOString(),
    messages,
  };
}
