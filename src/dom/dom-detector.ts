import { MessageRole } from "../types/ast";

export interface DetectedTurn {
  element: HTMLElement;
  turnKey: string;
  turnIndex: number;
  role: MessageRole | "mixed";
}

export interface DomHealthReport {
  onChatGpt: boolean;
  hasThread: boolean;
  turnCount: number;
  title: string;
  strategy:
    | "conversation-turn"
    | "data-turn"
    | "message-role"
    | "article-fallback"
    | "writing-block"
    | "thread-structure"
    | "group-class"
    | "none";
  warnings: string[];
}

const TURN_CANDIDATE_SELECTOR =
  '[data-testid*="conversation-turn"], [data-turn], [data-turn-id], [data-message-author-role], [data-message-id], article';

const COMPOSER_ROOT_SELECTOR =
  '#prompt-textarea, [name="prompt-textarea"], #thread-bottom-container, [class*="thread-bottom-container"], ' +
  '[data-testid*="composer"], [data-type="unified-composer"], ' +
  '[data-testid="conversation-input-container"], [data-testid="prompt-textarea"], [data-lexical-editor], ' +
  '[class*="_prosemirror-parent"], [class*="prosemirror-parent"]';

const COMPOSER_CONTROL_SELECTOR =
  '#prompt-textarea, [name="prompt-textarea"], [data-testid="send-button"], [data-testid="stop-button"], ' +
  '[data-testid="composer-speech-button"], [data-testid*="composer"], [data-lexical-editor], ' +
  'button[aria-label*="Send prompt"], button[aria-label*="Dictate"], button[aria-label*="Voice mode"]';

const LEAF_BLOCK_TAGS = new Set([
  "p",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "ul",
  "ol",
  "pre",
  "table",
  "blockquote",
  "hr",
  "span",
  "math",
  "img",
]);

export function isChatGptHost(hostname: string = window.location.hostname): boolean {
  return (
    hostname === "chatgpt.com" ||
    hostname.endsWith(".chatgpt.com") ||
    hostname === "chat.openai.com"
  );
}

export function isEditableElement(el: Element): boolean {
  const ce = el.getAttribute("contenteditable");
  if (ce !== null && ce.toLowerCase() !== "false") return true;
  if ((el as HTMLElement).isContentEditable) return true;
  const tag = el.tagName.toLowerCase();
  return tag === "textarea" || tag === "input";
}

export function isElementHidden(el: Element): boolean {
  if (el.closest("[hidden], [inert]")) return true;
  if (el.getAttribute("aria-hidden") === "true") return true;

  const ownerWin = el.ownerDocument?.defaultView ?? (typeof window !== "undefined" ? window : null);
  if (ownerWin && typeof ownerWin.getComputedStyle === "function") {
    let cur: Element | null = el;
    while (cur && cur.nodeType === 1) {
      if (cur.getAttribute("hidden") !== null || cur.getAttribute("inert") !== null) {
        return true;
      }
      const style = ownerWin.getComputedStyle(cur);
      if (style.display === "none" || style.visibility === "hidden") {
        return true;
      }
      cur = cur.parentElement;
    }

    const elStyle = ownerWin.getComputedStyle(el);
    const body = el.ownerDocument?.body;
    if (elStyle.display !== "contents" && body && body.getBoundingClientRect().height > 0) {
      const rect = el.getBoundingClientRect();
      if (rect.height === 0 && rect.width === 0) {
        return true;
      }
    }
  }
  return false;
}

function isHeaderBarElement(el: Element): boolean {
  if (el.id === "page-header" || el.closest("#page-header, header")) return true;
  const tag = el.tagName.toLowerCase();
  if (tag === "main" || tag === "body" || tag === "html") return false;
  // Exclude the top conversation header bar if it holds the share button or our header button
  // and does not contain actual message blocks.
  if (
    el.querySelector('[data-cgpt-docx-header-btn], [data-testid="share-chat-button"], button[aria-label*="Share"]') &&
    !el.querySelector(".katex, math, pre, table, .whitespace-pre-wrap, [data-message-id]") &&
    el.querySelectorAll("p").length <= 1
  ) {
    return true;
  }
  return false;
}

function isComposerContainer(container: Element): boolean {
  const tag = container.tagName.toLowerCase();
  if (tag === "body" || tag === "html" || tag === "main") {
    return false;
  }

  if (container.id === "prompt-textarea" || container.matches(COMPOSER_ROOT_SELECTOR)) {
    return true;
  }

  // A container that wraps real conversation turns, page header, rendered markdown/math/code,
  // or non-editor paragraphs is a thread/page layout wrapper, never the composer itself.
  if (
    container.querySelector(TURN_CANDIDATE_SELECTOR) ||
    container.querySelector("header, #page-header") ||
    container.querySelector('.katex, math, pre, table, [class*="markdown"]') ||
    container.querySelectorAll(".ProseMirror, .markdown").length > 1
  ) {
    return false;
  }

  const hasNonEditorContent = Array.from(
    container.querySelectorAll("p, h1, h2, h3, h4, ul, ol, blockquote"),
  ).some(
    (node) =>
      !node.closest('form, #prompt-textarea, [class*="_prosemirror-parent"], [class*="prosemirror-parent"], .ProseMirror, [contenteditable="true"]'),
  );
  if (hasNonEditorContent) {
    return false;
  }

  return Boolean(container.querySelector(COMPOSER_CONTROL_SELECTOR));
}

/**
 * Determines whether an element is part of the ChatGPT sidebar navigation,
 * page chrome, dialogs, the message composer/prompt input area, or our own injected UI.
 */
export function isInsideSidebarOrComposer(el: Element): boolean {
  if (el.closest('[data-cgpt-docx-ui], nav, aside, header, footer, [role="dialog"], #page-header')) {
    return true;
  }

  if (el.id === "prompt-textarea" || el.closest(COMPOSER_ROOT_SELECTOR)) {
    return true;
  }

  // Inside a <form> (unless that form wraps real conversation turns or rich non-editable math/code)
  const parentForm = el.closest("form");
  if (parentForm) {
    const wrapsContent =
      Boolean(parentForm.querySelector(TURN_CANDIDATE_SELECTOR)) ||
      Boolean(parentForm.querySelector(".katex, math, pre, table"));
    if (!wrapsContent) {
      return true;
    }
  }

  if (isHeaderBarElement(el) || isComposerContainer(el)) {
    return true;
  }

  let ancestor: Element | null = el.parentElement;
  for (let depth = 0; depth < 4 && ancestor; depth++) {
    const aTag = ancestor.tagName.toLowerCase();
    if (aTag === "main" || aTag === "body" || aTag === "html") break;
    if (isComposerContainer(ancestor) || isHeaderBarElement(ancestor)) {
      return true;
    }
    ancestor = ancestor.parentElement;
  }

  return false;
}

function getAllAccessibleDocuments(rootDoc: Document): Document[] {
  const docs: Document[] = [rootDoc];
  const seen = new Set<Document>([rootDoc]);
  const iframes = Array.from(rootDoc.querySelectorAll("iframe"));
  for (const frame of iframes) {
    try {
      const fdoc = frame.contentDocument;
      if (fdoc && !seen.has(fdoc)) {
        seen.add(fdoc);
        docs.push(fdoc);
      }
    } catch {
      // Cross-origin iframe; ignore safely
    }
  }
  return docs;
}

function querySelectorAllDeep<T extends Element = HTMLElement>(
  root: Document | Element | ShadowRoot,
  selector: string,
): T[] {
  const results: T[] = [];
  const seen = new Set<Element>();

  const visitRoot = (nodeRoot: Document | Element | ShadowRoot) => {
    try {
      for (const match of Array.from(nodeRoot.querySelectorAll<T>(selector))) {
        if (!seen.has(match)) {
          seen.add(match);
          results.push(match);
        }
      }
    } catch {
      // Ignore invalid selector edge cases
    }

    const allEls = Array.from(nodeRoot.querySelectorAll("*"));
    for (const el of allEls) {
      if (el.shadowRoot) {
        visitRoot(el.shadowRoot);
      }
    }
  };

  visitRoot(root);
  return results;
}

export function extractConversationTitle(doc: Document = document): string {
  const path = typeof window !== "undefined" ? window.location.pathname : "";
  if (path && path.includes("/c/")) {
    const matchingLink = doc.querySelector<HTMLElement>(
      `nav a[href="${path}"], nav a[href*="${path}"]`,
    );
    const linkText = matchingLink?.textContent?.trim();
    if (linkText && !isGenericTitle(linkText)) {
      return linkText;
    }
  }

  const activeNavSelectors = [
    'nav a[aria-current="page"]',
    'nav [data-active="true"]',
    '[data-testid="conversation-title"]',
    "#page-header",
    "header h1",
  ];
  for (const sel of activeNavSelectors) {
    const el = doc.querySelector<HTMLElement>(sel);
    if (!el || isElementHidden(el)) continue;
    // Clone and strip our own injected button text before reading title
    const clone = el.cloneNode(true) as HTMLElement;
    clone.querySelectorAll("[data-cgpt-docx-ui], button").forEach((n) => n.remove());
    const txt = clone.textContent?.replace(/\s+/g, " ").trim();
    if (txt && txt.length <= 120 && !isGenericTitle(txt)) {
      return txt;
    }
  }

  const rawTitle = doc.title?.trim() ?? "";
  const stripped = rawTitle
    .replace(/\s*[-|–]\s*ChatGPT\s*$/i, "")
    .replace(/^ChatGPT\s*[-|–]\s*/i, "")
    .trim();
  if (stripped && !isGenericTitle(stripped)) {
    return stripped;
  }

  const firstUserMsg = doc.querySelector<HTMLElement>(
    '[data-message-author-role="user"] .whitespace-pre-wrap, [data-turn="user"] .whitespace-pre-wrap, [data-message-author-role="user"]',
  );
  const promptText = firstUserMsg?.textContent?.replace(/\s+/g, " ").trim();
  if (promptText) {
    return promptText.slice(0, 64) + (promptText.length > 64 ? "..." : "");
  }

  return "ChatGPT Conversation";
}

function isGenericTitle(text: string): boolean {
  const lower = text.toLowerCase().trim();
  return (
    lower === "" ||
    lower === "chatgpt" ||
    lower === "new chat" ||
    lower === "new conversation"
  );
}

export function findScrollContainer(doc: Document = document): HTMLElement | null {
  const { turns } = detectTurnElements(doc);
  const anchor =
    turns[0]?.element ??
    doc.querySelector<HTMLElement>(
      '[data-testid*="conversation-turn"], [data-turn], [data-turn-id], [data-message-author-role], .ProseMirror:not(#prompt-textarea)',
    );

  let current: HTMLElement | null =
    anchor?.parentElement ??
    Array.from(doc.querySelectorAll<HTMLElement>("main")).find((m) => !isElementHidden(m)) ??
    doc.querySelector<HTMLElement>("main");

  while (current && current !== doc.documentElement) {
    const style = typeof window !== "undefined" ? window.getComputedStyle(current) : null;
    const overflowY = style?.overflowY ?? "";
    const isScrollableStyle = overflowY === "auto" || overflowY === "scroll" || overflowY === "overlay";
    if (isScrollableStyle && current.scrollHeight > current.clientHeight + 20) {
      return current;
    }
    if (current.scrollHeight > current.clientHeight + 100 && current.clientHeight > 200) {
      return current;
    }
    current = current.parentElement;
  }

  return (doc.scrollingElement as HTMLElement | null) ?? doc.documentElement;
}

function hasUserBubbleHint(el: HTMLElement, referenceRoot?: HTMLElement): boolean {
  if (hasAssistantIndicators(el)) {
    return false;
  }

  if (el.querySelector(".whitespace-pre-wrap")) {
    return true;
  }

  const cls = typeof el.className === "string" ? el.className : "";
  if (/\b(items-end|justify-end|self-end|ml-auto)\b/.test(cls)) {
    return true;
  }

  const alignedChild = el.querySelector<HTMLElement>(
    '[class*="items-end"], [class*="justify-end"], [class*="ml-auto"], [class*="self-end"]',
  );
  if (alignedChild && !alignedChild.closest("button") && !alignedChild.querySelector("button")) {
    return true;
  }

  // Geometry check in real browser layouts: right-aligned user prompt pill (never buttons/toolbars)
  const ownerWin = el.ownerDocument?.defaultView;
  if (ownerWin && referenceRoot) {
    const refRect = referenceRoot.getBoundingClientRect();
    if (refRect.width > 200) {
      const candidates = [el, ...Array.from(el.querySelectorAll<HTMLElement>("div, span, p")).slice(0, 12)];
      for (const cand of candidates) {
        if (cand.closest("button") || cand.querySelector("button")) continue;
        if ((cand.textContent?.trim().length ?? 0) === 0) continue;
        const r = cand.getBoundingClientRect();
        if (
          r.width > 16 &&
          r.width < refRect.width * 0.68 &&
          r.left > refRect.left + refRect.width * 0.35 &&
          r.right <= refRect.right + 8
        ) {
          return true;
        }
      }
    }
  }

  return false;
}

function hasAssistantIndicators(el: HTMLElement): boolean {
  if (
    el.querySelector(
      '.katex, .katex-display, math, mjx-container, pre, table, h1, h2, h3, h4, ul, ol, ' +
      '.markdown, [class*="markdown"], ' +
      '[data-testid*="good-response"], [data-testid*="bad-response"], [data-testid*="regenerate"], ' +
      'button[aria-label*="Good"], button[aria-label*="Bad"], button[aria-label*="Regenerate"]',
    )
  ) {
    return true;
  }
  return false;
}

export function inferRoleFromElement(el: HTMLElement, referenceRoot?: HTMLElement): MessageRole | "mixed" {
  const turnAttr = el.getAttribute("data-turn");
  if (turnAttr === "user" || turnAttr === "assistant" || turnAttr === "system") {
    return turnAttr;
  }

  const directRole = el.getAttribute("data-message-author-role");
  if (directRole) {
    return normalizeRole(directRole);
  }

  const roleNodes = Array.from(el.querySelectorAll<HTMLElement>("[data-message-author-role]"));
  if (roleNodes.length === 1) {
    return normalizeRole(roleNodes[0].getAttribute("data-message-author-role"));
  }
  if (roleNodes.length > 1) {
    const distinct = new Set(
      roleNodes.map((n) => normalizeRole(n.getAttribute("data-message-author-role"))),
    );
    return distinct.size === 1 ? Array.from(distinct)[0] : "mixed";
  }

  if (hasAssistantIndicators(el)) {
    return "assistant";
  }

  if (hasUserBubbleHint(el, referenceRoot)) {
    return "user";
  }

  return "assistant";
}

function isSponsoredOrClutterTurn(el: Element): boolean {
  if (
    el.matches('[data-message-author-role], [data-turn], [data-testid*="conversation-turn"]') ||
    el.querySelector(
      '[data-message-author-role], [data-turn], [data-testid*="conversation-turn"], ' +
        '.markdown, [class*="markdown"], .katex, math, pre, table, button[data-testid*="copy"]',
    )
  ) {
    return false;
  }

  if (
    el.matches(
      '[data-ad], [data-testid*="sponsor"], [data-testid*="upsell"], [data-testid*="promo"], ' +
        '[aria-label="Sponsored"], [aria-label="Advertisement"]',
    ) ||
    el.closest(
      '[data-ad], [data-testid*="sponsor"], [data-testid*="upsell"], [data-testid*="promo"], ' +
        '[aria-label="Sponsored"], [aria-label="Advertisement"]',
    )
  ) {
    return true;
  }

  const text = el.textContent ?? "";
  if (text.length > 0 && text.length < 600) {
    const hasInterestHeader = /this might also interest you\.?/i.test(text);
    const hasAdBadge = Array.from(el.querySelectorAll("span, div, p, a, button")).some((n) => {
      const t = n.textContent?.trim();
      return t === "Ad" || t === "Sponsored";
    });
    const hasLearnMore = Array.from(el.querySelectorAll("a, button")).some((n) =>
      /^learn more\b/i.test(n.textContent?.trim() ?? ""),
    );
    if ((hasInterestHeader && (hasAdBadge || hasLearnMore)) || (hasAdBadge && hasLearnMore)) {
      return true;
    }
  }

  return false;
}

function filterOutNestedAndChrome(nodes: HTMLElement[]): HTMLElement[] {
  const clean = nodes.filter(
    (n) => !isElementHidden(n) && !isInsideSidebarOrComposer(n) && !isSponsoredOrClutterTurn(n),
  );
  return clean.filter((node) => !clean.some((other) => other !== node && other.contains(node)));
}

function isOnEmptyHomeRoute(): boolean {
  if (typeof window === "undefined") return false;
  const host = window.location.hostname;
  if (!isChatGptHost(host)) return false;
  const path = window.location.pathname;
  return !path.includes("/c/") && !path.includes("/share/") && !path.includes("/s/");
}

function findLowestCommonAncestor(nodes: HTMLElement[], bound: HTMLElement): HTMLElement {
  if (nodes.length === 0) return bound;
  if (nodes.length === 1) return nodes[0].parentElement ?? bound;

  const pathToBound = (node: HTMLElement): HTMLElement[] => {
    const path: HTMLElement[] = [];
    let cur: HTMLElement | null = node;
    while (cur) {
      path.push(cur);
      if (cur === bound) break;
      cur = cur.parentElement;
    }
    return path.reverse();
  };

  const firstPath = pathToBound(nodes[0]);
  let lcaDepth = firstPath.length;

  for (let i = 1; i < nodes.length; i++) {
    const otherPath = pathToBound(nodes[i]);
    const limit = Math.min(lcaDepth, otherPath.length);
    let j = 0;
    while (j < limit && firstPath[j] === otherPath[j]) {
      j++;
    }
    lcaDepth = j;
  }

  return lcaDepth > 0 ? firstPath[lcaDepth - 1] : bound;
}

function isOnlyButtonsOrControls(el: HTMLElement): boolean {
  if (el.tagName.toLowerCase() === "button") return true;
  if (el.querySelector(".katex, math, pre, table, p, h1, h2, h3, h4, ul, ol, blockquote")) {
    return false;
  }
  const clone = el.cloneNode(true) as HTMLElement;
  clone.querySelectorAll("button, svg, [data-cgpt-docx-ui]").forEach((n) => n.remove());
  const nonButtonText = clone.textContent?.trim() ?? "";
  const nonButtonImg = clone.querySelector("img");
  return nonButtonText.length === 0 && !nonButtonImg;
}

function hasTurnActionToolbar(el: HTMLElement): boolean {
  return Boolean(
    el.querySelector(
      'button[data-testid*="copy"], button[aria-label*="Copy"], button[data-testid*="good-response"], button[aria-label*="Good"]',
    ),
  );
}

/**
 * Strategy 6: Structural Thread-Container Discovery.
 * Finds rendered messages inside the visible <main> container even when ChatGPT
 * omits data-testid, data-turn, data-message-author-role, <article>, and .markdown/.prose.
 */
function detectTurnsByThreadStructure(doc: Document): DetectedTurn[] {
  const mains = querySelectorAllDeep<HTMLElement>(doc, "main");
  const candidateMains = mains.filter((m) => !isElementHidden(m));
  const searchMains = candidateMains.length > 0 ? candidateMains : mains;

  const anchorSelector =
    "p, h1, h2, h3, h4, h5, h6, pre, table, ul, ol, blockquote, " +
    ".katex, .katex-display, math, mjx-container, [dir=\"auto\"], .whitespace-pre-wrap, " +
    "[data-message-id], img";

  let bestMain: HTMLElement | null = null;
  let bestAnchors: HTMLElement[] = [];

  for (const main of searchMains) {
    if (isElementHidden(main)) continue;
    const rawAnchors = querySelectorAllDeep<HTMLElement>(main, anchorSelector).filter((el) => {
      if (isElementHidden(el) || isInsideSidebarOrComposer(el)) return false;
      if (el.closest("button, [role='dialog']")) return false;
      if (el.tagName.toLowerCase() === "img") {
        const alt = (el.getAttribute("alt") ?? "").toLowerCase();
        const w = Number.parseFloat(el.getAttribute("width") || "0") || el.getBoundingClientRect().width;
        const h = Number.parseFloat(el.getAttribute("height") || "0") || el.getBoundingClientRect().height;
        if (alt.includes("avatar") || alt === "user" || alt === "chatgpt") return false;
        if (w > 0 && w <= 28 && h > 0 && h <= 28) return false;
        return Boolean(el.getAttribute("src"));
      }
      return (el.textContent?.trim().length ?? 0) > 0 || Boolean(el.querySelector("img, .katex, math"));
    });

    if (rawAnchors.length > bestAnchors.length) {
      bestAnchors = rawAnchors;
      bestMain = main;
    }
  }

  if (!bestMain || bestAnchors.length === 0) {
    return [];
  }

  // Prevent false positives on empty New Chat welcome screen
  if (isOnEmptyHomeRoute()) {
    const hasStrongEvidence =
      Boolean(bestMain.querySelector(".katex, math, pre, table, button[aria-label*='Copy'], button[data-testid*='copy']")) ||
      bestAnchors.filter((a) => !a.closest("h1")).length >= 2;
    if (!hasStrongEvidence) {
      return [];
    }
  }

  let container = findLowestCommonAncestor(bestAnchors, bestMain);

  // Descend single-child layout wrappers if container only has 1 content child
  while (container && container !== bestMain) {
    const contentKids = Array.from(container.children).filter(
      (ch): ch is HTMLElement =>
        ch instanceof HTMLElement &&
        !isElementHidden(ch) &&
        !isInsideSidebarOrComposer(ch) &&
        !isOnlyButtonsOrControls(ch) &&
        bestAnchors.some((a) => ch === a || ch.contains(a)),
    );
    if (contentKids.length === 1 && !LEAF_BLOCK_TAGS.has(contentKids[0].tagName.toLowerCase())) {
      // Stop if this single child already looks like a single message body with leaf blocks
      const grandKids = Array.from(contentKids[0].children);
      const hasDirectLeafBlocks = grandKids.some((gk) => LEAF_BLOCK_TAGS.has(gk.tagName.toLowerCase()));
      if (hasDirectLeafBlocks) break;
      container = contentKids[0];
    } else {
      break;
    }
  }

  const directTurnCandidates = Array.from(container.children).filter(
    (ch): ch is HTMLElement =>
      ch instanceof HTMLElement &&
      !isElementHidden(ch) &&
      !isInsideSidebarOrComposer(ch) &&
      !isSponsoredOrClutterTurn(ch) &&
      !isOnlyButtonsOrControls(ch) &&
      bestAnchors.some((a) => ch === a || ch.contains(a)),
  );

  if (directTurnCandidates.length === 0) {
    return [];
  }

  const containerTurnCandidates = directTurnCandidates.filter(
    (ch) =>
      !LEAF_BLOCK_TAGS.has(ch.tagName.toLowerCase()) &&
      !ch.classList.contains("katex-display") &&
      !ch.classList.contains("katex"),
  );

  if (containerTurnCandidates.length <= 1 && directTurnCandidates.length > containerTurnCandidates.length) {
    let singleTurn: HTMLElement = container;
    if (singleTurn === bestMain && directTurnCandidates.length === 1) {
      singleTurn = directTurnCandidates[0];
    }
    return [
      {
        element: singleTurn,
        turnKey: singleTurn.getAttribute("data-message-id") || "thread-turn-1",
        turnIndex: 1,
        role: inferRoleFromElement(singleTurn, bestMain),
      },
    ];
  }

  const finalCandidates =
    containerTurnCandidates.length >= 2 ? containerTurnCandidates : directTurnCandidates;

  const turns: DetectedTurn[] = finalCandidates.map((el, idx) => ({
    element: el,
    turnKey: el.getAttribute("data-message-id") || el.getAttribute("data-testid") || `thread-turn-${idx + 1}`,
    turnIndex: idx + 1,
    role: inferRoleFromElement(el, bestMain!),
  }));

  const hasAnyStrongAssistant = turns.some((t) => hasAssistantIndicators(t.element));
  if (hasAnyStrongAssistant) {
    for (const t of turns) {
      if (
        t.role === "assistant" &&
        !hasAssistantIndicators(t.element) &&
        !hasTurnActionToolbar(t.element) &&
        (t.element.textContent?.trim().length ?? 0) < 1500
      ) {
        t.role = "user";
      }
    }
  }

  return turns;
}

function detectTurnsInDocument(doc: Document): {
  turns: DetectedTurn[];
  strategy: DomHealthReport["strategy"];
} {
  // Strategy 1: Explicit conversation-turn* testids anywhere outside sidebar/composer
  const testIdTurns = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(doc, '[data-testid*="conversation-turn"]'),
  );
  if (testIdTurns.length > 0) {
    return {
      strategy: "conversation-turn",
      turns: testIdTurns.map((el, idx) => {
        const testId = el.getAttribute("data-testid") ?? `conversation-turn-${idx + 1}`;
        const match = testId.match(/conversation-turn-(\d+)/);
        const turnIndex = match ? Number.parseInt(match[1], 10) : idx + 1;
        return {
          element: el,
          turnKey: testId,
          turnIndex,
          role: inferRoleFromElement(el),
        };
      }),
    };
  }

  // Strategy 2: Modern ChatGPT 2025/2026 [data-turn] / [data-turn-id] turns
  const dataTurnNodes = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(
      doc,
      'article[data-turn], section[data-turn], div[data-turn], [data-turn-id], [data-turn="user"], [data-turn="assistant"]',
    ),
  );
  if (dataTurnNodes.length > 0) {
    return {
      strategy: "data-turn",
      turns: dataTurnNodes.map((el, idx) => {
        const turnId = el.getAttribute("data-turn-id") || el.getAttribute("data-testid") || `turn-${idx + 1}`;
        return {
          element: el,
          turnKey: turnId,
          turnIndex: idx + 1,
          role: inferRoleFromElement(el),
        };
      }),
    };
  }

  // Strategy 3: Direct [data-message-author-role] or [data-message-id] elements
  const roleNodes = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(doc, "[data-message-author-role], [data-message-id]"),
  );
  if (roleNodes.length > 0) {
    return {
      strategy: "message-role",
      turns: roleNodes.map((el, idx) => {
        const msgId = el.getAttribute("data-message-id") ?? `msg-${idx + 1}`;
        const roleAttr = el.getAttribute("data-message-author-role");
        return {
          element: el,
          turnKey: msgId,
          turnIndex: idx + 1,
          role: roleAttr ? normalizeRole(roleAttr) : inferRoleFromElement(el),
        };
      }),
    };
  }

  // Strategy 4: <article> or [role="article"] elements containing rendered chat content
  const articleNodes = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(doc, 'article, [role="article"]').filter((art) =>
      Boolean(
        art.querySelector(
          '.markdown, [class*="markdown"], .prose, .ProseMirror, .whitespace-pre-wrap, [data-message-id], .katex, math, pre, table, img',
        ),
      ),
    ),
  );
  if (articleNodes.length > 0) {
    return {
      strategy: "article-fallback",
      turns: articleNodes.map((el, idx) => ({
        element: el,
        turnKey: el.getAttribute("data-testid") || `article-${idx + 1}`,
        turnIndex: idx + 1,
        role: inferRoleFromElement(el),
      })),
    };
  }

  // Strategy 5: Explicit Writing / Canvas blocks (.ProseMirror or [data-testid*="writing"])
  const onHome = isOnEmptyHomeRoute();
  const explicitWritingNodes = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(
      doc,
      '.ProseMirror:not(#prompt-textarea), [data-testid*="writing"]',
    ).filter((el) => {
      if (onHome && isEditableElement(el)) return false;
      const hasRichBlock = Boolean(
        el.querySelector("h1, h2, h3, h4, ul, ol, pre, table, blockquote, img, .katex, math"),
      );
      if (onHome && !hasRichBlock) return false;
      return (el.textContent?.trim().length ?? 0) > 0 || hasRichBlock;
    }),
  );
  if (explicitWritingNodes.length > 0) {
    return {
      strategy: "writing-block",
      turns: explicitWritingNodes.map((el, idx) => ({
        element: el,
        turnKey: `writing-${idx + 1}`,
        turnIndex: idx + 1,
        role: inferRoleFromElement(el),
      })),
    };
  }

  // Strategy 6: Structural thread discovery inside visible <main> (captures BOTH user & assistant turns
  // even when ChatGPT omits data-testid, data-turn, data-message-author-role, <article>, and .markdown/.prose)
  const structuralTurns = detectTurnsByThreadStructure(doc);
  if (structuralTurns.length > 0) {
    return {
      strategy: "thread-structure",
      turns: structuralTurns,
    };
  }

  // Strategy 7: Standalone .markdown / [class*="markdown"] / .prose outside composer
  const markdownNodes = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(
      doc,
      '.markdown, [class*="markdown"], .prose',
    ).filter((el) => {
      const hasRichBlock = Boolean(
        el.querySelector("h1, h2, h3, h4, ul, ol, pre, table, blockquote, img, .katex, math"),
      );
      if (onHome && !hasRichBlock) return false;
      return (el.textContent?.trim().length ?? 0) > 0 || hasRichBlock;
    }),
  );
  if (markdownNodes.length > 0) {
    return {
      strategy: "writing-block",
      turns: markdownNodes.map((el, idx) => ({
        element: el,
        turnKey: `writing-${idx + 1}`,
        turnIndex: idx + 1,
        role: inferRoleFromElement(el),
      })),
    };
  }

  // Strategy 7: Class-based fallback
  const groupNodes = filterOutNestedAndChrome(
    querySelectorAllDeep<HTMLElement>(
      doc,
      'div[class*="conversation-turn"], div[class*="ConversationItem"], ' +
        'div[class*="chat-message"], div[class*="message-row"]',
    ).filter(
      (el) =>
        !isEditableElement(el) &&
        ((el.textContent?.trim().length ?? 0) > 20 ||
          Boolean(el.querySelector("img, table, pre, .markdown, .prose, .katex, math"))),
    ),
  );
  if (groupNodes.length > 0) {
    return {
      strategy: "group-class",
      turns: groupNodes.map((el, idx) => ({
        element: el,
        turnKey: el.getAttribute("data-testid") || `group-${idx + 1}`,
        turnIndex: idx + 1,
        role: inferRoleFromElement(el),
      })),
    };
  }

  return { turns: [], strategy: "none" };
}

export function detectTurnElements(doc: Document = document): {
  turns: DetectedTurn[];
  strategy: DomHealthReport["strategy"];
} {
  for (const targetDoc of getAllAccessibleDocuments(doc)) {
    const res = detectTurnsInDocument(targetDoc);
    if (res.turns.length > 0) {
      return res;
    }
  }
  return { turns: [], strategy: "none" };
}

export function normalizeRole(raw: string | null | undefined): MessageRole {
  if (raw === "user") return "user";
  if (raw === "system") return "system";
  return "assistant";
}

export function detectDomHealth(doc: Document = document): DomHealthReport {
  const onChatGpt = typeof window !== "undefined" ? isChatGptHost() : true;
  const { turns, strategy } = detectTurnElements(doc);
  const title = extractConversationTitle(doc);
  const warnings: string[] = [];

  if (turns.length === 0) {
    const diag = collectDomDiagnostics(doc);
    warnings.push(
      `No conversation messages detected. ` +
        `DOM diagnostics: ${diag}. ` +
        `Open an active ChatGPT conversation with at least one message.`,
    );
  } else if (strategy !== "conversation-turn" && strategy !== "data-turn") {
    warnings.push(`Using fallback selector strategy: ${strategy}`);
  }

  return {
    onChatGpt,
    hasThread: turns.length > 0,
    turnCount: turns.length,
    title,
    strategy,
    warnings,
  };
}

function collectDomDiagnostics(doc: Document): string {
  const counts: Record<string, number> = {};

  counts["testid-turns"] = doc.querySelectorAll('[data-testid*="conversation-turn"]').length;
  counts["data-turn"] = doc.querySelectorAll("[data-turn]").length;
  counts["data-turn-id"] = doc.querySelectorAll("[data-turn-id]").length;
  counts["msg-role"] = doc.querySelectorAll("[data-message-author-role]").length;
  counts["msg-id"] = doc.querySelectorAll("[data-message-id]").length;
  counts["articles"] = doc.querySelectorAll("article").length;
  counts["cls-md"] = doc.querySelectorAll('[class*="markdown"], [class*="prose"]').length;
  counts[".ProseMirror"] = doc.querySelectorAll(".ProseMirror").length;
  counts["katex"] = doc.querySelectorAll(".katex, math").length;
  counts["p"] = doc.querySelectorAll("main p").length;
  counts["iframes"] = doc.querySelectorAll("iframe").length;
  counts["main"] = doc.querySelectorAll("main").length;
  counts["visMain"] = Array.from(doc.querySelectorAll("main")).filter((m) => !isElementHidden(m)).length;
  counts["shadow"] = Array.from(doc.querySelectorAll("*")).filter((e) => Boolean(e.shadowRoot)).length;

  return (
    Object.entries(counts)
      .filter(([, v]) => v > 0)
      .map(([k, v]) => `${k}=${v}`)
      .join(", ") || "empty DOM"
  );
}

export function findHeaderActionTarget(doc: Document = document): HTMLElement | null {
  const candidates = [
    'main header [data-testid="share-chat-button"]',
    'header [data-testid="share-chat-button"]',
    'main header button[aria-label*="Share"]',
    'header button[aria-label*="Share"]',
    "#page-header",
    "main header",
    "header",
  ];
  for (const sel of candidates) {
    const els = Array.from(doc.querySelectorAll<HTMLElement>(sel));
    const el = els.find((cand) => !isElementHidden(cand)) ?? els[0];
    if (el) {
      if (el.tagName === "BUTTON" && el.parentElement) {
        return el.parentElement;
      }
      return el;
    }
  }
  return null;
}

export function findMessageActionAnchor(messageRoot: HTMLElement): HTMLElement | null {
  const copyBtn = messageRoot.querySelector<HTMLElement>(
    'button[data-testid*="copy"], button[aria-label="Copy"], button[aria-label*="Copy"]',
  );
  if (
    copyBtn &&
    copyBtn.parentElement &&
    !copyBtn.closest("pre") &&
    !copyBtn.closest('[data-testid*="writing"]') &&
    !copyBtn.closest('[contenteditable="true"], [contenteditable="plaintext-only"], .ProseMirror')
  ) {
    return copyBtn.parentElement;
  }
  return null;
}
