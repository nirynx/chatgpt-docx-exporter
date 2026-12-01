import { BlockNode, ConversationMessage, MessageRole } from "../types/ast";
import { inferRoleFromElement, isInsideSidebarOrComposer, normalizeRole } from "./dom-detector";
import {
  isLikelyUiAvatarOrIcon,
  isSkippableNoiseElement,
  parseBlockChildren,
} from "./rich-text-parser";

function extractTimestamp(el: HTMLElement): string | undefined {
  const timeEl = el.querySelector<HTMLElement>("time");
  if (timeEl) {
    const dt = timeEl.getAttribute("datetime")?.trim();
    const txt = timeEl.textContent?.trim();
    if (dt) {
      const parsed = new Date(dt);
      if (!Number.isNaN(parsed.getTime())) {
        return parsed.toLocaleString();
      }
      return dt;
    }
    if (txt) return txt;
  }

  const tsNode = el.querySelector<HTMLElement>('[data-testid*="timestamp"]');
  const tsText = tsNode?.textContent?.trim();
  return tsText || undefined;
}

function collectExtraTurnImages(
  turnEl: HTMLElement,
  alreadyCapturedSrcs: Set<string>,
): BlockNode[] {
  const extraImages: BlockNode[] = [];
  const imgs = Array.from(turnEl.querySelectorAll<HTMLImageElement>("img"));
  for (const img of imgs) {
    if (isLikelyUiAvatarOrIcon(img)) continue;
    if (img.closest("[data-cgpt-docx-ui]")) continue;
    const src = img.currentSrc || img.getAttribute("src") || img.src || "";
    if (!src || alreadyCapturedSrcs.has(src)) continue;
    alreadyCapturedSrcs.add(src);
    extraImages.push({
      type: "image",
      src,
      alt: img.getAttribute("alt")?.trim() || undefined,
      naturalWidth: img.naturalWidth || undefined,
      naturalHeight: img.naturalHeight || undefined,
    });
  }
  return extraImages;
}

function collectCapturedImageSrcs(blocks: BlockNode[]): Set<string> {
  const srcs = new Set<string>();
  const walk = (list: BlockNode[]) => {
    for (const b of list) {
      if (b.type === "image") srcs.add(b.src);
      else if (b.type === "blockquote") walk(b.blocks);
      else if (b.type === "list") {
        for (const it of b.items) walk(it.blocks);
      } else if (b.type === "table") {
        for (const r of b.rows) for (const c of r.cells) walk(c.blocks);
      }
    }
  };
  walk(blocks);
  return srcs;
}

function extractSingleRoleBlock(
  roleEl: HTMLElement,
  role: MessageRole,
  turnEl: HTMLElement,
): BlockNode[] {
  const blocks: BlockNode[] = [];

  if (role === "user") {
    const userContentRoot =
      roleEl.querySelector<HTMLElement>(".whitespace-pre-wrap") ?? roleEl;

    const preImages: BlockNode[] = [];
    const postImages: BlockNode[] = [];

    const allImgs = Array.from(roleEl.querySelectorAll<HTMLImageElement>("img"));
    for (const img of allImgs) {
      if (isLikelyUiAvatarOrIcon(img) || img.closest("[data-cgpt-docx-ui]")) continue;
      if (userContentRoot !== roleEl && userContentRoot.contains(img)) continue;
      const src = img.currentSrc || img.getAttribute("src") || img.src || "";
      if (!src) continue;
      const imgBlock: BlockNode = {
        type: "image",
        src,
        alt: img.getAttribute("alt")?.trim() || undefined,
        naturalWidth: img.naturalWidth || undefined,
        naturalHeight: img.naturalHeight || undefined,
      };
      const rel = userContentRoot.compareDocumentPosition(img);
      if (rel & Node.DOCUMENT_POSITION_PRECEDING) {
        preImages.push(imgBlock);
      } else {
        postImages.push(imgBlock);
      }
    }

    blocks.push(...preImages);
    blocks.push(
      ...parseBlockChildren(userContentRoot, {
        preservePreWrapWhitespace: true,
        detectRawLatexInText: true,
      }),
    );
    blocks.push(...postImages);
    return blocks;
  }

  // Assistant / system message:
  // Support both standard .markdown/.prose blocks AND Writing/Canvas .ProseMirror blocks!
  const explicitContainers =
    roleEl.classList.contains("ProseMirror") ||
    roleEl.classList.contains("markdown") ||
    roleEl.classList.contains("prose")
      ? [roleEl]
      : Array.from(
          roleEl.querySelectorAll<HTMLElement>(".markdown, .prose, .ProseMirror"),
        ).filter(
          (node, _i, arr) =>
            !isInsideSidebarOrComposer(node) &&
            !arr.some((other) => other !== node && other.contains(node)),
        );

  const candidateContainers =
    explicitContainers.length > 0
      ? explicitContainers
      : Array.from(roleEl.querySelectorAll<HTMLElement>('[class*="markdown"]')).filter(
          (node, _i, arr) =>
            !isInsideSidebarOrComposer(node) &&
            !arr.some((other) => other !== node && other.contains(node)),
        );

  if (candidateContainers.length > 0) {
    for (const container of candidateContainers) {
      blocks.push(
        ...parseBlockChildren(container, {
          preservePreWrapWhitespace: false,
          detectRawLatexInText: false,
        }),
      );
    }

    const captured = collectCapturedImageSrcs(blocks);
    const extraImgs = collectExtraTurnImages(roleEl, captured);
    if (extraImgs.length > 0) {
      const firstContainer = candidateContainers[0];
      const pre: BlockNode[] = [];
      const post: BlockNode[] = [];
      for (const imgBlock of extraImgs) {
        if (imgBlock.type !== "image") continue;
        const imgEl = Array.from(roleEl.querySelectorAll<HTMLImageElement>("img")).find(
          (i) => (i.currentSrc || i.getAttribute("src") || i.src) === imgBlock.src,
        );
        if (
          imgEl &&
          firstContainer &&
          (firstContainer.compareDocumentPosition(imgEl) & Node.DOCUMENT_POSITION_PRECEDING)
        ) {
          pre.push(imgBlock);
        } else {
          post.push(imgBlock);
        }
      }
      return [...pre, ...blocks, ...post];
    }
    return blocks;
  }

  // Fallback if no .markdown/.prose/.ProseMirror wrapper is present
  const fallbackBlocks = parseBlockChildren(roleEl, {
    preservePreWrapWhitespace: false,
    detectRawLatexInText: false,
  });
  if (fallbackBlocks.length > 0) return fallbackBlocks;

  if (turnEl !== roleEl) {
    return collectExtraTurnImages(turnEl, new Set());
  }
  return [];
}

export function extractMessagesFromTurn(
  turnEl: HTMLElement,
  turnIndex: number,
  turnKey: string,
  hintedRole?: MessageRole | "mixed",
): ConversationMessage[] {
  const roleNodes = Array.from(
    turnEl.querySelectorAll<HTMLElement>("[data-message-author-role]"),
  ).filter(
    (node, _idx, arr) =>
      !isSkippableNoiseElement(node) &&
      !arr.some((other) => other !== node && other.contains(node)),
  );

  // Case 1: turnEl itself has data-message-author-role, data-turn, or is a structural/Writing turn
  if (roleNodes.length === 0) {
    const explicitAttr =
      turnEl.getAttribute("data-message-author-role") ?? turnEl.getAttribute("data-turn");
    const role: MessageRole = explicitAttr
      ? normalizeRole(explicitAttr)
      : hintedRole === "user" || hintedRole === "assistant" || hintedRole === "system"
        ? hintedRole
        : inferRoleFromElement(turnEl) === "user"
          ? "user"
          : "assistant";
    const blocks = extractSingleRoleBlock(turnEl, role, turnEl);
    if (blocks.length === 0) return [];
    return [
      {
        id: turnEl.getAttribute("data-message-id") || turnEl.getAttribute("data-turn-id") || turnKey,
        turnIndex,
        role,
        timestamp: extractTimestamp(turnEl),
        blocks,
      },
    ];
  }

  // Case 2: One or more role nodes inside a turn container
  const messages: ConversationMessage[] = [];
  roleNodes.forEach((roleEl, subIdx) => {
    const role = normalizeRole(roleEl.getAttribute("data-message-author-role"));
    const blocks = extractSingleRoleBlock(roleEl, role, turnEl);

    if (subIdx === roleNodes.length - 1 && role === "assistant") {
      // Also capture any Writing/.ProseMirror sibling inside turnEl that wasn't inside roleEl
      const extraProseMirror = Array.from(
        turnEl.querySelectorAll<HTMLElement>(".ProseMirror"),
      ).filter(
        (pm) =>
          !isInsideSidebarOrComposer(pm) &&
          !roleEl.contains(pm) &&
          !pm.contains(roleEl),
      );
      for (const pm of extraProseMirror) {
        blocks.push(
          ...parseBlockChildren(pm, {
            preservePreWrapWhitespace: false,
            detectRawLatexInText: false,
          }),
        );
      }

      const captured = collectCapturedImageSrcs(blocks);
      const turnExtraImgs = collectExtraTurnImages(turnEl, captured);
      if (turnExtraImgs.length > 0) {
        const pre: BlockNode[] = [];
        const post: BlockNode[] = [];
        for (const imgBlock of turnExtraImgs) {
          if (imgBlock.type !== "image") continue;
          const imgEl = Array.from(turnEl.querySelectorAll<HTMLImageElement>("img")).find(
            (i) => (i.currentSrc || i.getAttribute("src") || i.src) === imgBlock.src,
          );
          if (imgEl && (roleEl.compareDocumentPosition(imgEl) & Node.DOCUMENT_POSITION_PRECEDING)) {
            pre.push(imgBlock);
          } else {
            post.push(imgBlock);
          }
        }
        blocks.unshift(...pre);
        blocks.push(...post);
      }
    }

    if (blocks.length > 0) {
      messages.push({
        id: roleEl.getAttribute("data-message-id") || `${turnKey}:${subIdx}`,
        turnIndex: turnIndex + subIdx * 0.01,
        role,
        timestamp: extractTimestamp(roleEl) ?? extractTimestamp(turnEl),
        blocks,
      });
    }
  });

  if (messages.length > 1 && messages.every((m) => m.role === "assistant")) {
    return [
      {
        id: messages[0].id,
        turnIndex,
        role: "assistant",
        timestamp: messages[0].timestamp,
        blocks: messages.flatMap((m) => m.blocks),
      },
    ];
  }

  return messages;
}
