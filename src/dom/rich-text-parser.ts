import {
  BlockNode,
  CodeBlock,
  HeadingBlock,
  ImageBlock,
  InlineNode,
  ListBlock,
  ListItemNode,
  MathBlock,
  ParagraphBlock,
  TableBlock,
  TableCellNode,
  TableRowNode,
  TextAlignment,
  TextStyle,
} from "../types/ast";
import { inlineTextToNodes, normalizeLatex, splitTextWithLatexDelimiters } from "../converters/latex-normalizer";

export interface ParseOptions {
  preservePreWrapWhitespace?: boolean;
  detectRawLatexInText?: boolean;
}

const UI_NOISE_TESTIDS = [
  "copy-turn-action-button",
  "good-response-turn-action-button",
  "bad-response-turn-action-button",
  "regenerate-turn-action-button",
  "voice-play-turn-action-button",
];

function isElement(node: Node): node is HTMLElement {
  return node.nodeType === 1;
}

function isTextNode(node: Node): node is Text {
  return node.nodeType === 3;
}

export function isSkippableNoiseElement(el: HTMLElement): boolean {
  if (el.hasAttribute("data-cgpt-docx-ui")) return true;

  const tag = el.tagName.toLowerCase();
  if (tag === "script" || tag === "style" || tag === "noscript" || tag === "template" || tag === "time") {
    return true;
  }

  if (el.classList.contains("sr-only") || el.classList.contains("katex-html")) {
    return true;
  }

  if (el.getAttribute("aria-hidden") === "true" && !el.querySelector("img, math, .katex-mathml")) {
    return true;
  }

  const testId = el.getAttribute("data-testid") ?? "";
  if (UI_NOISE_TESTIDS.some((id) => testId.includes(id)) || testId.includes("timestamp")) {
    return true;
  }

  if (tag === "button") {
    // Allow buttons that wrap content images (ChatGPT image lightbox buttons)
    const contentImg = el.querySelector("img");
    if (contentImg && !isLikelyUiAvatarOrIcon(contentImg)) {
      return false;
    }
    return true;
  }

  if (tag === "svg") {
    // Keep only substantive diagrams/illustrations, skip small UI icons
    if (el.closest("button") || el.closest(".katex")) return true;
    const w = parseFloat(el.getAttribute("width") || "0");
    const h = parseFloat(el.getAttribute("height") || "0");
    const rect = typeof el.getBoundingClientRect === "function" ? el.getBoundingClientRect() : null;
    const effectiveW = Math.max(w, rect?.width ?? 0);
    const effectiveH = Math.max(h, rect?.height ?? 0);
    return effectiveW < 80 || effectiveH < 80;
  }

  return false;
}

export function isLikelyUiAvatarOrIcon(img: HTMLImageElement): boolean {
  const alt = (img.getAttribute("alt") ?? "").toLowerCase();
  const src = (img.getAttribute("src") ?? "").toLowerCase();
  const testId = (img.getAttribute("data-testid") ?? "").toLowerCase();

  if (
    alt === "user" ||
    alt === "profile" ||
    alt === "profile image" ||
    alt === "chatgpt" ||
    alt.includes("avatar") ||
    testId.includes("avatar") ||
    src.includes("gravatar.com") ||
    src.includes("/_next/image") && alt.includes("icon")
  ) {
    return true;
  }

  // Tiny favicon inside citation pills
  if (img.closest('a[data-testid*="citation"], [class*="citation"]')) {
    return true;
  }

  const attrW = Number.parseFloat(img.getAttribute("width") || "0");
  const attrH = Number.parseFloat(img.getAttribute("height") || "0");
  if ((attrW > 0 && attrW <= 28) && (attrH > 0 && attrH <= 28)) {
    return true;
  }
  if (img.naturalWidth > 0 && img.naturalWidth <= 28 && img.naturalHeight > 0 && img.naturalHeight <= 28) {
    return true;
  }

  return false;
}

function extractMathFromElement(el: HTMLElement): { latex: string; domMathml?: string; isDisplay: boolean } | null {
  const isDisplay =
    el.classList.contains("katex-display") ||
    el.classList.contains("math-display") ||
    Boolean(el.closest(".katex-display")) ||
    el.getAttribute("display") === "block";

  const annotation =
    el.querySelector<Element>('annotation[encoding="application/x-tex"]') ??
    el.querySelector<Element>('annotation[encoding*="tex" i]');
  const mathEl =
    el.tagName.toLowerCase() === "math"
      ? el
      : el.querySelector<Element>(".katex-mathml math") ?? el.querySelector<Element>("math");

  let latex = annotation?.textContent?.trim() ?? el.getAttribute("data-latex")?.trim() ?? "";
  let domMathml: string | undefined;

  if (mathEl) {
    const clone = mathEl.cloneNode(true) as Element;
    clone.querySelectorAll("annotation, annotation-xml").forEach((n) => n.remove());
    // Unwrap <semantics> if it wraps a single child
    const sem = clone.querySelector("semantics");
    if (sem && sem.parentElement === clone && sem.firstElementChild) {
      const inner = sem.firstElementChild;
      clone.replaceChild(inner, sem);
    }
    domMathml = clone.outerHTML;
    if (!latex) {
      latex = mathEl.textContent?.trim() ?? "";
    }
  }

  // MathJax v3 mjx-container fallback
  if (!latex && el.tagName.toLowerCase() === "mjx-container") {
    const mjxMath = el.querySelector("mjx-assistive-mml math");
    if (mjxMath) {
      domMathml = mjxMath.outerHTML;
      latex = mjxMath.textContent?.trim() ?? "";
    }
  }

  if (!latex && !domMathml) {
    return null;
  }

  return {
    latex: normalizeLatex(latex),
    domMathml,
    isDisplay,
  };
}

function isMathElement(el: HTMLElement): boolean {
  const tag = el.tagName.toLowerCase();
  return (
    el.classList.contains("katex-display") ||
    el.classList.contains("katex") ||
    el.classList.contains("math-display") ||
    el.classList.contains("math-inline") ||
    tag === "mjx-container" ||
    tag === "math"
  );
}

function resolveBestImageSrc(img: HTMLImageElement): string {
  // Prefer highest resolution from srcset if available and not a tiny thumbnail
  const srcset = img.getAttribute("srcset");
  if (srcset) {
    const candidates = srcset
      .split(",")
      .map((part) => {
        const pieces = part.trim().split(/\s+/);
        const url = pieces[0];
        const descriptor = pieces[1] ?? "1x";
        const score = descriptor.endsWith("w")
          ? Number.parseFloat(descriptor)
          : descriptor.endsWith("x")
            ? Number.parseFloat(descriptor) * 1000
            : 1;
        return { url, score: Number.isFinite(score) ? score : 1 };
      })
      .filter((c) => Boolean(c.url));
    if (candidates.length > 0) {
      candidates.sort((a, b) => b.score - a.score);
      return candidates[0].url;
    }
  }

  return img.currentSrc || img.getAttribute("src") || img.src || "";
}

function extractImageBlock(img: HTMLImageElement, caption?: string): ImageBlock | null {
  if (isLikelyUiAvatarOrIcon(img)) return null;
  const src = resolveBestImageSrc(img);
  if (!src) return null;

  return {
    type: "image",
    src,
    alt: img.getAttribute("alt")?.trim() || undefined,
    caption: caption?.trim() || undefined,
    naturalWidth: img.naturalWidth || Number.parseInt(img.getAttribute("width") || "0", 10) || undefined,
    naturalHeight: img.naturalHeight || Number.parseInt(img.getAttribute("height") || "0", 10) || undefined,
  };
}

function extractSvgAsImageBlock(svg: SVGElement): ImageBlock | null {
  const serializer = new XMLSerializer();
  let svgStr = serializer.serializeToString(svg);
  if (!svgStr.includes('xmlns="http://www.w3.org/2000/svg"')) {
    svgStr = svgStr.replace("<svg", '<svg xmlns="http://www.w3.org/2000/svg"');
  }
  const encoded = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgStr)}`;
  const w = Number.parseFloat(svg.getAttribute("width") || "0") || 480;
  const h = Number.parseFloat(svg.getAttribute("height") || "0") || 320;
  return {
    type: "image",
    src: encoded,
    alt: svg.getAttribute("aria-label") || "Diagram",
    naturalWidth: w,
    naturalHeight: h,
  };
}

function extractCodeFromPre(pre: HTMLElement): CodeBlock {
  const codeEl = pre.querySelector("code");
  let language = "";

  // 1. Check language-* class on <code> or <pre>
  const classCandidates = [codeEl?.className ?? "", pre.className ?? ""].join(" ");
  const langMatch = classCandidates.match(/(?:^|\s)language-([a-zA-Z0-9_+#.-]+)/);
  if (langMatch) {
    language = langMatch[1].toLowerCase();
  }

  // 2. Check ChatGPT code header bar (text outside buttons and outside <code>)
  if (!language) {
    const headerCandidates = Array.from(pre.children).filter(
      (child) => child !== codeEl && !child.contains(codeEl),
    );
    for (const hdr of headerCandidates) {
      const clone = hdr.cloneNode(true) as HTMLElement;
      clone.querySelectorAll("button, svg").forEach((n) => n.remove());
      const txt = clone.textContent?.trim() ?? "";
      if (txt && txt.length <= 24 && !/copy/i.test(txt)) {
        language = txt.toLowerCase();
        break;
      }
    }
  }

  // 3. Extract code text verbatim preserving spaces, tabs, and newlines
  const target = codeEl ?? pre;
  const code = extractVerbatimCodeText(target).replace(/^\n+|\n+$/g, (m) =>
    m.length > 1 ? "\n" : "",
  );

  return {
    type: "code",
    language: language || "text",
    code: code.replace(/\r\n/g, "\n"),
  };
}

function extractVerbatimCodeText(root: Node): string {
  if (isTextNode(root)) {
    return root.nodeValue ?? "";
  }
  if (!isElement(root)) return "";

  const tag = root.tagName.toLowerCase();
  if (tag === "button" || root.classList.contains("sr-only")) {
    return "";
  }
  if (tag === "br") {
    return "\n";
  }

  let out = "";
  for (const child of Array.from(root.childNodes)) {
    out += extractVerbatimCodeText(child);
  }
  return out;
}

function parseAlignment(el: HTMLElement): TextAlignment | undefined {
  const styleAlign = el.style?.textAlign?.toLowerCase();
  const attrAlign = el.getAttribute("align")?.toLowerCase();
  const align = styleAlign || attrAlign;
  if (align === "left" || align === "center" || align === "right" || align === "justify") {
    return align;
  }
  if (el.classList.contains("text-center")) return "center";
  if (el.classList.contains("text-right")) return "right";
  return undefined;
}

function isCitationElement(el: HTMLElement): boolean {
  const testId = el.getAttribute("data-testid") ?? "";
  if (testId.includes("citation")) return true;
  if (el.tagName.toLowerCase() === "a") {
    const cls = el.className ?? "";
    if (
      typeof cls === "string" &&
      (cls.includes("citation") ||
        (el.querySelector("img") && (el.textContent?.trim().length ?? 0) <= 32))
    ) {
      return true;
    }
  }
  return false;
}

function normalizeHtmlText(raw: string, preserveWhitespace: boolean): string {
  if (preserveWhitespace) {
    return raw;
  }
  // Collapse HTML source formatting runs of whitespace/newlines to a single space,
  // preserving leading/trailing space so adjacent inline elements don't fuse!
  return raw.replace(/[\r\n\t ]+/g, " ");
}

function mergeAdjacentTextRuns(nodes: InlineNode[]): InlineNode[] {
  const merged: InlineNode[] = [];
  for (const node of nodes) {
    if (node.type === "text" && node.text === "") continue;
    const prev = merged[merged.length - 1];
    if (
      node.type === "text" &&
      prev?.type === "text" &&
      JSON.stringify(prev.style ?? {}) === JSON.stringify(node.style ?? {})
    ) {
      prev.text += node.text;
    } else {
      merged.push(node);
    }
  }
  return merged;
}

function trimEdgeSpaces(nodes: InlineNode[], preserveWhitespace: boolean): InlineNode[] {
  if (preserveWhitespace || nodes.length === 0) return nodes;
  const copy = [...nodes];
  if (copy[0]?.type === "text") {
    const trimmed = copy[0].text.replace(/^ +/, "");
    if (trimmed) copy[0] = { ...copy[0], text: trimmed };
    else copy.shift();
  }
  if (copy.length > 0 && copy[copy.length - 1]?.type === "text") {
    const last = copy[copy.length - 1] as { type: "text"; text: string; style?: TextStyle };
    const trimmed = last.text.replace(/ +$/, "");
    if (trimmed) copy[copy.length - 1] = { ...last, text: trimmed };
    else copy.pop();
  }
  return copy;
}

export function parseInlineNodes(
  container: Node,
  inheritedStyle: TextStyle = {},
  options: ParseOptions = {},
): InlineNode[] {
  const out: InlineNode[] = [];

  for (const child of Array.from(container.childNodes)) {
    if (isTextNode(child)) {
      const raw = child.nodeValue ?? "";
      const text = normalizeHtmlText(raw, Boolean(options.preservePreWrapWhitespace));
      if (!text) continue;

      if (options.detectRawLatexInText && !inheritedStyle.code) {
        out.push(...inlineTextToNodes(text, Object.keys(inheritedStyle).length ? inheritedStyle : undefined));
      } else {
        out.push({
          type: "text",
          text,
          style: Object.keys(inheritedStyle).length ? { ...inheritedStyle } : undefined,
        });
      }
      continue;
    }

    if (!isElement(child)) continue;
    if (isSkippableNoiseElement(child)) continue;

    const tag = child.tagName.toLowerCase();

    if (tag === "br") {
      out.push({ type: "lineBreak" });
      continue;
    }

    if (isMathElement(child)) {
      const extracted = extractMathFromElement(child);
      if (extracted) {
        out.push({
          type: "inlineMath",
          latex: extracted.latex,
          domMathml: extracted.domMathml,
        });
      }
      continue;
    }

    if (tag === "a") {
      const url = child.getAttribute("href") ?? "";
      const label = child.textContent?.trim() ?? "";
      if (isCitationElement(child)) {
        out.push({
          type: "citation",
          label: label || url,
          url: url || undefined,
        });
        continue;
      }
      const linkChildren = parseInlineNodes(child, inheritedStyle, options);
      if (linkChildren.length > 0) {
        out.push({
          type: "link",
          url,
          title: child.getAttribute("title") ?? undefined,
          children: linkChildren,
        });
      }
      continue;
    }

    const nextStyle: TextStyle = { ...inheritedStyle };
    if (tag === "strong" || tag === "b") nextStyle.bold = true;
    else if (tag === "em" || tag === "i") nextStyle.italic = true;
    else if (tag === "u" || tag === "ins") nextStyle.underline = true;
    else if (tag === "s" || tag === "del" || tag === "strike") nextStyle.strike = true;
    else if (tag === "code" || tag === "kbd" || tag === "samp") nextStyle.code = true;
    else if (tag === "sup") nextStyle.superscript = true;
    else if (tag === "sub") nextStyle.subscript = true;

    // Check inline CSS bold/italic/underline/strike
    if (child.style) {
      const fw = child.style.fontWeight;
      if (fw === "bold" || (Number.parseInt(fw, 10) || 0) >= 600) nextStyle.bold = true;
      if (child.style.fontStyle === "italic") nextStyle.italic = true;
      if (child.style.textDecoration?.includes("underline")) nextStyle.underline = true;
      if (child.style.textDecoration?.includes("line-through")) nextStyle.strike = true;
    }

    if (tag === "code") {
      const rawCode = child.textContent ?? "";
      if (rawCode) {
        out.push({ type: "text", text: rawCode, style: nextStyle });
      }
      continue;
    }

    out.push(...parseInlineNodes(child, nextStyle, options));
  }

  return mergeAdjacentTextRuns(out);
}

const BLOCK_TAGS = new Set([
  "p",
  "div",
  "section",
  "article",
  "header",
  "footer",
  "aside",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "ul",
  "ol",
  "pre",
  "blockquote",
  "table",
  "figure",
  "hr",
]);

function hasBlockDescendants(el: HTMLElement): boolean {
  return Array.from(el.children).some((child) => {
    const tag = child.tagName.toLowerCase();
    if (BLOCK_TAGS.has(tag)) return true;
    if (child.classList.contains("katex-display") || child.classList.contains("math-display")) {
      return true;
    }
    return hasBlockDescendants(child as HTMLElement);
  });
}

function parseList(listEl: HTMLElement, options: ParseOptions): ListBlock {
  const ordered = listEl.tagName.toLowerCase() === "ol";
  const startAttr = listEl.getAttribute("start");
  const start = startAttr ? Number.parseInt(startAttr, 10) : undefined;
  const items: ListItemNode[] = [];

  for (const child of Array.from(listEl.children)) {
    if (child.tagName.toLowerCase() !== "li") continue;
    const itemBlocks = parseBlockChildren(child as HTMLElement, options);
    items.push({ blocks: itemBlocks });
  }

  return {
    type: "list",
    ordered,
    start: Number.isFinite(start) ? start : undefined,
    items,
  };
}

function parseTable(tableEl: HTMLElement, options: ParseOptions): TableBlock {
  const rows: TableRowNode[] = [];
  const columnAligns: TextAlignment[] = [];

  const allTrs = Array.from(tableEl.querySelectorAll("tr")).filter(
    (tr) => tr.closest("table") === tableEl,
  );

  for (const tr of allTrs) {
    const inThead = Boolean(tr.closest("thead"));
    const cellEls = Array.from(tr.children).filter((c) => {
      const t = c.tagName.toLowerCase();
      return t === "th" || t === "td";
    }) as HTMLElement[];

    if (cellEls.length === 0) continue;

    const allTh = cellEls.every((c) => c.tagName.toLowerCase() === "th");
    const isHeader = inThead || allTh;

    const cells: TableCellNode[] = cellEls.map((cellEl, colIdx) => {
      const align = parseAlignment(cellEl);
      if (align && !columnAligns[colIdx]) {
        columnAligns[colIdx] = align;
      }

      let cellBlocks = parseBlockChildren(cellEl, options);
      if (cellBlocks.length === 0) {
        const inline = trimEdgeSpaces(parseInlineNodes(cellEl, {}, options), false);
        if (inline.length > 0) {
          cellBlocks = [{ type: "paragraph", alignment: align, children: inline }];
        }
      } else if (align) {
        cellBlocks = cellBlocks.map((b) =>
          b.type === "paragraph" && !b.alignment ? { ...b, alignment: align } : b,
        );
      }

      const colSpan = Number.parseInt(cellEl.getAttribute("colspan") || "1", 10);
      const rowSpan = Number.parseInt(cellEl.getAttribute("rowspan") || "1", 10);

      return {
        blocks: cellBlocks,
        alignment: align,
        isHeader: isHeader || cellEl.tagName.toLowerCase() === "th",
        colSpan: colSpan > 1 ? colSpan : undefined,
        rowSpan: rowSpan > 1 ? rowSpan : undefined,
      };
    });

    rows.push({ cells, isHeader });
  }

  return {
    type: "table",
    rows,
    columnAligns: columnAligns.length > 0 ? columnAligns : undefined,
  };
}

function parsePreWrapTextBlocks(rawText: string, detectRawLatex: boolean): BlockNode[] {
  const blocks: BlockNode[] = [];
  if (!rawText) return blocks;

  if (detectRawLatex) {
    const segments = splitTextWithLatexDelimiters(rawText);
    let inlineAcc: InlineNode[] = [];

    const flushInlineAcc = () => {
      if (inlineAcc.length === 0) return;
      // Split text runs on \n into clean paragraphs while keeping inline math attached
      const lines: InlineNode[][] = [[]];
      for (const node of inlineAcc) {
        if (node.type === "text") {
          const parts = node.text.split("\n");
          parts.forEach((part, idx) => {
            if (idx > 0) lines.push([]);
            if (part.length > 0) {
              lines[lines.length - 1].push({ type: "text", text: part, style: node.style });
            }
          });
        } else {
          lines[lines.length - 1].push(node);
        }
      }
      for (const line of lines) {
        if (line.length > 0) {
          blocks.push({ type: "paragraph", children: mergeAdjacentTextRuns(line) });
        }
      }
      inlineAcc = [];
    };

    for (const seg of segments) {
      if (seg.kind === "displayMath") {
        flushInlineAcc();
        blocks.push({ type: "math", latex: normalizeLatex(seg.content) });
      } else if (seg.kind === "inlineMath") {
        inlineAcc.push({ type: "inlineMath", latex: normalizeLatex(seg.content) });
      } else {
        inlineAcc.push({ type: "text", text: seg.content });
      }
    }
    flushInlineAcc();
    return blocks;
  }

  for (const line of rawText.split("\n")) {
    if (line.length > 0) {
      blocks.push({ type: "paragraph", children: [{ type: "text", text: line }] });
    }
  }
  return blocks;
}

export function parseBlockChildren(
  container: HTMLElement,
  options: ParseOptions = {},
): BlockNode[] {
  const blocks: BlockNode[] = [];
  let pendingInlines: InlineNode[] = [];

  const flushPendingInlines = (alignment?: TextAlignment) => {
    const cleaned = trimEdgeSpaces(
      mergeAdjacentTextRuns(pendingInlines),
      Boolean(options.preservePreWrapWhitespace),
    );
    pendingInlines = [];
    if (cleaned.length === 0) return;

    // If preservePreWrapWhitespace is active, split on newlines cleanly
    if (options.preservePreWrapWhitespace) {
      const textOnly = cleaned.every((n) => n.type === "text" || n.type === "inlineMath");
      if (textOnly) {
        const lines: InlineNode[][] = [[]];
        for (const node of cleaned) {
          if (node.type === "text") {
            const parts = node.text.split("\n");
            parts.forEach((part, i) => {
              if (i > 0) lines.push([]);
              if (part.length > 0) {
                lines[lines.length - 1].push({ type: "text", text: part, style: node.style });
              }
            });
          } else {
            lines[lines.length - 1].push(node);
          }
        }
        for (const line of lines) {
          if (line.length > 0) {
            blocks.push({ type: "paragraph", alignment, children: mergeAdjacentTextRuns(line) });
          }
        }
        return;
      }
    }

    blocks.push({
      type: "paragraph",
      alignment,
      children: cleaned,
    });
  };

  for (const child of Array.from(container.childNodes)) {
    if (isTextNode(child)) {
      const raw = child.nodeValue ?? "";
      if (options.preservePreWrapWhitespace) {
        if (raw) {
          if (options.detectRawLatexInText) {
            const segs = splitTextWithLatexDelimiters(raw);
            for (const seg of segs) {
              if (seg.kind === "displayMath") {
                flushPendingInlines();
                blocks.push({ type: "math", latex: normalizeLatex(seg.content) });
              } else if (seg.kind === "inlineMath") {
                pendingInlines.push({ type: "inlineMath", latex: normalizeLatex(seg.content) });
              } else if (seg.content) {
                pendingInlines.push({ type: "text", text: seg.content });
              }
            }
          } else {
            pendingInlines.push({ type: "text", text: raw });
          }
        }
      } else {
        const normalized = normalizeHtmlText(raw, false);
        if (normalized.trim() !== "" || pendingInlines.length > 0) {
          pendingInlines.push({ type: "text", text: normalized });
        }
      }
      continue;
    }

    if (!isElement(child)) continue;
    if (isSkippableNoiseElement(child)) continue;

    const tag = child.tagName.toLowerCase();

    // Display math
    if (
      child.classList.contains("katex-display") ||
      child.classList.contains("math-display") ||
      (tag === "div" && child.querySelector(":scope > .katex-display"))
    ) {
      flushPendingInlines();
      const mathTarget =
        child.classList.contains("katex-display") || child.classList.contains("math-display")
          ? child
          : child.querySelector<HTMLElement>(".katex-display")!;
      const extracted = extractMathFromElement(mathTarget);
      if (extracted) {
        blocks.push({
          type: "math",
          latex: extracted.latex,
          domMathml: extracted.domMathml,
        });
      }
      continue;
    }

    // Direct inline math inside block container
    if (isMathElement(child)) {
      const extracted = extractMathFromElement(child);
      if (extracted) {
        if (extracted.isDisplay) {
          flushPendingInlines();
          blocks.push({
            type: "math",
            latex: extracted.latex,
            domMathml: extracted.domMathml,
          });
        } else {
          pendingInlines.push({
            type: "inlineMath",
            latex: extracted.latex,
            domMathml: extracted.domMathml,
          });
        }
      }
      continue;
    }

    // Standalone image or button-wrapped image
    if (tag === "img") {
      flushPendingInlines();
      const imgBlock = extractImageBlock(child as HTMLImageElement);
      if (imgBlock) blocks.push(imgBlock);
      continue;
    }

    if (tag === "button") {
      const img = child.querySelector("img");
      if (img) {
        flushPendingInlines();
        const imgBlock = extractImageBlock(img as HTMLImageElement);
        if (imgBlock) blocks.push(imgBlock);
      }
      continue;
    }

    if (tag === "svg") {
      flushPendingInlines();
      const svgBlock = extractSvgAsImageBlock(child as unknown as SVGElement);
      if (svgBlock) blocks.push(svgBlock);
      continue;
    }

    if (tag === "figure") {
      flushPendingInlines();
      const caption = child.querySelector("figcaption")?.textContent?.trim();
      const img = child.querySelector("img");
      if (img) {
        const imgBlock = extractImageBlock(img as HTMLImageElement, caption);
        if (imgBlock) blocks.push(imgBlock);
      } else {
        const table = child.querySelector("table");
        if (table) {
          blocks.push(parseTable(table as HTMLElement, options));
        } else {
          blocks.push(...parseBlockChildren(child, options));
        }
      }
      continue;
    }

    if (tag === "hr") {
      flushPendingInlines();
      blocks.push({ type: "hr" });
      continue;
    }

    if (/^h[1-6]$/.test(tag)) {
      flushPendingInlines();
      const level = Number.parseInt(tag[1], 10) as HeadingBlock["level"];
      const children = trimEdgeSpaces(parseInlineNodes(child, {}, options), false);
      if (children.length > 0) {
        blocks.push({ type: "heading", level, children });
      }
      continue;
    }

    if (tag === "pre") {
      flushPendingInlines();
      blocks.push(extractCodeFromPre(child));
      continue;
    }

    if (tag === "ul" || tag === "ol") {
      flushPendingInlines();
      blocks.push(parseList(child, options));
      continue;
    }

    if (tag === "blockquote") {
      flushPendingInlines();
      const innerBlocks = parseBlockChildren(child, options);
      if (innerBlocks.length > 0) {
        blocks.push({ type: "blockquote", blocks: innerBlocks });
      }
      continue;
    }

    if (tag === "table") {
      flushPendingInlines();
      blocks.push(parseTable(child, options));
      continue;
    }

    if (tag === "p") {
      flushPendingInlines();
      // Check if paragraph contains ONLY display math or ONLY an image
      const nonEmptyChildren = Array.from(child.childNodes).filter((n) => {
        if (isTextNode(n)) return (n.nodeValue ?? "").trim().length > 0;
        if (isElement(n)) return !isSkippableNoiseElement(n);
        return false;
      });
      if (nonEmptyChildren.length === 1 && isElement(nonEmptyChildren[0])) {
        const sole = nonEmptyChildren[0];
        if (sole.tagName.toLowerCase() === "img") {
          const imgBlock = extractImageBlock(sole as HTMLImageElement);
          if (imgBlock) {
            blocks.push(imgBlock);
            continue;
          }
        }
        if (
          isMathElement(sole) &&
          (sole.classList.contains("katex-display") ||
            sole.classList.contains("math-display") ||
            sole.getAttribute("display") === "block")
        ) {
          const extracted = extractMathFromElement(sole);
          if (extracted) {
            blocks.push({
              type: "math",
              latex: extracted.latex,
              domMathml: extracted.domMathml,
            });
            continue;
          }
        }
      }

      const alignment = parseAlignment(child);
      const inline = trimEdgeSpaces(parseInlineNodes(child, {}, options), false);
      if (inline.length > 0) {
        blocks.push({ type: "paragraph", alignment, children: inline });
      }
      continue;
    }

    if (tag === "div" || tag === "section" || tag === "article" || tag === "aside") {
      if (child.classList.contains("whitespace-pre-wrap")) {
        flushPendingInlines();
        if (!hasBlockDescendants(child)) {
          blocks.push(
            ...parsePreWrapTextBlocks(
              child.textContent ?? "",
              Boolean(options.detectRawLatexInText),
            ),
          );
          continue;
        }
      }

      if (hasBlockDescendants(child) || child.querySelector("img, pre, table, ul, ol, .katex-display, blockquote")) {
        flushPendingInlines();
        blocks.push(...parseBlockChildren(child, options));
      } else {
        const inline = trimEdgeSpaces(parseInlineNodes(child, {}, options), false);
        if (inline.length > 0) {
          flushPendingInlines();
          blocks.push({
            type: "paragraph",
            alignment: parseAlignment(child),
            children: inline,
          });
        }
      }
      continue;
    }

    // Other inline element directly inside block container
    if (tag === "br") {
      pendingInlines.push({ type: "lineBreak" });
      continue;
    }

    const tempWrap = parseInlineNodes(
      createInlineWrapperFragment(child),
      {},
      options,
    );
    pendingInlines.push(...tempWrap);
  }

  flushPendingInlines();
  return blocks;
}

function createInlineWrapperFragment(el: HTMLElement): DocumentFragment {
  const frag = el.ownerDocument.createDocumentFragment();
  frag.appendChild(el.cloneNode(true));
  return frag;
}
