import { InlineMathNode, InlineNode, TextRunNode } from "../types/ast";

/**
 * Clean up common LaTeX quirks from ChatGPT / KaTeX annotations so Temml parses cleanly.
 */
export function normalizeLatex(raw: string): string {
  let tex = raw.trim();

  // Strip outer display/inline wrappers if accidentally captured inside annotation
  if (tex.startsWith("$$") && tex.endsWith("$$") && tex.length > 4) {
    tex = tex.slice(2, -2).trim();
  } else if (tex.startsWith("\\[") && tex.endsWith("\\]") && tex.length > 4) {
    tex = tex.slice(2, -2).trim();
  } else if (tex.startsWith("\\(") && tex.endsWith("\\)") && tex.length > 4) {
    tex = tex.slice(2, -2).trim();
  }

  // KaTeX sometimes emits \displaystyle at start of inline annotation; keep valid
  // Normalize \bm{...} -> \boldsymbol{...} (Temml supports \boldsymbol better)
  tex = tex.replace(/\\bm\b/g, "\\boldsymbol");

  // Normalize \iff / \implies / \impliedby if needed (Temml supports these, but \xrightarrow etc. work fine)
  // Replace non-breaking spaces in LaTeX text
  tex = tex.replace(/\u00a0/g, " ");

  return tex;
}

export interface TextSegment {
  kind: "text" | "inlineMath" | "displayMath";
  content: string;
}

/**
 * Splits plain text (e.g. from user prompts where KaTeX wasn't executed) into text and LaTeX math segments.
 * Carefully avoids false positives on currency like "$50 and $100".
 */
export function splitTextWithLatexDelimiters(text: string): TextSegment[] {
  const segments: TextSegment[] = [];
  // Matches:
  // 1. $$...$$
  // 2. \[...\]
  // 3. \(...\)
  // 4. $...$ (must not start/end with space, must not be pure currency like "$50" followed by another "$100")
  const pattern = /(\$\$[\s\S]+?\$\$|\\\[[\s\S]+?\\\]|\\\([\s\S]+?\\\)|\$(?!\s)(?:\\.|[^$\n\\])+?(?<!\s)\$)/g;

  let lastIndex = 0;
  let match: RegExpExecArray | null;

  while ((match = pattern.exec(text)) !== null) {
    const token = match[0];
    const start = match.index;

    // Heuristic guard against currency pairs like "between $50 and $100"
    if (token.startsWith("$") && !token.startsWith("$$")) {
      const inner = token.slice(1, -1);
      if (isLikelyCurrencySpan(inner, text, start, start + token.length)) {
        continue;
      }
    }

    if (start > lastIndex) {
      segments.push({ kind: "text", content: text.slice(lastIndex, start) });
    }

    if (token.startsWith("$$") || token.startsWith("\\[")) {
      const inner = token.slice(2, -2).trim();
      if (inner) {
        segments.push({ kind: "displayMath", content: inner });
      }
    } else if (token.startsWith("\\(")) {
      const inner = token.slice(2, -2).trim();
      if (inner) {
        segments.push({ kind: "inlineMath", content: inner });
      }
    } else {
      const inner = token.slice(1, -1).trim();
      if (inner) {
        segments.push({ kind: "inlineMath", content: inner });
      }
    }

    lastIndex = start + token.length;
  }

  if (lastIndex < text.length) {
    segments.push({ kind: "text", content: text.slice(lastIndex) });
  }

  return segments;
}

function isLikelyCurrencySpan(
  inner: string,
  fullText: string,
  start: number,
  end: number,
): boolean {
  // e.g. "$50 to $100" -> inner is "50 to " (starts with digits followed by space/words)
  if (/^\d+(?:[.,]\d+)?\s+[a-zA-Z]/.test(inner)) {
    return true;
  }
  // Single number "$50" wouldn't match closing $, unless another "$100" exists later, making inner "50 ... "
  if (/^\d[\d,.\s]*$/.test(inner) && !/[=+\-*/^_\\{}]/.test(inner)) {
    const after = fullText.slice(end, end + 8);
    if (/^\d/.test(after) || start > 0 && /\d/.test(fullText[start - 1])) {
      return true;
    }
    // Pure number in $50$ is rarely LaTeX if followed by digits, otherwise allow single-char/math expressions
    if (/^\d+(?:\.\d{2})?$/.test(inner.trim())) {
      return true;
    }
  }
  return false;
}

export function inlineTextToNodes(
  text: string,
  style?: TextRunNode["style"],
): InlineNode[] {
  const segs = splitTextWithLatexDelimiters(text);
  const out: InlineNode[] = [];
  for (const seg of segs) {
    if (seg.kind === "text") {
      if (seg.content.length > 0) {
        out.push({ type: "text", text: seg.content, style });
      }
    } else {
      const mathNode: InlineMathNode = {
        type: "inlineMath",
        latex: normalizeLatex(seg.content),
      };
      out.push(mathNode);
    }
  }
  return out;
}
