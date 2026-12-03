import temml from "temml";
import { convertToXmlComponent, ImportedXmlComponent } from "docx";
import { MathBlock, TableBlock, TableCellNode, TableRowNode, TextAlignment } from "../types/ast";
import { normalizeLatex } from "./latex-normalizer";
import { logWarn } from "../core/error-handler";

export interface XmlAstNode {
  type: "element" | "text";
  name?: string;
  attributes?: Record<string, string>;
  elements?: XmlAstNode[];
  text?: string;
}

interface MmlNode {
  tag: string;
  attrs: Record<string, string>;
  children: MmlNode[];
  text: string;
}

const MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const NARY_OPERATORS = new Set([
  "∑",
  "∏",
  "∐",
  "∫",
  "∬",
  "∭",
  "∮",
  "∯",
  "∰",
  "⋃",
  "⋂",
  "⋁",
  "⋀",
  "⨁",
  "⨂",
]);

const UNDER_OVER_NARY = new Set(["∑", "∏", "∐", "⋃", "⋂", "⋁", "⋀", "⨁", "⨂"]);

const UPRIGHT_FUNCTIONS = new Set([
  "sin",
  "cos",
  "tan",
  "sec",
  "csc",
  "cot",
  "arcsin",
  "arccos",
  "arctan",
  "sinh",
  "cosh",
  "tanh",
  "coth",
  "log",
  "ln",
  "lg",
  "exp",
  "lim",
  "limsup",
  "liminf",
  "sup",
  "inf",
  "max",
  "min",
  "argmax",
  "argmin",
  "det",
  "dim",
  "ker",
  "gcd",
  "lcm",
  "deg",
  "hom",
  "Pr",
  "mod",
  "if",
  "otherwise",
]);

const ACCENT_COMBINING_MAP: Record<string, string> = {
  "^": "\u0302",
  "\u02C6": "\u0302",
  "\u0302": "\u0302",
  "~": "\u0303",
  "\u02DC": "\u0303",
  "\u0303": "\u0303",
  "¯": "\u0304",
  "‾": "\u0304",
  "\u0304": "\u0304",
  "\u2192": "\u20D7",
  "\u20D7": "\u20D7",
  "←": "\u20D6",
  "↔": "\u20E1",
  "˙": "\u0307",
  ".": "\u0307",
  "\u0307": "\u0307",
  "¨": "\u0308",
  "\u0308": "\u0308",
  "ˇ": "\u030C",
  "\u030C": "\u030C",
  "˘": "\u0306",
  "\u0306": "\u0306",
  "´": "\u0301",
  "`": "\u0300",
};

const OPEN_DELIMITERS = new Set(["(", "[", "{", "|", "‖", "⟨", "⌈", "⌊"]);
const CLOSE_DELIMITERS = new Set([")", "]", "}", "|", "‖", "⟩", "⌉", "⌋"]);

function el(
  name: string,
  attributes?: Record<string, string>,
  elements?: XmlAstNode[],
): XmlAstNode {
  const node: XmlAstNode = { type: "element", name };
  if (attributes && Object.keys(attributes).length > 0) {
    node.attributes = attributes;
  }
  if (elements && elements.length > 0) {
    node.elements = elements;
  }
  return node;
}

function txt(text: string): XmlAstNode {
  return { type: "text", text };
}

function ctrlPr(fontSizeHalfPt?: number): XmlAstNode {
  if (fontSizeHalfPt) {
    const sz = String(fontSizeHalfPt);
    return el("m:ctrlPr", undefined, [
      el("w:rPr", undefined, [
        el("w:sz", { "w:val": sz }),
        el("w:szCs", { "w:val": sz }),
      ]),
    ]);
  }
  return el("m:ctrlPr");
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) =>
      String.fromCodePoint(Number.parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_m, dec) =>
      String.fromCodePoint(Number.parseInt(dec, 10)),
    )
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&nbsp;/g, "\u00A0")
    .replace(/&amp;/g, "&");
}

/**
 * Lightweight, spec-safe XML parser for MathML strings (works identically in browser and Node).
 */
export function parseMathmlXml(xmlString: string): MmlNode | null {
  const root: MmlNode = { tag: "__root__", attrs: {}, children: [], text: "" };
  const stack: MmlNode[] = [root];

  const tokenRegex = /<!--[\s\S]*?-->|<\/([a-zA-Z0-9:_-]+)\s*>|<([a-zA-Z0-9:_-]+)((?:\s+[^\s=/>]+(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s/>]+))?)*)\s*(\/?)>|([^<]+)/g;
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(xmlString)) !== null) {
    const [, closeTag, openTag, rawAttrs, selfClosing, rawText] = match;
    const current = stack[stack.length - 1];

    if (closeTag) {
      const localClose = stripPrefix(closeTag).toLowerCase();
      for (let i = stack.length - 1; i >= 1; i--) {
        if (stack[i].tag === localClose) {
          stack.length = i;
          break;
        }
      }
    } else if (openTag) {
      const attrs: Record<string, string> = {};
      if (rawAttrs) {
        const attrRegex = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s/>]+))/g;
        let attrMatch: RegExpExecArray | null;
        while ((attrMatch = attrRegex.exec(rawAttrs)) !== null) {
          const val = attrMatch[2] ?? attrMatch[3] ?? attrMatch[4] ?? "";
          attrs[attrMatch[1]] = decodeXmlEntities(val);
        }
      }
      const node: MmlNode = {
        tag: stripPrefix(openTag).toLowerCase(),
        attrs,
        children: [],
        text: "",
      };
      current.children.push(node);
      if (!selfClosing) {
        stack.push(node);
      }
    } else if (rawText !== undefined) {
      const decoded = decodeXmlEntities(rawText);
      if (decoded) {
        current.text += decoded;
      }
    }
  }

  return findFirstMathNode(root);
}

function stripPrefix(tag: string): string {
  const idx = tag.indexOf(":");
  return idx >= 0 ? tag.slice(idx + 1) : tag;
}

function findFirstMathNode(node: MmlNode): MmlNode | null {
  if (node.tag === "math") return node;
  for (const child of node.children) {
    const found = findFirstMathNode(child);
    if (found) return found;
  }
  return null;
}

function getAllText(node: MmlNode): string {
  let s = node.text;
  for (const c of node.children) {
    s += getAllText(c);
  }
  return s;
}

function makeMathRun(
  text: string,
  options: { normal?: boolean; sty?: "p" | "b" | "bi" | "i"; fontSizeHalfPt?: number } = {},
): XmlAstNode[] {
  // Strip Unicode invisible function application (\u2061) and invisible times (\u2062)
  // which render as stray tofu boxes in some Word font configurations
  const cleaned = text.replace(/[\u2061\u2062\u2063\u2064]/g, "");
  if (!cleaned) return [];

  const rChildren: XmlAstNode[] = [];
  if (options.normal || options.sty) {
    const rPrChildren: XmlAstNode[] = [];
    if (options.normal) {
      rPrChildren.push(el("m:nor"));
    } else if (options.sty) {
      rPrChildren.push(el("m:sty", { "m:val": options.sty }));
    }
    rChildren.push(el("m:rPr", undefined, rPrChildren));
  }
  if (options.fontSizeHalfPt) {
    const sz = String(options.fontSizeHalfPt);
    rChildren.push(
      el("w:rPr", undefined, [
        el("w:sz", { "w:val": sz }),
        el("w:szCs", { "w:val": sz }),
      ]),
    );
  }
  rChildren.push(el("m:t", { "xml:space": "preserve" }, [txt(cleaned)]));
  return [el("m:r", undefined, rChildren)];
}

const NARY_STOP_OPERATORS = new Set([
  "+",
  "-",
  "−",
  "±",
  "∓",
  "=",
  "≠",
  "<",
  ">",
  "≤",
  "≥",
  "≈",
  "≡",
  "∼",
  "≃",
  "≅",
  "∝",
  "→",
  "←",
  "↔",
  "⇒",
  "⇐",
  "⇔",
  "↦",
  ",",
  ";",
  ":",
  ")",
  "]",
  "}",
  "⟩",
  "⌉",
  "⌋",
  "‖",
  "|",
]);

interface NarySpec {
  chr: string;
  limLoc: "undOvr" | "subSup";
  sub?: MmlNode;
  sup?: MmlNode;
}

function extractNarySpec(node: MmlNode): NarySpec | null {
  const inner = unwrapSingleMrow(node);
  if (inner.tag === "mo") {
    const chr = getAllText(inner).trim();
    if (NARY_OPERATORS.has(chr)) {
      return {
        chr,
        limLoc: UNDER_OVER_NARY.has(chr) ? "undOvr" : "subSup",
      };
    }
    return null;
  }

  if (
    inner.tag !== "msub" &&
    inner.tag !== "msup" &&
    inner.tag !== "msubsup" &&
    inner.tag !== "munder" &&
    inner.tag !== "mover" &&
    inner.tag !== "munderover"
  ) {
    return null;
  }

  const base = inner.children[0];
  if (!base) return null;
  const chr = getAllText(unwrapSingleMrow(base)).trim();
  if (!NARY_OPERATORS.has(chr)) return null;

  const isUnderOverTag = inner.tag === "munder" || inner.tag === "mover" || inner.tag === "munderover";
  const limLoc: "undOvr" | "subSup" =
    isUnderOverTag || UNDER_OVER_NARY.has(chr) ? "undOvr" : "subSup";

  if (inner.tag === "msub" || inner.tag === "munder") {
    return { chr, limLoc, sub: inner.children[1] };
  }
  if (inner.tag === "msup" || inner.tag === "mover") {
    return { chr, limLoc, sup: inner.children[1] };
  }
  return { chr, limLoc, sub: inner.children[1], sup: inner.children[2] };
}

function buildNaryElement(spec: NarySpec, operandAst: XmlAstNode[]): XmlAstNode {
  const prChildren: XmlAstNode[] = [
    el("m:chr", { "m:val": spec.chr }),
    el("m:limLoc", { "m:val": spec.limLoc }),
  ];
  if (!spec.sub) {
    prChildren.push(el("m:subHide", { "m:val": "on" }));
  }
  if (!spec.sup) {
    prChildren.push(el("m:supHide", { "m:val": "on" }));
  }
  prChildren.push(ctrlPr());

  const safeOperand = operandAst.length > 0 ? operandAst : makeMathRun("\u200B");

  return el("m:nary", undefined, [
    el("m:naryPr", undefined, prChildren),
    el("m:sub", undefined, spec.sub ? convertMathmlNode(spec.sub) : []),
    el("m:sup", undefined, spec.sup ? convertMathmlNode(spec.sup) : []),
    el("m:e", undefined, safeOperand),
  ]);
}

function isNaryStopNode(node: MmlNode, isImmediateNext: boolean): boolean {
  const inner = unwrapSingleMrow(node);
  if (inner.tag !== "mo") return false;
  const op = getAllText(inner).trim();
  if (!op) return false;
  // Allow unary prefix +/- right after an n-ary operator (e.g. \int -x dx)
  if (isImmediateNext && inner.attrs.form === "prefix" && (op === "-" || op === "−" || op === "+")) {
    return false;
  }
  return NARY_STOP_OPERATORS.has(op);
}

function extractEmptyBaseScript(
  node: MmlNode,
): { sub?: MmlNode; sup?: MmlNode } | null {
  const inner = unwrapSingleMrow(node);
  if (inner.tag !== "msub" && inner.tag !== "msup" && inner.tag !== "msubsup") {
    return null;
  }
  const base = inner.children[0];
  const baseAst = base ? convertMathmlNode(base) : [];
  if (baseAst.length > 0) return null;

  if (inner.tag === "msub") {
    return { sub: inner.children[1] };
  }
  if (inner.tag === "msup") {
    return { sup: inner.children[1] };
  }
  return { sub: inner.children[1], sup: inner.children[2] };
}

function convertChildrenList(nodes: MmlNode[]): XmlAstNode[] {
  const out: XmlAstNode[] = [];

  for (let i = 0; i < nodes.length; i++) {
    const child = nodes[i];

    // 1. Combine empty-base script (e.g., Temml's {}_2 F_1 -> <msub><mrow/><mn>2</mn></msub><msub><mi>F</mi><mn>1</mn></msub>)
    // with the immediately following node into a native Word <m:sPre> prescript.
    const emptyBaseScript = extractEmptyBaseScript(child);
    if (emptyBaseScript && i + 1 < nodes.length) {
      const targetAst = convertMathmlNode(nodes[i + 1]);
      if (targetAst.length > 0) {
        out.push(
          el("m:sPre", undefined, [
            el("m:sPrePr", undefined, [ctrlPr()]),
            el("m:sub", undefined, emptyBaseScript.sub ? convertMathmlNode(emptyBaseScript.sub) : []),
            el("m:sup", undefined, emptyBaseScript.sup ? convertMathmlNode(emptyBaseScript.sup) : []),
            el("m:e", undefined, targetAst),
          ]),
        );
        i++;
        continue;
      }
    }

    // 2. Group n-ary operators (sum, prod, int, oint, iiint, etc.) with their operand inside <m:e>
    // so Word does not render an empty dotted placeholder box next to the operator.
    const narySpec = extractNarySpec(child);
    if (narySpec) {
      const operandNodes: MmlNode[] = [];
      let j = i + 1;
      while (j < nodes.length) {
        if (isNaryStopNode(nodes[j], j === i + 1)) {
          break;
        }
        operandNodes.push(nodes[j]);
        j++;
      }
      const operandAst = operandNodes.length > 0 ? convertChildrenList(operandNodes) : [];
      out.push(buildNaryElement(narySpec, operandAst));
      i = j - 1;
      continue;
    }

    const converted = convertMathmlNode(child);
    out.push(...converted);
  }

  return out;
}

function isStretchyFenceOp(node: MmlNode): boolean {
  if (node.tag !== "mo") return false;
  const text = getAllText(node).trim();
  const isFenceAttr = node.attrs.fence === "true";
  const isStretchy = node.attrs.stretchy === "true";
  if (isFenceAttr && (isStretchy || text === "" || OPEN_DELIMITERS.has(text) || CLOSE_DELIMITERS.has(text))) {
    return true;
  }
  return false;
}

function shouldWrapAsDelimiter(children: MmlNode[]): boolean {
  if (children.length < 2) return false;
  const first = children[0];
  const last = children[children.length - 1];
  if (!isStretchyFenceOp(first) || !isStretchyFenceOp(last)) return false;

  const openTxt = getAllText(first).trim();
  const closeTxt = getAllText(last).trim();
  if (!openTxt && !closeTxt) return false;

  // Always use <m:d> if explicitly stretchy, asymmetric (e.g. cases "{..."), or contains tall elements
  if (first.attrs.stretchy === "true" || last.attrs.stretchy === "true") {
    return true;
  }
  const hasTallInner = children.slice(1, -1).some(containsTallMathElement);
  return hasTallInner;
}

function containsTallMathElement(node: MmlNode): boolean {
  if (
    node.tag === "mtable" ||
    node.tag === "mfrac" ||
    node.tag === "mroot" ||
    node.tag === "msqrt" ||
    node.tag === "munderover" ||
    node.tag === "msubsup" ||
    node.tag === "stack"
  ) {
    return true;
  }
  return node.children.some(containsTallMathElement);
}

function unwrapSingleMrow(node: MmlNode): MmlNode {
  let curr = node;
  while (
    (curr.tag === "mrow" || curr.tag === "mstyle" || curr.tag === "mpadded") &&
    curr.children.length === 1 &&
    !curr.text.trim()
  ) {
    curr = curr.children[0];
  }
  return curr;
}

function mapMathVariant(variant: string | undefined): "p" | "b" | "bi" | "i" | undefined {
  if (!variant) return undefined;
  switch (variant) {
    case "normal":
      return "p";
    case "bold":
      return "b";
    case "bold-italic":
      return "bi";
    case "italic":
      return "i";
    default:
      return undefined;
  }
}

function convertMathmlNode(node: MmlNode): XmlAstNode[] {
  switch (node.tag) {
    case "annotation":
    case "annotation-xml":
    case "maligngroup":
    case "malignmark":
      return [];

    case "semantics": {
      const presentation = node.children.find(
        (c) => c.tag !== "annotation" && c.tag !== "annotation-xml",
      );
      return presentation ? convertMathmlNode(presentation) : [];
    }

    case "math":
    case "mstyle":
    case "mpadded":
      return convertChildrenList(node.children);

    case "mphantom":
      return [
        el("m:phant", undefined, [
          el("m:phantPr", undefined, [el("m:show", { "m:val": "off" }), ctrlPr()]),
          el("m:e", undefined, convertChildrenList(node.children)),
        ]),
      ];

    case "mrow": {
      if (shouldWrapAsDelimiter(node.children)) {
        const openTxt = getAllText(node.children[0]).trim();
        const closeTxt = getAllText(node.children[node.children.length - 1]).trim();
        const inner = node.children.slice(1, -1);
        return [
          el("m:d", undefined, [
            el("m:dPr", undefined, [
              el("m:begChr", { "m:val": openTxt }),
              el("m:endChr", { "m:val": closeTxt }),
              ctrlPr(),
            ]),
            el("m:e", undefined, convertChildrenList(inner)),
          ]),
        ];
      }
      return convertChildrenList(node.children);
    }

    case "mfenced": {
      const open = node.attrs.open ?? "(";
      const close = node.attrs.close ?? ")";
      const seps = node.attrs.separators ?? ",";
      const elements: XmlAstNode[] = [
        el("m:dPr", undefined, [
          el("m:begChr", { "m:val": open }),
          el("m:endChr", { "m:val": close }),
          ...(seps ? [el("m:sepChr", { "m:val": seps[0] })] : []),
          ctrlPr(),
        ]),
      ];
      for (const c of node.children) {
        elements.push(el("m:e", undefined, convertMathmlNode(c)));
      }
      if (node.children.length === 0) {
        elements.push(el("m:e"));
      }
      return [el("m:d", undefined, elements)];
    }

    case "mtext": {
      const text = getAllText(node).replace(/\u00A0/g, " ");
      return makeMathRun(text, { normal: true });
    }

    case "mi": {
      const text = getAllText(node);
      const sty =
        mapMathVariant(node.attrs.mathvariant) ??
        (UPRIGHT_FUNCTIONS.has(text.trim()) ? "p" : undefined);
      return makeMathRun(text, { sty });
    }

    case "mn": {
      const text = getAllText(node);
      return makeMathRun(text);
    }

    case "mo": {
      const text = getAllText(node);
      const sty = mapMathVariant(node.attrs.mathvariant);
      return makeMathRun(text, { sty });
    }

    case "ms": {
      const lq = node.attrs.lquote ?? '"';
      const rq = node.attrs.rquote ?? '"';
      return makeMathRun(`${lq}${getAllText(node)}${rq}`, { normal: true });
    }

    case "mspace": {
      const width = node.attrs.width ?? "";
      if (!width) return [];
      const emMatch = width.match(/([\d.]+)/);
      const val = emMatch ? Number.parseFloat(emMatch[1]) : 0;
      if (val >= 0.4) {
        return makeMathRun("  ", { normal: true });
      }
      if (val >= 0.15) {
        return makeMathRun(" ", { normal: true });
      }
      return [];
    }

    case "mfrac": {
      const [num, den] = node.children;
      const lt = (node.attrs.linethickness ?? "").trim().toLowerCase();
      const isNoBar = lt === "0" || lt === "0px" || lt === "0pt" || lt === "0em";
      const isSkewed = node.attrs.bevelled === "true";
      const fType = isNoBar ? "noBar" : isSkewed ? "skw" : "bar";

      return [
        el("m:f", undefined, [
          el("m:fPr", undefined, [el("m:type", { "m:val": fType }), ctrlPr()]),
          el("m:num", undefined, num ? convertMathmlNode(num) : []),
          el("m:den", undefined, den ? convertMathmlNode(den) : []),
        ]),
      ];
    }

    case "msqrt": {
      return [
        el("m:rad", undefined, [
          el("m:radPr", undefined, [el("m:degHide", { "m:val": "on" }), ctrlPr()]),
          el("m:deg"),
          el("m:e", undefined, convertChildrenList(node.children)),
        ]),
      ];
    }

    case "mroot": {
      const [base, deg] = node.children;
      return [
        el("m:rad", undefined, [
          el("m:radPr", undefined, [el("m:degHide", { "m:val": "off" }), ctrlPr()]),
          el("m:deg", undefined, deg ? convertMathmlNode(deg) : []),
          el("m:e", undefined, base ? convertMathmlNode(base) : []),
        ]),
      ];
    }

    case "msub": {
      const [base, sub] = node.children;
      const nary = extractNarySpec(node);
      if (nary) {
        return [buildNaryElement(nary, [])];
      }
      const baseAst = base ? convertMathmlNode(base) : [];
      return [
        el("m:sSub", undefined, [
          el("m:sSubPr", undefined, [ctrlPr()]),
          el("m:e", undefined, baseAst.length > 0 ? baseAst : makeMathRun("\u200B")),
          el("m:sub", undefined, sub ? convertMathmlNode(sub) : []),
        ]),
      ];
    }

    case "msup": {
      const [base, sup] = node.children;
      const nary = extractNarySpec(node);
      if (nary) {
        return [buildNaryElement(nary, [])];
      }
      const baseAst = base ? convertMathmlNode(base) : [];
      return [
        el("m:sSup", undefined, [
          el("m:sSupPr", undefined, [ctrlPr()]),
          el("m:e", undefined, baseAst.length > 0 ? baseAst : makeMathRun("\u200B")),
          el("m:sup", undefined, sup ? convertMathmlNode(sup) : []),
        ]),
      ];
    }

    case "msubsup": {
      const [base, sub, sup] = node.children;
      const nary = extractNarySpec(node);
      if (nary) {
        return [buildNaryElement(nary, [])];
      }
      const baseAst = base ? convertMathmlNode(base) : [];
      return [
        el("m:sSubSup", undefined, [
          el("m:sSubSupPr", undefined, [ctrlPr()]),
          el("m:e", undefined, baseAst.length > 0 ? baseAst : makeMathRun("\u200B")),
          el("m:sub", undefined, sub ? convertMathmlNode(sub) : []),
          el("m:sup", undefined, sup ? convertMathmlNode(sup) : []),
        ]),
      ];
    }

    case "munder": {
      const [base, under] = node.children;
      const baseTxt = base ? getAllText(unwrapSingleMrow(base)).trim() : "";
      const underTxt = under ? getAllText(unwrapSingleMrow(under)).trim() : "";

      const nary = extractNarySpec(node);
      if (nary) {
        return [buildNaryElement(nary, [])];
      }

      if (underTxt === "_" || underTxt === "‾" || underTxt === "¯" || underTxt === "̲") {
        return [
          el("m:bar", undefined, [
            el("m:barPr", undefined, [el("m:pos", { "m:val": "bot" }), ctrlPr()]),
            el("m:e", undefined, base ? convertMathmlNode(base) : []),
          ]),
        ];
      }

      if (underTxt === "⏟") {
        return [
          el("m:groupChr", undefined, [
            el("m:groupChrPr", undefined, [
              el("m:chr", { "m:val": "⏟" }),
              el("m:pos", { "m:val": "bot" }),
              el("m:vertJc", { "m:val": "top" }),
              ctrlPr(),
            ]),
            el("m:e", undefined, base ? convertMathmlNode(base) : []),
          ]),
        ];
      }

      return [
        el("m:limLow", undefined, [
          el("m:limLowPr", undefined, [ctrlPr()]),
          el("m:e", undefined, base ? convertMathmlNode(base) : []),
          el("m:lim", undefined, under ? convertMathmlNode(under) : []),
        ]),
      ];
    }

    case "mover": {
      const [base, over] = node.children;
      const baseTxt = base ? getAllText(unwrapSingleMrow(base)).trim() : "";
      const overTxt = over ? getAllText(unwrapSingleMrow(over)).trim() : "";

      const nary = extractNarySpec(node);
      if (nary) {
        return [buildNaryElement(nary, [])];
      }

      if (overTxt === "⏞") {
        return [
          el("m:groupChr", undefined, [
            el("m:groupChrPr", undefined, [
              el("m:chr", { "m:val": "⏞" }),
              el("m:pos", { "m:val": "top" }),
              el("m:vertJc", { "m:val": "bot" }),
              ctrlPr(),
            ]),
            el("m:e", undefined, base ? convertMathmlNode(base) : []),
          ]),
        ];
      }

      if ((overTxt === "¯" || overTxt === "‾") && baseTxt.length > 1) {
        return [
          el("m:bar", undefined, [
            el("m:barPr", undefined, [el("m:pos", { "m:val": "top" }), ctrlPr()]),
            el("m:e", undefined, base ? convertMathmlNode(base) : []),
          ]),
        ];
      }

      const combining = ACCENT_COMBINING_MAP[overTxt];
      if (combining) {
        return [
          el("m:acc", undefined, [
            el("m:accPr", undefined, [el("m:chr", { "m:val": combining }), ctrlPr()]),
            el("m:e", undefined, base ? convertMathmlNode(base) : []),
          ]),
        ];
      }

      return [
        el("m:limUpp", undefined, [
          el("m:limUppPr", undefined, [ctrlPr()]),
          el("m:e", undefined, base ? convertMathmlNode(base) : []),
          el("m:lim", undefined, over ? convertMathmlNode(over) : []),
        ]),
      ];
    }

    case "munderover": {
      const [base, under, over] = node.children;
      const baseTxt = base ? getAllText(unwrapSingleMrow(base)).trim() : "";

      const nary = extractNarySpec(node);
      if (nary) {
        return [buildNaryElement(nary, [])];
      }

      const limLowNode = el("m:limLow", undefined, [
        el("m:limLowPr", undefined, [ctrlPr()]),
        el("m:e", undefined, base ? convertMathmlNode(base) : []),
        el("m:lim", undefined, under ? convertMathmlNode(under) : []),
      ]);

      return [
        el("m:limUpp", undefined, [
          el("m:limUppPr", undefined, [ctrlPr()]),
          el("m:e", undefined, [limLowNode]),
          el("m:lim", undefined, over ? convertMathmlNode(over) : []),
        ]),
      ];
    }

    case "mtable": {
      const rows = node.children.filter((c) => c.tag === "mtr" || c.tag === "mlabeledtr");
      let maxCols = 0;
      const colAligns: ("left" | "center" | "right")[] = [];

      const tableAttrAligns = (node.attrs.columnalign ?? "")
        .trim()
        .split(/\s+/)
        .filter(Boolean);

      const rawCellAsts: XmlAstNode[][][] = [];
      for (const row of rows) {
        const rawCells = row.children.filter((c) => c.tag === "mtd");
        // Skip equation number label in mlabeledtr (first child)
        const cells = row.tag === "mlabeledtr" ? rawCells.slice(1) : rawCells;
        if (cells.length > maxCols) maxCols = cells.length;

        const cellAsts = cells.map((cell, colIdx) => {
          if (!colAligns[colIdx]) {
            const cls = cell.attrs.class ?? "";
            const cellAlign = cell.attrs.columnalign ?? tableAttrAligns[colIdx] ?? "";
            if (cls.includes("tml-left") || cellAlign === "left") {
              colAligns[colIdx] = "left";
            } else if (cls.includes("tml-right") || cellAlign === "right") {
              colAligns[colIdx] = "right";
            } else {
              colAligns[colIdx] = "center";
            }
          }
          return convertChildrenList(cell.children);
        });

        rawCellAsts.push(cellAsts);
      }

      const rawColCount = Math.max(1, maxCols);
      // Determine which columns have at least one non-empty cell across all rows.
      // Dropping all-empty columns (e.g., leading `&` on every line of `aligned`)
      // eliminates unwanted placeholder squares and aligns lines cleanly on the left.
      const nonEmptyColIndices: number[] = [];
      for (let c = 0; c < rawColCount; c++) {
        const hasContent = rawCellAsts.some((r) => (r[c]?.length ?? 0) > 0);
        if (hasContent) {
          nonEmptyColIndices.push(c);
        }
      }
      if (nonEmptyColIndices.length === 0) {
        nonEmptyColIndices.push(0);
      }

      const mrElements: XmlAstNode[] = rawCellAsts.map((rowCells) => {
        const eNodes = nonEmptyColIndices.map((colIdx) => {
          const ast = rowCells[colIdx] ?? [];
          // Never emit an empty <m:e/> inside <m:mr>, as DOCX renderers draw a □ placeholder box
          return el("m:e", undefined, ast.length > 0 ? ast : makeMathRun("\u200B"));
        });
        return el("m:mr", undefined, eNodes);
      });

      const mcNodes: XmlAstNode[] = nonEmptyColIndices.map((colIdx) =>
        el("m:mc", undefined, [
          el("m:mcPr", undefined, [
            el("m:count", { "m:val": "1" }),
            el("m:mcJc", { "m:val": colAligns[colIdx] ?? "center" }),
          ]),
        ]),
      );

      return [
        el("m:m", undefined, [
          el("m:mPr", undefined, [
            el("m:baseJc", { "m:val": "center" }),
            el("m:plcHide", { "m:val": "on" }),
            el("m:mcs", undefined, mcNodes),
            ctrlPr(),
          ]),
          ...mrElements,
        ]),
      ];
    }

    case "mmultiscripts": {
      // children: [base, sub1, sup1, ..., <mprescripts/>, presub1, presup1, ...]
      const preIdx = node.children.findIndex((c) => c.tag === "mprescripts");
      const base = node.children[0];
      const post = preIdx >= 0 ? node.children.slice(1, preIdx) : node.children.slice(1);
      const pre = preIdx >= 0 ? node.children.slice(preIdx + 1) : [];

      let currentAst: XmlAstNode[] = base ? convertMathmlNode(base) : [];

      if (pre.length >= 2) {
        currentAst = [
          el("m:sPre", undefined, [
            el("m:sPrePr", undefined, [ctrlPr()]),
            el("m:sub", undefined, pre[0].tag === "none" ? [] : convertMathmlNode(pre[0])),
            el("m:sup", undefined, pre[1].tag === "none" ? [] : convertMathmlNode(pre[1])),
            el("m:e", undefined, currentAst),
          ]),
        ];
      }

      for (let i = 0; i + 1 < post.length; i += 2) {
        const sub = post[i];
        const sup = post[i + 1];
        const hasSub = sub && sub.tag !== "none";
        const hasSup = sup && sup.tag !== "none";
        if (hasSub && hasSup) {
          currentAst = [
            el("m:sSubSup", undefined, [
              el("m:sSubSupPr", undefined, [ctrlPr()]),
              el("m:e", undefined, currentAst),
              el("m:sub", undefined, convertMathmlNode(sub)),
              el("m:sup", undefined, convertMathmlNode(sup)),
            ]),
          ];
        } else if (hasSub) {
          currentAst = [
            el("m:sSub", undefined, [
              el("m:sSubPr", undefined, [ctrlPr()]),
              el("m:e", undefined, currentAst),
              el("m:sub", undefined, convertMathmlNode(sub)),
            ]),
          ];
        } else if (hasSup) {
          currentAst = [
            el("m:sSup", undefined, [
              el("m:sSupPr", undefined, [ctrlPr()]),
              el("m:e", undefined, currentAst),
              el("m:sup", undefined, convertMathmlNode(sup)),
            ]),
          ];
        }
      }

      return currentAst;
    }

    case "menclose": {
      return [
        el("m:borderBox", undefined, [
          el("m:borderBoxPr", undefined, [ctrlPr()]),
          el("m:e", undefined, convertChildrenList(node.children)),
        ]),
      ];
    }

    case "none":
      return [];

    default:
      return convertChildrenList(node.children);
  }
}

export function serializeXmlAst(node: XmlAstNode): string {
  if (node.type === "text") {
    return (node.text ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  }
  const attrsStr = node.attributes
    ? Object.entries(node.attributes)
        .map(([k, v]) => {
          const esc = v
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;");
          return ` ${k}="${esc}"`;
        })
        .join("")
    : "";

  if (!node.elements || node.elements.length === 0) {
    return `<${node.name}${attrsStr}/>`;
  }
  const inner = node.elements.map(serializeXmlAst).join("");
  return `<${node.name}${attrsStr}>${inner}</${node.name}>`;
}

export interface OmmlConversionResult {
  component: ImportedXmlComponent;
  xmlAst: XmlAstNode;
  xmlString: string;
}

/**
 * Converts a LaTeX expression (and optional DOM MathML fallback) into a native
 * Word OMML component (<m:oMath> for inline or <m:oMathPara><m:oMath> for display).
 * Returns null only if both Temml and DOM MathML fail to yield valid MathML.
 */
function applyFontSizeToOmmlAst(node: XmlAstNode, fontSizeHalfPt: number): void {
  if (node.type !== "element") return;
  const sz = String(fontSizeHalfPt);
  if (node.name === "m:r") {
    const kids = node.elements ?? [];
    const hasWrPr = kids.some((k) => k.type === "element" && k.name === "w:rPr");
    if (!hasWrPr) {
      const tIdx = kids.findIndex((k) => k.type === "element" && k.name === "m:t");
      const wrPr = el("w:rPr", undefined, [
        el("w:sz", { "w:val": sz }),
        el("w:szCs", { "w:val": sz }),
      ]);
      if (tIdx >= 0) {
        kids.splice(tIdx, 0, wrPr);
      } else {
        kids.push(wrPr);
      }
      node.elements = kids;
    }
    return;
  }
  if (node.name === "m:ctrlPr") {
    node.elements = [
      el("w:rPr", undefined, [
        el("w:sz", { "w:val": sz }),
        el("w:szCs", { "w:val": sz }),
      ]),
    ];
    return;
  }
  for (const child of node.elements ?? []) {
    applyFontSizeToOmmlAst(child, fontSizeHalfPt);
  }
}

export function convertLatexToOmml(
  latex: string,
  displayMode: boolean,
  domMathml?: string,
  fontSizeHalfPt?: number,
): OmmlConversionResult | null {
  const cleanLatex = normalizeLatex(latex);
  let mathmlNode: MmlNode | null = null;

  if (cleanLatex) {
    try {
      const mmlStr = temml.renderToString(cleanLatex, {
        displayMode,
        xml: true,
        throwOnError: true,
      });
      mathmlNode = parseMathmlXml(mmlStr);
    } catch (err) {
      logWarn("math", `Temml parse failed for "${cleanLatex.slice(0, 80)}", trying DOM MathML`, err);
    }
  }

  if (!mathmlNode && domMathml) {
    mathmlNode = parseMathmlXml(domMathml);
  }

  if (!mathmlNode && cleanLatex) {
    try {
      const mmlStr = temml.renderToString(cleanLatex, {
        displayMode,
        xml: true,
        throwOnError: false,
      });
      mathmlNode = parseMathmlXml(mmlStr);
    } catch {
      // Ignore secondary fallback failure
    }
  }

  if (!mathmlNode) {
    return null;
  }

  const ommlInner = convertMathmlNode(mathmlNode);
  if (ommlInner.length === 0) {
    return null;
  }

  const oMathNode = el(
    "m:oMath",
    displayMode ? undefined : { "xmlns:m": MATH_NS, "xmlns:w": WORD_NS },
    ommlInner,
  );

  const rootAst = displayMode
    ? el("m:oMathPara", { "xmlns:m": MATH_NS, "xmlns:w": WORD_NS }, [oMathNode])
    : oMathNode;

  if (fontSizeHalfPt) {
    applyFontSizeToOmmlAst(rootAst, fontSizeHalfPt);
  }

  const component = convertToXmlComponent(rootAst as unknown as Parameters<typeof convertToXmlComponent>[0]);
  if (!component || typeof component === "string") {
    return null;
  }

  return {
    component: component as ImportedXmlComponent,
    xmlAst: rootAst,
    xmlString: serializeXmlAst(rootAst),
  };
}

function serializeMmlNode(node: MmlNode): string {
  const escText = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const attrsStr = Object.entries(node.attrs)
    .map(([k, v]) => ` ${k}="${escText(v).replace(/"/g, "&quot;")}"`)
    .join("");
  const inner =
    escText(node.text) + node.children.map((c) => serializeMmlNode(c)).join("");
  if (!inner) {
    return `<${node.tag}${attrsStr}/>`;
  }
  return `<${node.tag}${attrsStr}>${inner}</${node.tag}>`;
}

function findTopLevelBorderedMtable(
  root: MmlNode,
): { mtable: MmlNode; enclosedWithBorder: boolean } | null {
  let cur: MmlNode | undefined = root;
  let enclosedWithBorder = false;

  while (cur) {
    if (cur.tag === "mtable") {
      return { mtable: cur, enclosedWithBorder };
    }
    if (cur.tag === "semantics") {
      cur = cur.children.find((c) => c.tag !== "annotation" && c.tag !== "annotation-xml");
      continue;
    }
    if (cur.tag === "menclose") {
      const notation = (cur.attrs.notation ?? "").toLowerCase();
      if (/top|bottom|left|right|box/.test(notation)) {
        enclosedWithBorder = true;
      }
    }
    if (
      cur.tag === "math" ||
      cur.tag === "mrow" ||
      cur.tag === "mstyle" ||
      cur.tag === "mpadded" ||
      cur.tag === "menclose"
    ) {
      const nonEmpty = cur.children.filter((c) => c.tag !== "mspace");
      if (nonEmpty.length === 1) {
        cur = nonEmpty[0];
        continue;
      }
    }
    break;
  }

  return null;
}

function isPureTextMml(nodes: MmlNode[]): string | null {
  if (nodes.length === 0) return "";
  let out = "";
  for (const n of nodes) {
    const u = unwrapSingleMrow(n);
    if (u.tag === "mtext") {
      out += getAllText(u).replace(/\u00A0/g, " ");
    } else if (u.tag === "mspace") {
      out += " ";
    } else if (u.tag === "mrow" || u.tag === "mstyle") {
      const sub = isPureTextMml(u.children);
      if (sub === null) return null;
      out += sub;
    } else {
      return null;
    }
  }
  return out;
}

function parseCellAlignment(cell: MmlNode, colAlignAttr?: string): TextAlignment | undefined {
  const cls = cell.attrs.class ?? "";
  const raw = cell.attrs.columnalign ?? colAlignAttr ?? "";
  if (cls.includes("tml-left") || raw === "left") return "left";
  if (cls.includes("tml-right") || raw === "right") return "right";
  if (cls.includes("tml-center") || raw === "center") return "center";
  return "center";
}

/**
 * Detects a bordered LaTeX `\begin{array}{|...|}` table (which Temml/KaTeX render as
 * a MathML `<mtable>` with cell border styles or `rowlines`/`columnlines`) and converts
 * it into a genuine `TableBlock` so it exports as an editable Word table with borders
 * and native OMML math inside each cell.
 */
export function tryConvertMathToTableBlock(block: MathBlock): TableBlock | null {
  const cleanLatex = normalizeLatex(block.latex);
  let mathmlNode: MmlNode | null = null;

  if (cleanLatex) {
    try {
      const mmlStr = temml.renderToString(cleanLatex, {
        displayMode: true,
        xml: true,
        throwOnError: false,
      });
      mathmlNode = parseMathmlXml(mmlStr);
    } catch {
      mathmlNode = null;
    }
  }
  if (!mathmlNode && block.domMathml) {
    mathmlNode = parseMathmlXml(block.domMathml);
  }
  if (!mathmlNode) return null;

  const found = findTopLevelBorderedMtable(mathmlNode);
  if (!found) return null;

  const { mtable, enclosedWithBorder } = found;
  const rows = mtable.children.filter((c) => c.tag === "mtr" || c.tag === "mlabeledtr");
  if (rows.length < 2) return null;

  const hasMtableLineAttrs =
    /solid|dashed/i.test(mtable.attrs.columnlines ?? "") ||
    /solid|dashed/i.test(mtable.attrs.rowlines ?? "") ||
    /solid|dashed/i.test(mtable.attrs.frame ?? "");

  const hasCellBorders = rows.some((r) =>
    r.children.some(
      (c) =>
        c.tag === "mtd" &&
        /border-(top|bottom|left|right)/i.test(c.attrs.style ?? ""),
    ),
  );

  if (!enclosedWithBorder && !hasMtableLineAttrs && !hasCellBorders) {
    return null;
  }

  const colAlignsAttr = (mtable.attrs.columnalign ?? "").trim().split(/\s+/).filter(Boolean);
  const columnAligns: TextAlignment[] = [];
  const tableRows: TableRowNode[] = [];

  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const rawCells = rows[rIdx].children.filter((c) => c.tag === "mtd");
    const mtds = rows[rIdx].tag === "mlabeledtr" ? rawCells.slice(1) : rawCells;
    if (mtds.length === 0) continue;

    const isHeader = rIdx === 0;
    const cells: TableCellNode[] = mtds.map((mtd, cIdx) => {
      const alignment = parseCellAlignment(mtd, colAlignsAttr[cIdx]);
      if (alignment && !columnAligns[cIdx]) {
        columnAligns[cIdx] = alignment;
      }

      const pureText = isPureTextMml(mtd.children);
      let cellBlocks: TableCellNode["blocks"];

      if (pureText !== null) {
        const trimmed = pureText.trim();
        cellBlocks = trimmed
          ? [
              {
                type: "paragraph",
                alignment,
                children: [{ type: "text", text: trimmed, style: isHeader ? { bold: true } : undefined }],
              },
            ]
          : [];
      } else {
        const innerXml = mtd.children.map((c) => serializeMmlNode(c)).join("");
        const cellMathml = `<math xmlns="http://www.w3.org/1998/Math/MathML" display="inline">${innerXml}</math>`;
        cellBlocks = [
          {
            type: "paragraph",
            alignment,
            children: [{ type: "inlineMath", latex: "", domMathml: cellMathml }],
          },
        ];
      }

      return {
        blocks: cellBlocks,
        alignment,
        isHeader,
      };
    });

    tableRows.push({ cells, isHeader });
  }

  if (tableRows.length === 0) return null;

  return {
    type: "table",
    rows: tableRows,
    columnAligns: columnAligns.length > 0 ? columnAligns : undefined,
  };
}
