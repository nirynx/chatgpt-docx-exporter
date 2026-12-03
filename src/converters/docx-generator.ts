import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  Footer,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  Packer,
  PageNumber,
  Paragraph,
  ParagraphChild,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  convertInchesToTwip,
} from "docx";
import {
  BlockNode,
  BlockquoteBlock,
  ConversationDocument,
  ConversationMessage,
  ImageBlock,
  InlineNode,
  ListBlock,
  MathBlock,
} from "../types/ast";
import {
  DOCUMENT_STYLE_PROFILES,
  ExportSettings,
  StyleProfile,
} from "../types/settings";
import { convertLatexToOmml, tryConvertMathToTableBlock } from "./mathml-to-omml";
import { renderEquationFallbackPng } from "./math-fallback-renderer";
import { buildCodeBlockElement } from "./code-block-converter";
import { buildTableElement, mapAlignment } from "./table-converter";

const PAGE_WIDTH_TWIPS = 12240; // 8.5 in Letter

interface NumberingSpec {
  reference: string;
  ordered: boolean;
  start: number;
}

class NumberingRegistry {
  private readonly specs = new Map<string, NumberingSpec>();

  constructor() {
    this.specs.set("bullet-list", { reference: "bullet-list", ordered: false, start: 1 });
    this.specs.set("numbered-list-1", { reference: "numbered-list-1", ordered: true, start: 1 });
  }

  public getBulletRef(): string {
    return "bullet-list";
  }

  public getOrderedRef(start = 1): string {
    const safeStart = Number.isFinite(start) && start >= 1 ? Math.floor(start) : 1;
    const key = `numbered-list-${safeStart}`;
    if (!this.specs.has(key)) {
      this.specs.set(key, { reference: key, ordered: true, start: safeStart });
    }
    return key;
  }

  public toDocxConfig() {
    const bullets = ["\u2022", "\u25E6", "\u25AA", "\u2022", "\u25E6", "\u25AA"];
    const orderedFormats = [
      LevelFormat.DECIMAL,
      LevelFormat.LOWER_LETTER,
      LevelFormat.LOWER_ROMAN,
      LevelFormat.DECIMAL,
      LevelFormat.LOWER_LETTER,
      LevelFormat.LOWER_ROMAN,
    ];

    return {
      config: Array.from(this.specs.values()).map((spec) => ({
        reference: spec.reference,
        levels: Array.from({ length: 6 }, (_, lvl) => ({
          level: lvl,
          format: spec.ordered ? orderedFormats[lvl] : LevelFormat.BULLET,
          text: spec.ordered ? `%${lvl + 1}.` : bullets[lvl],
          alignment: AlignmentType.LEFT,
          start: lvl === 0 ? spec.start : 1,
          style: {
            paragraph: {
              indent: {
                left: convertInchesToTwip(0.32 * (lvl + 1)),
                hanging: convertInchesToTwip(0.18),
              },
            },
          },
        })),
      })),
    };
  }
}

export interface DocxBuildContext {
  settings: ExportSettings;
  profile: StyleProfile;
  contentWidthTwips: number;
  contentWidthPx: number;
  numbering: NumberingRegistry;
  insideBlockquote?: boolean;
  insideTableCell?: boolean;
}

function headingLevelFromNumber(
  level: 1 | 2 | 3 | 4 | 5 | 6,
): (typeof HeadingLevel)[keyof typeof HeadingLevel] {
  switch (level) {
    case 1:
      return HeadingLevel.HEADING_1;
    case 2:
      return HeadingLevel.HEADING_2;
    case 3:
      return HeadingLevel.HEADING_3;
    case 4:
      return HeadingLevel.HEADING_4;
    case 5:
      return HeadingLevel.HEADING_5;
    case 6:
      return HeadingLevel.HEADING_6;
  }
}

function headingSizeHalfPt(level: 1 | 2 | 3 | 4 | 5 | 6, baseHalfPt: number): number {
  const offsets: Record<number, number> = { 1: 12, 2: 8, 3: 5, 4: 3, 5: 1, 6: 0 };
  return baseHalfPt + (offsets[level] ?? 0);
}

async function renderInlineNodes(
  nodes: InlineNode[],
  ctx: DocxBuildContext,
  overrideColor?: string,
  overrideSizeHalfPt?: number,
  overrideBold?: boolean,
): Promise<ParagraphChild[]> {
  const out: ParagraphChild[] = [];
  const size = overrideSizeHalfPt ?? (ctx.insideTableCell ? Math.max(18, ctx.profile.bodySizeHalfPt - 2) : ctx.profile.bodySizeHalfPt);

  for (const node of nodes) {
    if (node.type === "text") {
      const style = node.style ?? {};
      const isCode = Boolean(style.code);
      out.push(
        new TextRun({
          text: node.text,
          font: isCode ? ctx.profile.monoFont : ctx.profile.bodyFont,
          size: isCode ? Math.max(17, size - 2) : size,
          bold: overrideBold || style.bold,
          italics: style.italic,
          underline: style.underline ? {} : undefined,
          strike: style.strike,
          superScript: style.superscript,
          subScript: style.subscript,
          color: overrideColor ?? style.color ?? ctx.profile.textHex,
          shading: isCode
            ? { type: ShadingType.CLEAR, color: "auto", fill: "F0F2F5" }
            : undefined,
        }),
      );
    } else if (node.type === "lineBreak") {
      out.push(new TextRun({ break: 1 }));
    } else if (node.type === "link") {
      const childRuns = await renderInlineNodes(
        node.children,
        ctx,
        "1D4ED8",
        size,
        overrideBold,
      );
      const textOnlyRuns = childRuns.filter(
        (c): c is TextRun => c instanceof TextRun,
      );
      if (node.url && textOnlyRuns.length > 0 && /^https?:|^mailto:/i.test(node.url)) {
        out.push(
          new ExternalHyperlink({
            link: node.url,
            children: textOnlyRuns,
          }),
        );
      } else {
        out.push(...childRuns);
      }
    } else if (node.type === "citation") {
      const labelText = ` [${node.label}]`;
      if (node.url && /^https?:\/\//i.test(node.url)) {
        out.push(
          new ExternalHyperlink({
            link: node.url,
            children: [
              new TextRun({
                text: labelText,
                font: ctx.profile.bodyFont,
                size: Math.max(16, size - 4),
                color: "2563EB",
                superScript: true,
              }),
            ],
          }),
        );
      } else {
        out.push(
          new TextRun({
            text: labelText,
            font: ctx.profile.bodyFont,
            size: Math.max(16, size - 4),
            color: ctx.profile.mutedHex,
            superScript: true,
          }),
        );
      }
    } else if (node.type === "inlineMath") {
      // Scale down only long equations inside table cells so wide fractions/expressions fit within cell boundaries
      let cellMathSizeHalfPt: number | undefined;
      if (ctx.insideTableCell) {
        const exprLen =
          node.latex.length > 0
            ? node.latex.length
            : (node.domMathml?.replace(/<[^>]+>/g, "").length ?? 0);
        if (exprLen >= 90) {
          cellMathSizeHalfPt = 15; // 7.5pt for very wide fractions/derivatives
        } else if (exprLen >= 52) {
          cellMathSizeHalfPt = 17; // 8.5pt for medium-long cell equations
        }
      }
      const omml = convertLatexToOmml(node.latex, false, node.domMathml, cellMathSizeHalfPt);
      if (omml) {
        out.push(omml.component as unknown as ParagraphChild);
      } else {
        const png = await renderEquationFallbackPng(node.latex, false, node.domMathml);
        if (png) {
          out.push(
            new ImageRun({
              type: "png",
              data: png.bytes,
              transformation: { width: png.width, height: png.height },
            }),
          );
        } else {
          // Only reached in headless environments lacking canvas AND invalid math
          out.push(
            new TextRun({
              text: node.latex,
              font: ctx.profile.bodyFont,
              italics: true,
              size,
              color: ctx.profile.textHex,
            }),
          );
        }
      }
    }
  }

  return out;
}

async function renderMathBlock(block: MathBlock, ctx: DocxBuildContext): Promise<Paragraph> {
  const omml = convertLatexToOmml(block.latex, true, block.domMathml);
  if (omml) {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 140 },
      children: [omml.component as unknown as ParagraphChild],
    });
  }

  const png = await renderEquationFallbackPng(block.latex, true, block.domMathml);
  if (png) {
    const scale = png.width > ctx.contentWidthPx ? ctx.contentWidthPx / png.width : 1;
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 140 },
      children: [
        new ImageRun({
          type: "png",
          data: png.bytes,
          transformation: {
            width: Math.round(png.width * scale),
            height: Math.round(png.height * scale),
          },
        }),
      ],
    });
  }

  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 140 },
    children: [
      new TextRun({
        text: block.latex,
        italics: true,
        font: ctx.profile.bodyFont,
        size: ctx.profile.bodySizeHalfPt,
      }),
    ],
  });
}

function mapImageType(mime: string): "png" | "jpg" | "gif" | "bmp" {
  switch (mime) {
    case "image/jpeg":
      return "jpg";
    case "image/gif":
      return "gif";
    case "image/bmp":
      return "bmp";
    default:
      return "png";
  }
}

function renderImageBlock(block: ImageBlock, ctx: DocxBuildContext): Paragraph[] {
  const out: Paragraph[] = [];
  const data = block.resolvedData;

  if (!data || data.error || data.bytes.length === 0) {
    const label = block.alt || block.caption || "Embedded image";
    const reason = data?.error ? ` — ${data.error}` : "";
    out.push(
      new Paragraph({
        spacing: { before: 100, after: 120 },
        shading: { type: ShadingType.CLEAR, color: "auto", fill: "FEF2F2" },
        border: {
          top: { style: BorderStyle.SINGLE, size: 4, color: "FCA5A5" },
          bottom: { style: BorderStyle.SINGLE, size: 4, color: "FCA5A5" },
          left: { style: BorderStyle.SINGLE, size: 4, color: "FCA5A5" },
          right: { style: BorderStyle.SINGLE, size: 4, color: "FCA5A5" },
        },
        children: [
          new TextRun({
            text: `[Image unavailable: ${label}${reason}]`,
            font: ctx.profile.bodyFont,
            size: Math.max(18, ctx.profile.bodySizeHalfPt - 2),
            italics: true,
            color: "991B1B",
          }),
        ],
      }),
    );
    return out;
  }

  // Scale down proportionally only if wider than page content area (96px/in * ~6.5in)
  const maxWidth = ctx.insideTableCell ? Math.min(260, ctx.contentWidthPx * 0.45) : ctx.contentWidthPx;
  const maxHeight = 680; // Keep tall images cleanly within a single page height
  const origW = Math.max(1, data.width);
  const origH = Math.max(1, data.height);
  const scale = Math.min(1, maxWidth / origW, maxHeight / origH);

  const renderW = Math.max(16, Math.round(origW * scale));
  const renderH = Math.max(16, Math.round(origH * scale));

  out.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 100, after: block.caption ? 40 : 120 },
      keepNext: Boolean(block.caption),
      children: [
        new ImageRun({
          type: mapImageType(data.mimeType),
          data: data.bytes,
          transformation: { width: renderW, height: renderH },
          altText: block.alt
            ? { title: block.alt, description: block.alt, name: block.alt.slice(0, 40) }
            : undefined,
        }),
      ],
    }),
  );

  if (block.caption) {
    out.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 120 },
        children: [
          new TextRun({
            text: block.caption,
            font: ctx.profile.bodyFont,
            size: Math.max(17, ctx.profile.bodySizeHalfPt - 3),
            italics: true,
            color: ctx.profile.mutedHex,
          }),
        ],
      }),
    );
  }

  return out;
}

async function renderListBlock(
  list: ListBlock,
  ctx: DocxBuildContext,
  depth = 0,
): Promise<Array<Paragraph | Table>> {
  const out: Array<Paragraph | Table> = [];
  const level = Math.min(5, depth);
  const reference = list.ordered
    ? ctx.numbering.getOrderedRef(list.start ?? 1)
    : ctx.numbering.getBulletRef();

  for (const item of list.items) {
    let attachedNumbering = false;

    for (const block of item.blocks) {
      if (block.type === "paragraph" && !attachedNumbering) {
        const children = await renderInlineNodes(block.children, ctx);
        out.push(
          new Paragraph({
            numbering: { reference, level },
            spacing: { before: 0, after: 60, line: ctx.profile.lineSpacing },
            children,
          }),
        );
        attachedNumbering = true;
      } else if (block.type === "list") {
        if (!attachedNumbering) {
          out.push(
            new Paragraph({
              numbering: { reference, level },
              spacing: { before: 0, after: 40 },
              children: [new TextRun("")],
            }),
          );
          attachedNumbering = true;
        }
        out.push(...(await renderListBlock(block, ctx, depth + 1)));
      } else {
        const sub = await renderBlocks([block], ctx, depth + 1);
        out.push(...sub);
      }
    }
  }

  return out;
}

async function renderBlockquote(
  quote: BlockquoteBlock,
  ctx: DocxBuildContext,
): Promise<Array<Paragraph | Table>> {
  const subCtx: DocxBuildContext = { ...ctx, insideBlockquote: true };
  const rendered = await renderBlocks(quote.blocks, subCtx);
  return rendered.map((el) => {
    if (el instanceof Paragraph) {
      return el;
    }
    return el;
  });
}

async function renderBlocks(
  blocks: BlockNode[],
  ctx: DocxBuildContext,
  listDepth = 0,
): Promise<Array<Paragraph | Table>> {
  const elements: Array<Paragraph | Table> = [];

  for (const block of blocks) {
    switch (block.type) {
      case "heading": {
        const children = await renderInlineNodes(
          block.children,
          ctx,
          ctx.profile.textHex,
          headingSizeHalfPt(block.level, ctx.profile.bodySizeHalfPt),
          true,
        );
        elements.push(
          new Paragraph({
            heading: headingLevelFromNumber(block.level),
            keepNext: true,
            spacing: {
              before: block.level <= 2 ? 200 : 140,
              after: 80,
              line: ctx.profile.lineSpacing,
            },
            children,
          }),
        );
        break;
      }

      case "paragraph": {
        const children = await renderInlineNodes(block.children, ctx);
        elements.push(
          new Paragraph({
            alignment: mapAlignment(block.alignment),
            spacing: {
              before: 0,
              after: ctx.insideTableCell ? 40 : ctx.profile.paragraphAfterPt,
              line: ctx.profile.lineSpacing,
            },
            indent: ctx.insideBlockquote
              ? { left: convertInchesToTwip(0.32) }
              : listDepth > 0
                ? { left: convertInchesToTwip(0.32 * listDepth) }
                : undefined,
            border: ctx.insideBlockquote
              ? {
                  left: {
                    style: BorderStyle.SINGLE,
                    size: 18,
                    color: ctx.profile.blockquoteBorderHex,
                    space: 10,
                  },
                }
              : undefined,
            shading: ctx.insideBlockquote
              ? { type: ShadingType.CLEAR, color: "auto", fill: ctx.profile.blockquoteFillHex }
              : undefined,
            children,
          }),
        );
        break;
      }

      case "math": {
        const mathTable = tryConvertMathToTableBlock(block);
        if (mathTable) {
          const tableEl = await buildTableElement(
            mathTable,
            ctx.profile,
            ctx.contentWidthTwips,
            (innerBlocks, indent) =>
              renderBlocks(innerBlocks, { ...ctx, insideTableCell: true }, indent),
          );
          elements.push(tableEl);
          elements.push(new Paragraph({ spacing: { before: 0, after: 100 } }));
          break;
        }
        elements.push(await renderMathBlock(block, ctx));
        break;
      }

      case "code": {
        if (!ctx.settings.includeCodeBlocks) break;
        const tblWidth = ctx.insideTableCell
          ? Math.max(2000, Math.floor(ctx.contentWidthTwips * 0.45))
          : ctx.contentWidthTwips;
        elements.push(
          buildCodeBlockElement(block, ctx.settings.codeBlockTheme, ctx.profile, tblWidth),
        );
        elements.push(new Paragraph({ spacing: { before: 0, after: 80 } }));
        break;
      }

      case "list": {
        elements.push(...(await renderListBlock(block, ctx, listDepth)));
        break;
      }

      case "blockquote": {
        elements.push(...(await renderBlockquote(block, ctx)));
        break;
      }

      case "table": {
        const tableEl = await buildTableElement(
          block,
          ctx.profile,
          ctx.contentWidthTwips,
          (innerBlocks, indent) =>
            renderBlocks(innerBlocks, { ...ctx, insideTableCell: true }, indent),
        );
        elements.push(tableEl);
        elements.push(new Paragraph({ spacing: { before: 0, after: 100 } }));
        break;
      }

      case "image": {
        if (!ctx.settings.includeImages) break;
        elements.push(...renderImageBlock(block, ctx));
        break;
      }

      case "hr": {
        elements.push(
          new Paragraph({
            spacing: { before: 100, after: 100 },
            border: {
              bottom: {
                style: BorderStyle.SINGLE,
                size: 6,
                color: ctx.profile.borderHex,
              },
            },
          }),
        );
        break;
      }
    }
  }

  return elements;
}

function buildMessageHeader(
  msg: ConversationMessage,
  ctx: DocxBuildContext,
): Paragraph {
  const isUser = msg.role === "user";
  const accent = isUser ? ctx.profile.userAccentHex : ctx.profile.assistantAccentHex;
  const label =
    msg.role === "user" ? "User" : msg.role === "system" ? "System" : "Assistant";

  const runs: TextRun[] = [
    new TextRun({
      text: label,
      font: ctx.profile.headingFont,
      size: 19, // 9.5pt
      bold: true,
      color: accent,
    }),
  ];

  if (ctx.settings.includeTimestamps && msg.timestamp) {
    runs.push(
      new TextRun({
        text: `  ·  ${msg.timestamp}`,
        font: ctx.profile.bodyFont,
        size: 16,
        color: ctx.profile.mutedHex,
      }),
    );
  }

  return new Paragraph({
    keepNext: true,
    spacing: { before: 120, after: 40 },
    children: runs,
  });
}

function buildDocumentTitleBlock(
  conv: ConversationDocument,
  ctx: DocxBuildContext,
  isSingleMessage: boolean,
): Paragraph[] {
  if (isSingleMessage) {
    return [];
  }

  return [
    new Paragraph({
      spacing: { before: 0, after: 140 },
      border: {
        bottom: {
          style: BorderStyle.SINGLE,
          size: 4,
          color: ctx.profile.borderHex,
          space: 6,
        },
      },
      children: [
        new TextRun({
          text: conv.title || "ChatGPT Conversation",
          font: ctx.profile.headingFont,
          size: 40, // 20pt
          bold: true,
          color: ctx.profile.textHex,
        }),
      ],
    }),
  ];
}

export async function generateDocxBytes(
  conv: ConversationDocument,
  settings: ExportSettings,
): Promise<Uint8Array> {
  const profile = DOCUMENT_STYLE_PROFILES[settings.documentStyle];
  const contentWidthTwips = PAGE_WIDTH_TWIPS - profile.marginTwips * 2;
  const contentWidthPx = Math.round((contentWidthTwips / 1440) * 96);
  const numbering = new NumberingRegistry();

  const ctx: DocxBuildContext = {
    settings,
    profile,
    contentWidthTwips,
    contentWidthPx,
    numbering,
  };

  const filteredMessages = conv.messages.filter((m) => {
    if (m.role === "user" && !settings.includeUserMessages) return false;
    if (m.role === "assistant" && !settings.includeAssistantMessages) return false;
    return true;
  });

  const children: Array<Paragraph | Table> = [
    ...buildDocumentTitleBlock(conv, ctx, conv.messages.length === 1),
  ];

  for (let i = 0; i < filteredMessages.length; i++) {
    const msg = filteredMessages[i];
    children.push(buildMessageHeader(msg, ctx));
    const renderedBlocks = await renderBlocks(msg.blocks, ctx);
    children.push(...renderedBlocks);

    if (settings.includeMessageSeparators && i < filteredMessages.length - 1) {
      children.push(
        new Paragraph({
          spacing: { before: 80, after: 120 },
          border: {
            bottom: {
              style: BorderStyle.SINGLE,
              size: 4,
              color: profile.borderHex,
            },
          },
        }),
      );
    }
  }

  if (filteredMessages.length === 0) {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: "No messages matched the active export filter settings.",
            italics: true,
            color: profile.mutedHex,
            font: profile.bodyFont,
            size: profile.bodySizeHalfPt,
          }),
        ],
      }),
    );
  }

  const doc = new Document({
    creator: "ChatGPT to Word Exporter",
    title: conv.title,
    description: `Exported from ${conv.url}`,
    numbering: numbering.toDocxConfig(),
    styles: {
      default: {
        document: {
          run: {
            font: profile.bodyFont,
            size: profile.bodySizeHalfPt,
            color: profile.textHex,
          },
          paragraph: {
            spacing: { line: profile.lineSpacing },
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            margin: {
              top: profile.marginTwips,
              bottom: profile.marginTwips,
              left: profile.marginTwips,
              right: profile.marginTwips,
            },
          },
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({
                    text: "Page ",
                    font: profile.bodyFont,
                    size: 16,
                    color: profile.mutedHex,
                  }),
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: profile.bodyFont,
                    size: 16,
                    color: profile.mutedHex,
                  }),
                  new TextRun({
                    text: " of ",
                    font: profile.bodyFont,
                    size: 16,
                    color: profile.mutedHex,
                  }),
                  new TextRun({
                    children: [PageNumber.TOTAL_PAGES],
                    font: profile.bodyFont,
                    size: 16,
                    color: profile.mutedHex,
                  }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });

  const buffer = await Packer.toArrayBuffer(doc);
  return new Uint8Array(buffer);
}
