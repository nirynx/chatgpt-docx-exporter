import {
  BorderStyle,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import { CodeBlock } from "../types/ast";
import { CodeBlockTheme, StyleProfile } from "../types/settings";
import {
  CodeThemePalette,
  DARK_CODE_PALETTE,
  LIGHT_CODE_PALETTE,
  TokenKind,
  tokenizeCodeLine,
} from "./code-highlighter";

function colorForToken(kind: TokenKind, palette: CodeThemePalette): string {
  switch (kind) {
    case "keyword":
      return palette.keywordHex;
    case "string":
      return palette.stringHex;
    case "comment":
      return palette.commentHex;
    case "number":
      return palette.numberHex;
    case "type":
      return palette.typeHex;
    case "operator":
      return palette.operatorHex;
    default:
      return palette.plainHex;
  }
}

export function buildCodeBlockElement(
  block: CodeBlock,
  theme: CodeBlockTheme,
  profile: StyleProfile,
  contentWidthTwips: number,
): Table {
  const palette = theme === "dark" ? DARK_CODE_PALETTE : LIGHT_CODE_PALETTE;
  const rows: TableRow[] = [];

  const borderDef = {
    style: BorderStyle.SINGLE,
    size: 6,
    color: palette.borderHex,
  };

  const langLabel = block.language && block.language !== "text" ? block.language.toUpperCase() : "CODE";

  // Header row with language label (keepNext so never orphaned from code body)
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          width: { size: contentWidthTwips, type: WidthType.DXA },
          shading: {
            type: ShadingType.CLEAR,
            color: "auto",
            fill: palette.headerBgHex,
          },
          margins: { top: 60, bottom: 60, left: 160, right: 160 },
          borders: {
            top: borderDef,
            left: borderDef,
            right: borderDef,
            bottom: borderDef,
          },
          children: [
            new Paragraph({
              keepNext: true,
              spacing: { before: 0, after: 0, line: 240 },
              children: [
                new TextRun({
                  text: langLabel,
                  font: profile.monoFont,
                  size: 16, // 8pt
                  bold: true,
                  color: palette.headerTextHex,
                }),
              ],
            }),
          ],
        }),
      ],
    }),
  );

  // Code lines — preserve tabs (as 4 spaces), leading/trailing spaces, and blank lines.
  // Deliberately omit cantSplit on this row so long code blocks continue naturally across pages.
  const rawLines = block.code.replace(/\r\n/g, "\n").split("\n");
  const codeParagraphs = rawLines.map((rawLine) => {
    const line = rawLine.replace(/\t/g, "    ");
    const tokens = tokenizeCodeLine(line, block.language);

    const runs =
      tokens.length > 0
        ? tokens.map(
            (tok) =>
              new TextRun({
                text: tok.text,
                font: profile.monoFont,
                size: 19, // 9.5pt
                color: colorForToken(tok.kind, palette),
                italics: tok.kind === "comment",
              }),
          )
        : [
            new TextRun({
              text: " ",
              font: profile.monoFont,
              size: 19,
              color: palette.plainHex,
            }),
          ];

    return new Paragraph({
      spacing: { before: 0, after: 20, line: 250 },
      children: runs,
    });
  });

  rows.push(
    new TableRow({
      children: [
        new TableCell({
          width: { size: contentWidthTwips, type: WidthType.DXA },
          shading: {
            type: ShadingType.CLEAR,
            color: "auto",
            fill: palette.backgroundHex,
          },
          margins: { top: 120, bottom: 120, left: 160, right: 160 },
          borders: {
            top: borderDef,
            left: borderDef,
            right: borderDef,
            bottom: borderDef,
          },
          children: codeParagraphs,
        }),
      ],
    }),
  );

  return new Table({
    width: { size: contentWidthTwips, type: WidthType.DXA },
    columnWidths: [contentWidthTwips],
    rows,
  });
}
