import {
  AlignmentType,
  BorderStyle,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  WidthType,
} from "docx";
import { BlockNode, InlineNode, TableBlock, TextAlignment } from "../types/ast";
import { StyleProfile } from "../types/settings";

export type BlockRendererFn = (
  blocks: BlockNode[],
  indentLevel?: number,
) => Promise<Array<Paragraph | Table>>;

function extractTextLengthFromBlocks(blocks: BlockNode[]): number {
  let len = 0;
  const countInlines = (inlines: InlineNode[]) => {
    for (const n of inlines) {
      if (n.type === "text") len += n.text.length;
      else if (n.type === "inlineMath") {
        const approxLen =
          n.latex.length > 0
            ? n.latex.length
            : n.domMathml
              ? Math.max(8, n.domMathml.replace(/<[^>]+>/g, "").length)
              : 8;
        len += Math.min(140, approxLen);
      }
      else if (n.type === "link") countInlines(n.children);
      else if (n.type === "citation") len += n.label.length;
    }
  };
  for (const b of blocks) {
    if (b.type === "paragraph" || b.type === "heading") countInlines(b.children);
    else if (b.type === "math") len += Math.min(30, b.latex.length);
    else if (b.type === "code") len += 24;
    else if (b.type === "list") {
      for (const it of b.items) len += extractTextLengthFromBlocks(it.blocks);
    } else if (b.type === "blockquote") {
      len += extractTextLengthFromBlocks(b.blocks);
    }
  }
  return len;
}

function computeColumnWidths(table: TableBlock, totalWidthTwips: number): number[] {
  const maxCols = Math.max(
    1,
    ...table.rows.map((r) =>
      r.cells.reduce((acc, c) => acc + (c.colSpan ?? 1), 0),
    ),
  );

  const weights = new Array<number>(maxCols).fill(8);
  for (const row of table.rows) {
    let colIdx = 0;
    for (const cell of row.cells) {
      const span = cell.colSpan ?? 1;
      const cellLen = Math.max(4, Math.min(140, extractTextLengthFromBlocks(cell.blocks)));
      const perCol = cellLen / span;
      for (let s = 0; s < span && colIdx + s < maxCols; s++) {
        weights[colIdx + s] = Math.max(weights[colIdx + s], perCol);
      }
      colIdx += span;
    }
  }

  // Smooth weights with sqrt so huge text columns don't crush short columns
  const smoothed = weights.map((w) => Math.sqrt(w));
  const sum = smoothed.reduce((a, b) => a + b, 0) || 1;
  const minColWidth = Math.min(Math.floor(totalWidthTwips / maxCols), 720); // >= 0.5 inch when possible

  const widths = smoothed.map((w) =>
    Math.max(minColWidth, Math.floor((w / sum) * totalWidthTwips)),
  );

  // Normalize sum exactly to totalWidthTwips
  const actualSum = widths.reduce((a, b) => a + b, 0);
  if (actualSum !== totalWidthTwips && widths.length > 0) {
    const scale = totalWidthTwips / actualSum;
    for (let i = 0; i < widths.length; i++) {
      widths[i] = Math.max(360, Math.floor(widths[i] * scale));
    }
    const diff = totalWidthTwips - widths.reduce((a, b) => a + b, 0);
    widths[widths.length - 1] += diff;
  }

  return widths;
}

export function mapAlignment(
  align?: TextAlignment,
): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  switch (align) {
    case "left":
      return AlignmentType.LEFT;
    case "center":
      return AlignmentType.CENTER;
    case "right":
      return AlignmentType.RIGHT;
    case "justify":
      return AlignmentType.BOTH;
    default:
      return undefined;
  }
}

export async function buildTableElement(
  table: TableBlock,
  profile: StyleProfile,
  contentWidthTwips: number,
  renderBlocks: BlockRendererFn,
): Promise<Table> {
  const columnWidths = computeColumnWidths(table, contentWidthTwips);

  const cellBorder = {
    style: BorderStyle.SINGLE,
    size: 4,
    color: profile.borderHex,
  };
  const headerBottomBorder = {
    style: BorderStyle.SINGLE,
    size: 8,
    color: profile.userAccentHex,
  };

  const docxRows: TableRow[] = [];

  for (let rIdx = 0; rIdx < table.rows.length; rIdx++) {
    const row = table.rows[rIdx];
    const isHeaderRow = Boolean(row.isHeader) || (rIdx === 0 && row.cells.every((c) => c.isHeader));
    const isStriped = !isHeaderRow && rIdx % 2 === 1;

    const docxCells: TableCell[] = [];
    let colCursor = 0;

    for (const cell of row.cells) {
      const span = cell.colSpan ?? 1;
      let cellWidth = 0;
      for (let s = 0; s < span && colCursor + s < columnWidths.length; s++) {
        cellWidth += columnWidths[colCursor + s];
      }
      if (cellWidth <= 0) {
        cellWidth = columnWidths[columnWidths.length - 1] ?? 1440;
      }
      colCursor += span;

      // Render cell blocks; ensure at least one empty paragraph (OOXML requirement for TableCell)
      let cellChildren = await renderBlocks(cell.blocks, 0);
      if (cellChildren.length === 0) {
        cellChildren = [new Paragraph({ spacing: { before: 0, after: 0 } })];
      }

      const fillHex = isHeaderRow
        ? profile.tableHeaderFillHex
        : isStriped
          ? profile.tableStripeFillHex
          : undefined;

      docxCells.push(
        new TableCell({
          width: { size: cellWidth, type: WidthType.DXA },
          columnSpan: cell.colSpan,
          rowSpan: cell.rowSpan,
          shading: fillHex
            ? { type: ShadingType.CLEAR, color: "auto", fill: fillHex }
            : undefined,
          margins: { top: 80, bottom: 80, left: 110, right: 110 },
          borders: {
            top: cellBorder,
            left: cellBorder,
            right: cellBorder,
            bottom: isHeaderRow ? headerBottomBorder : cellBorder,
          },
          children: cellChildren,
        }),
      );
    }

    docxRows.push(
      new TableRow({
        tableHeader: isHeaderRow,
        cantSplit: true,
        children: docxCells,
      }),
    );
  }

  return new Table({
    width: { size: contentWidthTwips, type: WidthType.DXA },
    columnWidths,
    layout: TableLayoutType.FIXED,
    rows: docxRows,
  });
}
