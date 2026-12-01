export type MessageRole = "user" | "assistant" | "system";

export type TextAlignment = "left" | "center" | "right" | "justify";

export interface TextStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  code?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  color?: string;
}

export interface TextRunNode {
  type: "text";
  text: string;
  style?: TextStyle;
}

export interface LineBreakNode {
  type: "lineBreak";
}

export interface LinkNode {
  type: "link";
  url: string;
  title?: string;
  children: InlineNode[];
}

export interface InlineMathNode {
  type: "inlineMath";
  latex: string;
  domMathml?: string;
}

export interface CitationNode {
  type: "citation";
  label: string;
  url?: string;
}

export type InlineNode =
  | TextRunNode
  | LineBreakNode
  | LinkNode
  | InlineMathNode
  | CitationNode;

export interface HeadingBlock {
  type: "heading";
  level: 1 | 2 | 3 | 4 | 5 | 6;
  children: InlineNode[];
}

export interface ParagraphBlock {
  type: "paragraph";
  alignment?: TextAlignment;
  children: InlineNode[];
}

export interface MathBlock {
  type: "math";
  latex: string;
  domMathml?: string;
}

export interface CodeBlock {
  type: "code";
  language: string;
  code: string;
}

export interface ListItemNode {
  blocks: BlockNode[];
}

export interface ListBlock {
  type: "list";
  ordered: boolean;
  start?: number;
  items: ListItemNode[];
}

export interface BlockquoteBlock {
  type: "blockquote";
  blocks: BlockNode[];
}

export interface TableCellNode {
  blocks: BlockNode[];
  alignment?: TextAlignment;
  isHeader?: boolean;
  colSpan?: number;
  rowSpan?: number;
}

export interface TableRowNode {
  cells: TableCellNode[];
  isHeader?: boolean;
}

export interface TableBlock {
  type: "table";
  rows: TableRowNode[];
  columnAligns?: TextAlignment[];
}

export interface ImageBlock {
  type: "image";
  src: string;
  alt?: string;
  caption?: string;
  naturalWidth?: number;
  naturalHeight?: number;
  resolvedData?: ResolvedImageData;
}

export interface HorizontalRuleBlock {
  type: "hr";
}

export type BlockNode =
  | HeadingBlock
  | ParagraphBlock
  | MathBlock
  | CodeBlock
  | ListBlock
  | BlockquoteBlock
  | TableBlock
  | ImageBlock
  | HorizontalRuleBlock;

export interface ResolvedImageData {
  bytes: Uint8Array;
  mimeType: "image/png" | "image/jpeg" | "image/gif" | "image/bmp";
  width: number;
  height: number;
  originalSrc: string;
  error?: string;
}

export interface ConversationMessage {
  id: string;
  turnIndex: number;
  role: MessageRole;
  timestamp?: string;
  blocks: BlockNode[];
}

export interface ConversationDocument {
  title: string;
  url: string;
  exportedAt: string;
  messages: ConversationMessage[];
  modelName?: string;
}
