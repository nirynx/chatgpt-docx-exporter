export type DocumentStylePreset = "academic" | "modern" | "compact";
export type CodeBlockTheme = "light" | "dark";

export interface ExportSettings {
  includeUserMessages: boolean;
  includeAssistantMessages: boolean;
  includeImages: boolean;
  includeCodeBlocks: boolean;
  includeTimestamps: boolean;
  includeMessageSeparators: boolean;
  documentStyle: DocumentStylePreset;
  codeBlockTheme: CodeBlockTheme;
}

export const DEFAULT_EXPORT_SETTINGS: ExportSettings = {
  includeUserMessages: true,
  includeAssistantMessages: true,
  includeImages: true,
  includeCodeBlocks: true,
  includeTimestamps: false,
  includeMessageSeparators: true,
  documentStyle: "academic",
  codeBlockTheme: "light",
};

export interface StyleProfile {
  bodyFont: string;
  headingFont: string;
  monoFont: string;
  bodySizeHalfPt: number;
  lineSpacing: number;
  paragraphAfterPt: number;
  marginTwips: number;
  userAccentHex: string;
  assistantAccentHex: string;
  textHex: string;
  mutedHex: string;
  borderHex: string;
  tableHeaderFillHex: string;
  tableStripeFillHex: string;
  blockquoteBorderHex: string;
  blockquoteFillHex: string;
}

export const DOCUMENT_STYLE_PROFILES: Record<DocumentStylePreset, StyleProfile> = {
  academic: {
    bodyFont: "Calibri",
    headingFont: "Calibri",
    monoFont: "Consolas",
    bodySizeHalfPt: 22, // 11pt
    lineSpacing: 276, // 1.15x
    paragraphAfterPt: 120, // 6pt
    marginTwips: 1440, // 1 inch
    userAccentHex: "1E3A5F",
    assistantAccentHex: "374151",
    textHex: "1F2328",
    mutedHex: "57606A",
    borderHex: "D0D7DE",
    tableHeaderFillHex: "EEF2F6",
    tableStripeFillHex: "F8FAFC",
    blockquoteBorderHex: "8B949E",
    blockquoteFillHex: "F6F8FA",
  },
  modern: {
    bodyFont: "Segoe UI",
    headingFont: "Segoe UI",
    monoFont: "Consolas",
    bodySizeHalfPt: 21, // 10.5pt
    lineSpacing: 288, // 1.2x
    paragraphAfterPt: 140, // 7pt
    marginTwips: 1260, // 0.875 inch
    userAccentHex: "2563EB",
    assistantAccentHex: "374151",
    textHex: "111827",
    mutedHex: "6B7280",
    borderHex: "E5E7EB",
    tableHeaderFillHex: "F3F4F6",
    tableStripeFillHex: "F9FAFB",
    blockquoteBorderHex: "3B82F6",
    blockquoteFillHex: "EFF6FF",
  },
  compact: {
    bodyFont: "Arial",
    headingFont: "Arial",
    monoFont: "Consolas",
    bodySizeHalfPt: 20, // 10pt
    lineSpacing: 252, // 1.05x
    paragraphAfterPt: 80, // 4pt
    marginTwips: 900, // 0.625 inch
    userAccentHex: "334155",
    assistantAccentHex: "334155",
    textHex: "0F172A",
    mutedHex: "64748B",
    borderHex: "CBD5E1",
    tableHeaderFillHex: "E2E8F0",
    tableStripeFillHex: "F8FAFC",
    blockquoteBorderHex: "64748B",
    blockquoteFillHex: "F1F5F9",
  },
};
