export type ExtensionRequest =
  | { type: "FETCH_IMAGE_BASE64"; url: string }
  | { type: "DOWNLOAD_DOCX"; dataUrl: string; filename: string }
  | { type: "TRIGGER_EXPORT_CONVERSATION" }
  | { type: "GET_PAGE_STATUS" };

export type ExtensionResponse =
  | { ok: true; base64?: string; mimeType?: string; downloadId?: number }
  | { ok: true; onChatGpt: boolean; title: string; messageCount: number }
  | { ok: false; error: string };
