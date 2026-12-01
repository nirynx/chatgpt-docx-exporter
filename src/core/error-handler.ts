export type ExportErrorCode =
  | "DOM_NOT_FOUND"
  | "NO_MESSAGES"
  | "EXTRACTION_FAILED"
  | "IMAGE_FETCH_FAILED"
  | "MATH_CONVERSION_FAILED"
  | "DOCX_BUILD_FAILED"
  | "DOWNLOAD_FAILED"
  | "SETTINGS_FAILED";

export class ExporterError extends Error {
  public readonly code: ExportErrorCode;
  public readonly details?: string;

  constructor(code: ExportErrorCode, message: string, details?: string) {
    super(message);
    this.name = "ExporterError";
    this.code = code;
    this.details = details;
  }
}

export function formatErrorMessage(err: unknown): string {
  if (err instanceof ExporterError) {
    return err.details ? `${err.message} (${err.details})` : err.message;
  }
  if (err instanceof Error) {
    return err.message;
  }
  return String(err);
}

export function logWarn(scope: string, message: string, extra?: unknown): void {
  if (extra !== undefined) {
    console.warn(`[ChatGPT DOCX Exporter][${scope}] ${message}`, extra);
  } else {
    console.warn(`[ChatGPT DOCX Exporter][${scope}] ${message}`);
  }
}

export function logError(scope: string, message: string, err?: unknown): void {
  if (err !== undefined) {
    console.error(`[ChatGPT DOCX Exporter][${scope}] ${message}`, err);
  } else {
    console.error(`[ChatGPT DOCX Exporter][${scope}] ${message}`);
  }
}
