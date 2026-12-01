import { DEFAULT_EXPORT_SETTINGS, ExportSettings } from "../types/settings";
import { logWarn } from "./error-handler";

const STORAGE_KEY = "chatgpt_docx_exporter_settings_v1";

export function sanitizeSettings(raw: Partial<ExportSettings> | undefined | null): ExportSettings {
  if (!raw || typeof raw !== "object") {
    return { ...DEFAULT_EXPORT_SETTINGS };
  }
  return {
    includeUserMessages:
      typeof raw.includeUserMessages === "boolean"
        ? raw.includeUserMessages
        : DEFAULT_EXPORT_SETTINGS.includeUserMessages,
    includeAssistantMessages:
      typeof raw.includeAssistantMessages === "boolean"
        ? raw.includeAssistantMessages
        : DEFAULT_EXPORT_SETTINGS.includeAssistantMessages,
    includeImages:
      typeof raw.includeImages === "boolean"
        ? raw.includeImages
        : DEFAULT_EXPORT_SETTINGS.includeImages,
    includeCodeBlocks:
      typeof raw.includeCodeBlocks === "boolean"
        ? raw.includeCodeBlocks
        : DEFAULT_EXPORT_SETTINGS.includeCodeBlocks,
    includeTimestamps:
      typeof raw.includeTimestamps === "boolean"
        ? raw.includeTimestamps
        : DEFAULT_EXPORT_SETTINGS.includeTimestamps,
    includeMessageSeparators:
      typeof raw.includeMessageSeparators === "boolean"
        ? raw.includeMessageSeparators
        : DEFAULT_EXPORT_SETTINGS.includeMessageSeparators,
    documentStyle:
      raw.documentStyle === "academic" ||
      raw.documentStyle === "modern" ||
      raw.documentStyle === "compact"
        ? raw.documentStyle
        : DEFAULT_EXPORT_SETTINGS.documentStyle,
    codeBlockTheme:
      raw.codeBlockTheme === "light" || raw.codeBlockTheme === "dark"
        ? raw.codeBlockTheme
        : DEFAULT_EXPORT_SETTINGS.codeBlockTheme,
  };
}

export async function loadSettings(): Promise<ExportSettings> {
  if (typeof chrome === "undefined" || !chrome.storage) {
    return { ...DEFAULT_EXPORT_SETTINGS };
  }
  try {
    const storageArea = chrome.storage.sync || chrome.storage.local;
    const result = await storageArea.get(STORAGE_KEY);
    return sanitizeSettings(result[STORAGE_KEY] as Partial<ExportSettings> | undefined);
  } catch (err) {
    logWarn("settings", "Falling back to local/default settings", err);
    try {
      const result = await chrome.storage.local.get(STORAGE_KEY);
      return sanitizeSettings(result[STORAGE_KEY] as Partial<ExportSettings> | undefined);
    } catch {
      return { ...DEFAULT_EXPORT_SETTINGS };
    }
  }
}

export async function saveSettings(partial: Partial<ExportSettings>): Promise<ExportSettings> {
  const current = await loadSettings();
  const next = sanitizeSettings({ ...current, ...partial });
  if (typeof chrome !== "undefined" && chrome.storage) {
    try {
      const storageArea = chrome.storage.sync || chrome.storage.local;
      await storageArea.set({ [STORAGE_KEY]: next });
    } catch (err) {
      logWarn("settings", "Failed saving to sync storage, trying local", err);
      await chrome.storage.local.set({ [STORAGE_KEY]: next });
    }
  }
  return next;
}
