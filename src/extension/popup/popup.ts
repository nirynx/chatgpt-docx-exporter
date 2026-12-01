import { loadSettings, saveSettings } from "../../core/settings-store";
import { ExtensionRequest, ExtensionResponse } from "../../types/messages";
import {
  CodeBlockTheme,
  DEFAULT_EXPORT_SETTINGS,
  DocumentStylePreset,
  ExportSettings,
} from "../../types/settings";

const statusBadge = document.getElementById("status-badge") as HTMLSpanElement;
const convInfo = document.getElementById("conv-info") as HTMLDivElement;
const exportBtn = document.getElementById("export-btn") as HTMLButtonElement;
const feedback = document.getElementById("action-feedback") as HTMLDivElement;
const resetBtn = document.getElementById("reset-btn") as HTMLButtonElement;

const optUser = document.getElementById("opt-user") as HTMLInputElement;
const optAssistant = document.getElementById("opt-assistant") as HTMLInputElement;
const optImages = document.getElementById("opt-images") as HTMLInputElement;
const optCode = document.getElementById("opt-code") as HTMLInputElement;
const optTimestamps = document.getElementById("opt-timestamps") as HTMLInputElement;
const optSeparators = document.getElementById("opt-separators") as HTMLInputElement;
const optDocStyle = document.getElementById("opt-doc-style") as HTMLSelectElement;
const optCodeTheme = document.getElementById("opt-code-theme") as HTMLSelectElement;

let activeTabId: number | null = null;

function applySettingsToForm(s: ExportSettings): void {
  optUser.checked = s.includeUserMessages;
  optAssistant.checked = s.includeAssistantMessages;
  optImages.checked = s.includeImages;
  optCode.checked = s.includeCodeBlocks;
  optTimestamps.checked = s.includeTimestamps;
  optSeparators.checked = s.includeMessageSeparators;
  optDocStyle.value = s.documentStyle;
  optCodeTheme.value = s.codeBlockTheme;
}

function readSettingsFromForm(): ExportSettings {
  return {
    includeUserMessages: optUser.checked,
    includeAssistantMessages: optAssistant.checked,
    includeImages: optImages.checked,
    includeCodeBlocks: optCode.checked,
    includeTimestamps: optTimestamps.checked,
    includeMessageSeparators: optSeparators.checked,
    documentStyle: optDocStyle.value as DocumentStylePreset,
    codeBlockTheme: optCodeTheme.value as CodeBlockTheme,
  };
}

async function initPopup(): Promise<void> {
  const settings = await loadSettings();
  applySettingsToForm(settings);

  const wireChange = (el: HTMLElement) => {
    el.addEventListener("change", async () => {
      const updated = readSettingsFromForm();
      await saveSettings(updated);
      feedback.className = "feedback success";
      feedback.textContent = "Settings saved.";
      setTimeout(() => {
        if (feedback.textContent === "Settings saved.") feedback.textContent = "";
      }, 1500);
    });
  };

  [
    optUser,
    optAssistant,
    optImages,
    optCode,
    optTimestamps,
    optSeparators,
    optDocStyle,
    optCodeTheme,
  ].forEach(wireChange);

  resetBtn.addEventListener("click", async () => {
    const reset = await saveSettings({ ...DEFAULT_EXPORT_SETTINGS });
    applySettingsToForm(reset);
    feedback.className = "feedback success";
    feedback.textContent = "Reset to defaults.";
  });

  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.id || !tab.url || (!tab.url.startsWith("https://chatgpt.com") && !tab.url.startsWith("https://chat.openai.com"))) {
    statusBadge.className = "badge badge-muted";
    statusBadge.textContent = "Not on ChatGPT";
    convInfo.textContent = "Navigate to chatgpt.com to export a conversation.";
    exportBtn.disabled = true;
    return;
  }

  activeTabId = tab.id;
  try {
    const req: ExtensionRequest = { type: "GET_PAGE_STATUS" };
    const res = (await chrome.tabs.sendMessage(activeTabId, req)) as ExtensionResponse | undefined;
    if (res && res.ok && "onChatGpt" in res) {
      if (res.messageCount > 0) {
        statusBadge.className = "badge badge-ready";
        statusBadge.textContent = `${res.messageCount} turns`;
        convInfo.textContent = res.title;
        exportBtn.disabled = false;
      } else {
        statusBadge.className = "badge badge-muted";
        statusBadge.textContent = "0 turns";
        convInfo.textContent = res.title && res.title !== "ChatGPT Conversation"
          ? res.title
          : "Open a conversation with messages (or click Export to re-scan).";
        exportBtn.disabled = false;
      }
    }
  } catch {
    statusBadge.className = "badge badge-muted";
    statusBadge.textContent = "Reload tab";
    convInfo.textContent = "Refresh the ChatGPT tab once to activate the exporter.";
    exportBtn.disabled = true;
  }

  exportBtn.addEventListener("click", async () => {
    if (!activeTabId) return;
    exportBtn.disabled = true;
    feedback.className = "feedback";
    feedback.textContent = "Exporting conversation...";
    try {
      const req: ExtensionRequest = { type: "TRIGGER_EXPORT_CONVERSATION" };
      const res = (await chrome.tabs.sendMessage(activeTabId, req)) as ExtensionResponse | undefined;
      if (res && res.ok) {
        feedback.className = "feedback success";
        feedback.textContent = "Export started — check your downloads.";
      } else {
        throw new Error((res && !res.ok && res.error) || "Export failed");
      }
    } catch (err) {
      feedback.className = "feedback error";
      feedback.textContent = err instanceof Error ? err.message : String(err);
    } finally {
      exportBtn.disabled = false;
    }
  });
}

void initPopup();
