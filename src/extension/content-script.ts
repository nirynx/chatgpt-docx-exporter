import {
  buildConversationFilename,
  buildMessageFilename,
} from "../core/filename-utils";
import { formatErrorMessage, logError } from "../core/error-handler";
import { ExportProgressToast } from "../core/progress-ui";
import { loadSettings } from "../core/settings-store";
import { generateDocxBytes } from "../converters/docx-generator";
import { resolveAllImagesInDocument } from "../converters/image-extractor";
import {
  extractFullConversation,
  extractSingleMessageDocument,
} from "../dom/conversation-extractor";
import { DetectedTurn, detectDomHealth } from "../dom/dom-detector";
import { ExtensionRequest, ExtensionResponse } from "../types/messages";
import { downloadDocxBytes } from "./download-manager";
import { ChatGptUiInjector } from "./ui-injector";

const toast = new ExportProgressToast();
let exportInProgress = false;

async function handleExportFullConversation(): Promise<void> {
  if (exportInProgress) {
    toast.show("Export already running", "Please wait for the current export to finish.", 50, "progress");
    return;
  }

  exportInProgress = true;
  try {
    const settings = await loadSettings();
    const health = detectDomHealth(document);
    if (!health.hasThread) {
      throw new Error(health.warnings[0] || "No ChatGPT conversation found on this page.");
    }

    toast.show("Exporting conversation", "Collecting messages...", 12, "progress");
    const convDoc = await extractFullConversation({
      doc: document,
      onProgress: (p) => toast.show("Exporting conversation", p.message, p.percent, "progress"),
    });

    if (settings.includeImages) {
      toast.show("Exporting conversation", "Extracting images at full resolution...", 55, "progress");
      await resolveAllImagesInDocument(convDoc, (done, total) => {
        const pct = 55 + Math.round((done / Math.max(1, total)) * 25);
        toast.show(
          "Exporting conversation",
          `Processing image ${done} of ${total}...`,
          pct,
          "progress",
        );
      });
    }

    toast.show("Exporting conversation", "Building Word (.docx) document...", 85, "progress");
    const docxBytes = await generateDocxBytes(convDoc, settings);
    const filename = buildConversationFilename(convDoc.title);

    toast.show("Exporting conversation", `Downloading ${filename}...`, 96, "progress");
    await downloadDocxBytes(docxBytes, filename);

    toast.show(
      "Export complete",
      `Saved ${filename} (${convDoc.messages.length} messages).`,
      100,
      "success",
    );
    toast.autoHide(4000);
  } catch (err) {
    logError("export-conversation", "Failed exporting conversation", err);
    toast.show("Export failed", formatErrorMessage(err), 100, "error");
    toast.autoHide(6000);
  } finally {
    exportInProgress = false;
  }
}

async function handleExportSingleMessage(turn: DetectedTurn): Promise<void> {
  if (exportInProgress) {
    toast.show("Export already running", "Please wait for the current export to finish.", 50, "progress");
    return;
  }

  exportInProgress = true;
  try {
    const settings = await loadSettings();
    toast.show("Exporting message", "Parsing message formatting and equations...", 25, "progress");

    const singleDoc = extractSingleMessageDocument(
      turn.element,
      turn.turnIndex,
      turn.turnKey,
      document,
      turn.role,
    );

    // For individual message export, always preserve the clicked message even if a role filter was unchecked
    const effectiveSettings = {
      ...settings,
      includeUserMessages: true,
      includeAssistantMessages: true,
    };

    if (effectiveSettings.includeImages) {
      toast.show("Exporting message", "Extracting message images...", 55, "progress");
      await resolveAllImagesInDocument(singleDoc);
    }

    toast.show("Exporting message", "Generating Word (.docx) file...", 82, "progress");
    const docxBytes = await generateDocxBytes(singleDoc, effectiveSettings);
    const msgRole = singleDoc.messages[0]?.role ?? turn.role;
    const filename = buildMessageFilename(singleDoc.title, msgRole, turn.turnIndex);

    await downloadDocxBytes(docxBytes, filename);
    toast.show("Message exported", `Saved ${filename}`, 100, "success");
    toast.autoHide(3500);
  } catch (err) {
    logError("export-message", "Failed exporting message", err);
    toast.show("Message export failed", formatErrorMessage(err), 100, "error");
    toast.autoHide(6000);
  } finally {
    exportInProgress = false;
  }
}

/**
 * Wait for the ChatGPT React app to hydrate and render conversation turns.
 * This handles the case where the content script loads before React has
 * finished rendering the conversation.
 */
async function waitForConversationReady(
  maxWaitMs: number = 8000,
  pollIntervalMs: number = 300,
): Promise<boolean> {
  const start = Date.now();
  while (Date.now() - start < maxWaitMs) {
    const health = detectDomHealth(document);
    if (health.hasThread) {
      return true;
    }
    // Check if we're even on a conversation page (has /c/ in URL)
    if (!window.location.pathname.includes("/c/") && !document.querySelector("main")) {
      // Not a conversation page (e.g. chatgpt.com homepage), no need to wait
      return false;
    }
    await new Promise((resolve) => setTimeout(resolve, pollIntervalMs));
  }
  return false;
}

function bootstrap(): void {
  const injector = new ChatGptUiInjector({
    onExportConversation: handleExportFullConversation,
    onExportMessage: handleExportSingleMessage,
  });

  // Wait for React hydration before first injection attempt
  waitForConversationReady(8000, 400).then((ready) => {
    injector.start();
    if (ready) {
      console.log("[ChatGPT DOCX Exporter] Conversation detected, UI injected.");
    } else {
      console.log("[ChatGPT DOCX Exporter] No conversation detected yet. Watching for navigation...");
    }
  });

  // Handle SPA navigation (ChatGPT uses client-side routing)
  let lastUrl = window.location.href;
  const urlObserver = new MutationObserver(() => {
    if (window.location.href !== lastUrl) {
      lastUrl = window.location.href;
      console.log("[ChatGPT DOCX Exporter] SPA navigation detected:", lastUrl);
      // Wait a bit for React to render the new conversation
      setTimeout(() => {
        injector.injectAll();
      }, 1200);
      // And again after a longer delay for slow loads
      setTimeout(() => {
        injector.injectAll();
      }, 3000);
    }
  });
  urlObserver.observe(document.body, { childList: true, subtree: true });

  // Also listen for popstate (back/forward navigation)
  window.addEventListener("popstate", () => {
    setTimeout(() => {
      injector.injectAll();
    }, 1500);
  });

  if (typeof chrome !== "undefined" && chrome.runtime?.onMessage) {
    chrome.runtime.onMessage.addListener(
      (
        msg: ExtensionRequest,
        _sender: chrome.runtime.MessageSender,
        sendResponse: (res: ExtensionResponse) => void,
      ) => {
        if (msg.type === "GET_PAGE_STATUS") {
          const health = detectDomHealth(document);
          sendResponse({
            ok: true,
            onChatGpt: health.onChatGpt,
            title: health.title,
            messageCount: health.turnCount,
          });
          return false;
        }
        if (msg.type === "TRIGGER_EXPORT_CONVERSATION") {
          handleExportFullConversation()
            .then(() => sendResponse({ ok: true }))
            .catch((err) => sendResponse({ ok: false, error: formatErrorMessage(err) }));
          return true;
        }
        return false;
      },
    );
  }
}

bootstrap();
