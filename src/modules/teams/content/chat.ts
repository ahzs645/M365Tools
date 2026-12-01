/**
 * Chat export (module `teams`): the open chat's name and the extraction run
 * with in-page feedback and `extractionProgress` broadcasts.
 */
import { ExtractionEngine } from "../lib/extractionEngine.ts";
import { getTceUI } from "../lib/tceUI.ts";
import { TeamsVariantDetector } from "../lib/teamsVariantDetector.ts";
import {
  teamsMessage,
  type ChatExtraction,
  type ExtractionProgress,
  type OpenResultsReply
} from "../protocol.ts";
import { IS_TOP_FRAME } from "./frames.ts";
import { broadcast } from "./runtime.ts";

const extractionEngine = new ExtractionEngine();

/** The open chat's name, for `getState` (several methods, first match wins). */
export const getCurrentChatName = (): string => {
  let currentChatName: string | null = null;

  // Prefer the active chat header on Teams cloud.
  const h2 = document.querySelector('[id^="chat-header-"] h2') || document.querySelector("h2");
  if (h2 && h2.textContent) {
    const name = h2.textContent.trim();
    // Allow commas for "Last, First" format names
    if (name.length > 0 && name.length < 100 && !name.includes("Microsoft")) {
      currentChatName = name;
    }
  }

  // Method 2: Teams v2 header selectors
  if (!currentChatName) {
    const headerSelectors = [
      '[data-tid="chat-header-title"]',
      '[data-tid="thread-header-title"]',
      '[data-tid="chat-title"]',
      ".fui-ThreadHeader__title",
      "main h1",
      '[role="main"] h1',
      '[role="heading"][aria-level="1"]'
    ];
    for (const selector of headerSelectors) {
      const el = document.querySelector(selector);
      if (el && el.textContent) {
        const name = el.textContent.trim();
        if (name.length > 0 && name.length < 100) {
          currentChatName = name;
          break;
        }
      }
    }
  }

  // Method 3: Selected sidebar item
  if (!currentChatName) {
    const selectedItem = document.querySelector('[aria-selected="true"]');
    if (selectedItem) {
      const firstLine = selectedItem.textContent?.split("\n")[0]?.trim();
      if (firstLine && firstLine.length > 0 && firstLine.length < 50) {
        currentChatName = firstLine;
      }
    }
  }

  // Method 4: TeamsVariantDetector fallback
  if (!currentChatName) {
    currentChatName = TeamsVariantDetector.getCurrentChatTitle();
  }

  return currentChatName || "No chat open";
};

export const getCurrentChatTitle = (): string => TeamsVariantDetector.getCurrentChatTitle();

const broadcastExtraction = (detail: ExtractionProgress): void => {
  broadcast(teamsMessage("extractionProgress", { ...detail }));
};

let chatExtractionRunning = false;
export const isChatExtractionRunning = (): boolean => chatExtractionRunning;

export interface ChatExtractionOptions {
  /**
   * true (default): store the extraction and open it in the viewer, like
   * "Extract This Chat". false: only return it (MCP export; the caller stores it).
   */
  openViewer?: boolean;
}

/**
 * Runs extractionEngine.extractActiveChat() with in-page feedback. Resolves to
 * the extraction, `null` when no messages were found, or `undefined` when an
 * extraction was already running. Errors are reported in-page and rethrown
 * only when `openViewer` is false.
 */
export const runChatExtraction = async (options: ChatExtractionOptions = {}): Promise<ChatExtraction | null | undefined> => {
  const openViewer = options.openViewer !== false;
  if (chatExtractionRunning) return undefined;
  chatExtractionRunning = true;
  const UI = getTceUI();

  const progress = UI.toast({ kind: "progress", title: "Extracting chat", message: "Looking for messages…" });
  broadcastExtraction({ status: "started", count: 0, message: "Looking for messages…" });

  let count = 0;
  const report = (message: string) => {
    progress.update({ message });
    broadcastExtraction({ status: "progress", count, message });
  };

  // Progress hooks for this run only.
  const api = extractionEngine.apiMessageExtractor;
  api.onPayloadExtracted = (result) => {
    count += result.length;
    report(`Extracting chat… ${count.toLocaleString()} messages`);
  };
  extractionEngine.hooks = {
    beforeScroll: async () => {
      report("Scrolling to load older messages…");
      if (IS_TOP_FRAME && window.location.hostname === "teams.cloud.microsoft") {
        const header = document.querySelector('[id^="chat-header-19:"]');
        if (header) {
          const chatId = header.id.slice("chat-header-".length);
          try {
            const response = (await chrome.runtime.sendMessage(teamsMessage("traceChatHistory", { chatId }))) as
              | { tracing?: boolean }
              | undefined;
            if (response?.tracing) console.info("[Teams native chat history] Trace started");
          } catch {
            console.warn("[Teams native chat history] Trace unavailable");
          }
        }
      }
    },
    beforeEmbedAvatars: (messages) => {
      count = messages.length;
      report(`Preparing ${count.toLocaleString()} messages…`);
    }
  };
  const restore = () => {
    api.onPayloadExtracted = null;
    extractionEngine.hooks = {};
  };

  try {
    const result = await extractionEngine.extractActiveChat();
    restore();
    if (!result) {
      progress.update({
        kind: "warning",
        title: "No messages found",
        message: "Open a chat and let it load, then try again.",
        timeout: 0
      });
      broadcastExtraction({ status: "empty", count: 0, message: "No messages found" });
      return null;
    }
    const total = Object.values(result).reduce((n, msgs) => n + (Array.isArray(msgs) ? msgs.length : 0), 0);
    if (!openViewer) {
      progress.update({
        kind: "success",
        title: "Chat extracted",
        message: `Extracted ${total.toLocaleString()} messages.`
      });
      broadcastExtraction({ status: "done", count: total, message: "Extracted" });
      return result;
    }
    const response = (await chrome.runtime.sendMessage(teamsMessage("openResults", { data: result }))) as
      | (OpenResultsReply & { ok?: boolean })
      | undefined;
    if (response && (response.success === false || response.ok === false)) {
      throw new Error(response.error || "The viewer could not be opened.");
    }
    progress.update({
      kind: "success",
      title: "Chat extracted",
      message: `Opened ${total.toLocaleString()} messages in the viewer.`
    });
    broadcastExtraction({ status: "done", count: total, message: "Opened in viewer" });
    return result;
  } catch (error) {
    const message = (error instanceof Error ? error.message : "") || String(error);
    console.error("Error extracting active chat:", error);
    progress.update({ kind: "error", title: "Chat extraction failed", message });
    broadcastExtraction({ status: "error", count, message });
    if (!openViewer) throw error;
    return undefined;
  } finally {
    restore();
    chatExtractionRunning = false;
  }
};
