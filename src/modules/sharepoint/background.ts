import { openServicePage } from "../../background/servicePages.ts";
import { catalog, readRows, matchingFolders, folderFiles } from "./listReader.ts";
import { savePreset } from "./extraction.ts";
/**
 * SharePoint & Stream (transcripts and recordings) background.
 *
 * - Content scripts: the shared Teams Chat Exporter bundle (+ CSS) wherever
 *   transcripts and recordings live: Teams (recaps, Stream-in-Teams),
 *   SharePoint and Stream pages.
 * - webRequest: captures the Authorization header of SharePoint requests so
 *   the transcript API and batch downloader can call SharePoint (only while
 *   the module is on).
 * - Messages: getSharePointTokens, getTranscriptSpeakers,
 *   storeTranscriptAPIMeta, getTranscriptAPIMeta.
 */
import { NOT_HANDLED, type BackgroundContext, type BackgroundModule } from "../../background/types.ts";
import {
  SHAREPOINT_HOST_MATCHES,
  TEAMS_CONTENT_CSS,
  TEAMS_CONTENT_JS,
  TEAMS_HOST_MATCHES,
  sharepointMessage,
  type SharePointTokenMap,
  type TranscriptApiCacheEntry,
  type TranscriptApiMetaMap
} from "../teams/protocol.ts";
import { sharepointMcpHandlers } from "./mcp/handlers.ts";
import { capturedTokens, rememberToken } from "./tokens.ts";

// === SharePoint Token Capture via webRequest ===
function captureToken(details: chrome.webRequest.WebRequestHeadersDetails): void {
  if (!details.requestHeaders) return;

  const authHeader = details.requestHeaders.find((h) => h.name.toLowerCase() === "authorization");
  if (!authHeader || !authHeader.value) return;

  try {
    const host = new URL(details.url).hostname;

    // Only capture for sharepoint.com hosts
    if (!host.includes("sharepoint.com") && !host.includes("sharepoint.us")) return;

    // Kept in memory and stored in chrome.storage.local for content scripts to read
    rememberToken(host, authHeader.value);

    // Also forward to the tab immediately
    if (details.tabId > 0) {
      chrome.tabs.sendMessage(
        details.tabId,
        sharepointMessage("sharePointTokenCaptured", { host, token: authHeader.value, capturedAt: Date.now() }),
        () => {
          void chrome.runtime.lastError; // tab may not have the content script yet
        }
      );
    }
  } catch {
    // Invalid URL, ignore
  }
}

// Transcript API metadata from any frame (top frame or iframe), per tab.
const transcriptAPICache: Record<number, TranscriptApiCacheEntry> = {};

/** Ask the live transcript frame for speaker names. */
function localTranscriptSpeakers(tabId: number): Promise<Record<string, string>> {
  // No transcript text or speaker cache is persisted, and entry IDs prevent
  // names crossing into another meeting.
  return new Promise((resolve) => {
    chrome.tabs.sendMessage(tabId, sharepointMessage("getLocalTranscriptSpeakers"), (response?: { speakers?: Record<string, string> }) => {
      resolve(chrome.runtime.lastError ? {} : response?.speakers || {});
    });
  });
}

export const sharepointBackground: BackgroundModule = {
  id: "sharepoint",
  contentScripts: [
    {
      id: "sharepoint:content",
      js: [TEAMS_CONTENT_JS],
      css: [TEAMS_CONTENT_CSS],
      // Teams hosts too: recaps and Stream-in-Teams show transcripts and recordings.
      matches: [...SHAREPOINT_HOST_MATCHES, ...TEAMS_HOST_MATCHES],
      runAt: "document_start",
      allFrames: true
    }
  ],

  install(context: BackgroundContext) {
    chrome.webRequest.onBeforeSendHeaders.addListener(
      (details) => {
        if (context.isEnabled("sharepoint")) captureToken(details);
      },
      {
        urls: ["*://*.sharepoint.com/*", "*://*.sharepoint.us/*"],
        types: ["xmlhttprequest", "other"]
      },
      ["requestHeaders"]
    );
  },

  async onMessage(message, sender) {
    const tabId = sender.tab?.id;
    switch (message.action) {
      case "browseLists":
      case "readList":
      case "openLibrarySite":
      case "matchingFolders":
      case "folderFiles":
      case "saveExtractionPreset": {
        if (sender.id !== chrome.runtime.id || !sender.url?.startsWith(chrome.runtime.getURL(""))) throw new Error("Open this tool from the extension.");
        if (message.action === "saveExtractionPreset") { await savePreset(message.input, message.createOnly === true); return { ok: true }; }
        if (message.action === "openLibrarySite") return openServicePage("sharepoint-site", { url: message.input });
        if (message.action === "matchingFolders") return matchingFolders(message.input);
        if (message.action === "folderFiles") return folderFiles(message.input);
        return message.action === "browseLists" ? catalog(message.input) : readRows(message.input);
      }
      case "getSharePointTokens":
        // Refresh from storage in case the worker restarted since capture
        return { tokens: await capturedTokens() };

      case "getTranscriptSpeakers":
        return { speakers: tabId ? await localTranscriptSpeakers(tabId) : {} };

      case "storeTranscriptAPIMeta": {
        if (tabId) {
          const entry = (transcriptAPICache[tabId] ||= {});
          entry.metadata = { ...(entry.metadata || {}), ...((message.metadata as TranscriptApiMetaMap) || {}) };
          if (message.tokens) {
            entry.tokens = { ...(entry.tokens || {}), ...(message.tokens as SharePointTokenMap) };
          }
          // Broadcast to all frames in this tab so the iframe content script can use it
          chrome.tabs.sendMessage(
            tabId,
            sharepointMessage("transcriptAPIMetaUpdated", { metadata: entry.metadata, tokens: entry.tokens || {} }),
            () => {
              void chrome.runtime.lastError;
            }
          );
        }
        return { ok: true };
      }

      case "getTranscriptAPIMeta":
        return (tabId !== undefined && transcriptAPICache[tabId]) || {};

      default:
        return NOT_HANDLED;
    }
  },

  mcp: {
    handlers: sharepointMcpHandlers,
    isWrite: () => false
  }
};
