/**
 * Teams (chat export, chat viewer, My meetings) background.
 *
 * - Content scripts: the shared content bundle (+ CSS) on Teams hosts, and
 *   the My meetings script on the Teams top frame and the Outlook calendar
 *   frame Teams hosts.
 * - Messages: traceChatHistory (diagnostics), openResults / download (store
 *   an extraction and open the viewer), extract (legacy relay).
 * - webRequest: the chat history trace (only while the module is on).
 */
import { NOT_HANDLED, type BackgroundContext, type BackgroundModule } from "../../background/types.ts";
import type { ModuleMessage } from "../../core/messages.ts";
import { isFromExtensionPage, pageUrl } from "../../shared/chrome.ts";
import { installTeamsSessions } from "./mcp/session.ts";
import { teamsMcpHandlers } from "./mcp/handlers.ts";
import { beginOrgSignIn, disconnectOrg, pollOrgSignIn } from "./org/auth.ts";
import { recordOrgDownload } from "./org/mcp.ts";
import { directoryProfile } from "./org/profile.ts";
import { orgStatus, refreshStaleGraph, startOrgSync, stopOrgSync } from "./org/sync.ts";
import { getSnapshot } from "./pages/org/snapshot.ts";
import { storeExtraction } from "./lib/savedExtractions.ts";
import {
  OUTLOOK_CALENDAR_MATCHES,
  TEAMS_CONTENT_CSS,
  TEAMS_CONTENT_JS,
  TEAMS_HOST_MATCHES,
  TEAMS_MEETINGS_JS,
  teamsMessage,
  type ChatExtraction,
  type ChatHistoryRequestSummary,
  type OpenResultsReply
} from "./protocol.ts";

// ---------------------------------------------------------------------------
// Chat viewer
// ---------------------------------------------------------------------------

/** Opens a new viewer tab; `?select=<key>` selects the freshly stored conversation. */
function openResultsTab(keys: string[]): void {
  const url = pageUrl("teams", "results", keys.length ? { select: keys[0] } : undefined);
  void chrome.tabs.create({ url });
}

// ---------------------------------------------------------------------------
// Chat history trace (diagnostics for the API export)
// ---------------------------------------------------------------------------

const teamsCloudOrigin = "https://teams.cloud.microsoft";
interface ChatHistoryTrace {
  chatId: string;
  expiresAt: number;
  seen: Set<string>;
}
const chatHistoryTraces = new Map<number, ChatHistoryTrace>();
const historyRouteParts = new Set([
  "api", "mt", "chatsvc", "amer", "emea", "apac", "v1", "v2", "beta", "users", "me",
  "chats", "chat", "conversations", "threads", "messages", "history", "items", "batch", "$batch"
]);
const historyQueryKeys = new Set(["view", "pagesize", "starttime", "syncstate", "$top", "before", "anchor", "skiptoken"]);
const genericHistoryRoute = /\/(?:\$?batch|messages|history|sync)(?:\/|$)/i;

function observeChatHistory(details: chrome.webRequest.WebResponseCacheDetails): void {
  if (!chatHistoryTraces.size || (details.initiator && details.initiator !== teamsCloudOrigin)) return;
  const url = new URL(details.url);
  let pathname: string;
  try {
    pathname = decodeURIComponent(url.pathname);
  } catch {
    return;
  }

  for (const [tabId, trace] of chatHistoryTraces) {
    if (details.timeStamp > trace.expiresAt) {
      chatHistoryTraces.delete(tabId);
      continue;
    }
    if (details.tabId !== tabId && details.tabId !== -1) continue;
    const pathParts = pathname.split("/");
    const identifiers = [...pathParts, ...url.searchParams.values()];
    const sameChat = identifiers.includes(trace.chatId);
    // A worker may omit the initiator, or issue a batched request without a
    // chat ID in its URL. Only label requests as matched when the URL agrees.
    if (
      !sameChat &&
      (details.initiator !== teamsCloudOrigin ||
        !genericHistoryRoute.test(pathname) ||
        identifiers.some((value) => value.startsWith("19:")))
    )
      continue;

    const segments = pathParts.map((segment) => {
      if (segment === trace.chatId) return "{chatId}";
      if (segment === "" || historyRouteParts.has(segment.toLowerCase())) return segment;
      return "{value}";
    });
    const summary: ChatHistoryRequestSummary = {
      method: details.method,
      host: url.hostname,
      route: segments.join("/"),
      queryKeys: [...url.searchParams.keys()].filter((key) => historyQueryKeys.has(key.toLowerCase())),
      status: details.statusCode,
      browserWorker: details.tabId === -1,
      matchedChat: sameChat
    };
    const key = JSON.stringify(summary);
    if (trace.seen.has(key)) continue;
    trace.seen.add(key);
    chrome.tabs.sendMessage(tabId, teamsMessage("chatHistoryRequestObserved", { summary }), { frameId: 0 }, () => {
      if (chrome.runtime.lastError) chatHistoryTraces.delete(tabId);
    });
  }
}

function traceChatHistory(message: ModuleMessage, sender: chrome.runtime.MessageSender): { tracing: boolean } {
  const tabId = sender.tab?.id;
  const chatId = message.chatId;
  if (
    sender.origin !== teamsCloudOrigin ||
    sender.frameId !== 0 ||
    !tabId ||
    typeof chatId !== "string" ||
    !/^19:[\w@.:-]{10,200}$/i.test(chatId)
  ) {
    return { tracing: false };
  }
  chatHistoryTraces.set(tabId, { chatId, expiresAt: Date.now() + 45_000, seen: new Set() });
  return { tracing: true };
}

// ---------------------------------------------------------------------------
// Module
// ---------------------------------------------------------------------------

const liveBrowseTools = new Set([
  "teams_connection_status", "teams_search_messages", "teams_list_chats", "teams_read_messages",
  "teams_list_teams", "teams_find_people", "teams_list_meetings", "teams_get_meeting", "teams_search_transcripts"
]);

export const teamsBackground: BackgroundModule = {
  id: "teams",
  contentScripts: [
    {
      id: "teams:content",
      js: [TEAMS_CONTENT_JS],
      css: [TEAMS_CONTENT_CSS],
      matches: TEAMS_HOST_MATCHES,
      runAt: "document_start",
      allFrames: true
    },
    {
      id: "teams:meetings",
      js: [TEAMS_MEETINGS_JS],
      matches: TEAMS_HOST_MATCHES,
      runAt: "document_idle"
    },
    {
      id: "teams:meetings-calendar",
      js: [TEAMS_MEETINGS_JS],
      matches: OUTLOOK_CALENDAR_MATCHES,
      runAt: "document_idle",
      allFrames: true
    }
  ],

  install(context: BackgroundContext) {
    installTeamsSessions(context);
    context.onSettingsChanged(settings => { if (!settings.modules.teams) stopOrgSync(); });
    chrome.webRequest.onCompleted.addListener(
      (details) => {
        if (!context.isEnabled("teams")) {
          chatHistoryTraces.clear();
          return;
        }
        observeChatHistory(details);
      },
      {
        urls: ["https://teams.cloud.microsoft/*", "https://*.teams.microsoft.com/*"],
        types: ["xmlhttprequest", "other"]
      }
    );
  },

  async onMessage(message, sender) {
    if (message.action.startsWith("org:")) {
      if (!isFromExtensionPage(sender, "src/modules/teams/pages/org/index.html")) return NOT_HANDLED;
      switch (message.action) {
        case "org:status": return { ok: true, data: await orgStatus() };
        case "org:profile": return { ok: true, data: await directoryProfile(message.person, message.snapshotId) };
        case "org:connect": return { ok: true, data: await beginOrgSignIn(message.tenantId, message.clientId) };
        case "org:pollSignIn": return { ok: true, data: await pollOrgSignIn() };
        case "org:disconnect":
          stopOrgSync();
          await disconnectOrg();
          return { ok: true };
        case "org:sync": return { ok: true, data: await startOrgSync() };
        case "org:refreshIfStale":
          await refreshStaleGraph(await getSnapshot());
          return { ok: true };
        case "org:downloadResult":
          recordOrgDownload(message.requestId, message.downloadId, message.error);
          return { ok: true };
        default: return NOT_HANDLED;
      }
    }
    if (message.action === "liveBrowse") {
      // Browser workbench requests are accepted only from extension-owned pages.
      if (sender.id !== chrome.runtime.id || !sender.url?.startsWith(chrome.runtime.getURL(""))) return NOT_HANDLED;
      const tool = message.tool;
      if (typeof tool !== "string" || !liveBrowseTools.has(tool) || !message.input || typeof message.input !== "object") {
        throw new Error("Choose a Teams search or browsing tool.");
      }
      const data = await teamsMcpHandlers[tool](message.input as Record<string, unknown>, { writesAllowed: false });
      return { ok: true, data };
    }
    switch (message.action) {
      case "traceChatHistory":
        return traceChatHistory(message, sender);

      case "extract": {
        // Legacy relay to the active tab (kept for parity; the content script
        // answers it as an unknown action).
        const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
        if (tab?.id) {
          chrome.tabs.sendMessage(tab.id, teamsMessage("extract", { selectAll: message.selectAll }), () => {
            void chrome.runtime.lastError; // silently ignore
          });
        }
        return NOT_HANDLED;
      }

      case "download":
      case "openResults": {
        // Persist the extraction, then open the viewer with the stored key
        // selected. The viewer reads everything from storage, so an extraction
        // appears exactly once in its sidebar.
        const keys = await storeExtraction(message.data as ChatExtraction | undefined);
        openResultsTab(keys);
        return { success: true, keys } satisfies OpenResultsReply;
      }

      default:
        // Broadcasts meant for extension pages (extractionProgress, meetings:*).
        return NOT_HANDLED;
    }
  },

  mcp: {
    handlers: teamsMcpHandlers,
    isWrite: () => false
  }
};
