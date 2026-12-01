/**
 * Message protocol for the Teams Chat Exporter code (modules `teams` and
 * `sharepoint`). Action names are the original Teams Chat Exporter names; the
 * `module` tag says which feature area (and which module toggle) owns them.
 *
 * Every message is `{ module, action, ...payload }` (see src/core/messages.ts).
 * The one content bundle (`teams/content/main.js`) answers both tags, but only
 * for features whose module is enabled.
 *
 * Owner: the Teams core port. Other ports may read this file; refine payload
 * types here rather than redefining them.
 */
import type { ModuleMessage } from "../../core/messages.ts";

/** Chat, meetings and the chat viewer → module "teams". */
export const TEAMS_ACTIONS = [
  // panel / meetings page → content (tab)
  "getState",
  "getCurrentChat",
  "extractActiveChat",
  // content → background
  "traceChatHistory",
  "openResults",
  "extract",
  "download",
  // background → content
  "chatHistoryRequestObserved",
  // content → extension pages (broadcast)
  "extractionProgress",
  // My meetings: meetings page → content (tab), and content → page broadcasts
  "meetings:listCalendar",
  "meetings:moveCalendar",
  "meetings:openCalendarEntry",
  "meetings:calendar",
  "meetings:reconnectCalendar",
  "meetings:listChats",
  "meetings:stopChatScan",
  "meetings:openChatEntry",
  "meetings:recapDetails",
  "meetings:chatProgress",
  "meetings:seriesResult"
] as const;

/** Transcripts and recordings (Teams recap, SharePoint, Stream) → module "sharepoint". */
export const SHAREPOINT_ACTIONS = [
  // panel → content (tab)
  "getTranscriptStatus",
  "extractTranscript",
  "getVideoModules",
  "downloadVideo",
  "stopVideoDownload",
  "startBatchTranscript",
  "cancelBatchTranscript",
  "getBatchTranscriptStatus",
  "getRecapOccurrences",
  // content → background
  "getSharePointTokens",
  "getTranscriptSpeakers",
  "storeTranscriptAPIMeta",
  "getTranscriptAPIMeta",
  // background → content
  "getLocalTranscriptSpeakers",
  "transcriptAPIMetaUpdated",
  "sharePointTokenCaptured"
] as const;

export type TeamsAction = (typeof TEAMS_ACTIONS)[number];
export type SharePointAction = (typeof SHAREPOINT_ACTIONS)[number];

export type TeamsMessage = ModuleMessage<TeamsAction> & { module: "teams" };
export type SharePointMessage = ModuleMessage<SharePointAction> & { module: "sharepoint" };

export function teamsMessage(action: TeamsAction, payload: Record<string, unknown> = {}): TeamsMessage {
  return { ...payload, module: "teams", action };
}

export function sharepointMessage(action: SharePointAction, payload: Record<string, unknown> = {}): SharePointMessage {
  return { ...payload, module: "sharepoint", action };
}

/** Extraction progress broadcast (content → extension pages). */
export interface ExtractionProgress {
  status: "started" | "progress" | "complete" | "error" | string;
  count?: number;
  message?: string;
}

/** Built content script and its CSS (relative to the extension root). */
export const TEAMS_CONTENT_JS = "teams/content/main.js";
export const TEAMS_CONTENT_CSS = "teams/transcriptStyles.css";

export const TEAMS_HOST_MATCHES = [
  "*://teams.microsoft.com/*",
  "*://*.teams.microsoft.com/*",
  "*://teams.cloud.microsoft/*"
];
export const SHAREPOINT_HOST_MATCHES = ["*://*.sharepoint.com/*", "https://*/*stream.aspx*"];
export const OUTLOOK_CALENDAR_MATCHES = ["https://outlook.office.com/hosted/calendar/*"];
