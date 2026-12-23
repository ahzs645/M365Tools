/**
 * Message protocol for the Teams Chat Exporter code (modules `teams` and
 * `sharepoint`). Action names are the original Teams Chat Exporter names; the
 * `module` tag says which feature area (and which module toggle) owns them.
 *
 * Every message is `{ module, action, ...payload }` (see src/core/messages.ts).
 * The one content bundle (`teams/content/main.js`) answers both tags, but only
 * for features whose module is enabled. `meetings:*` actions are answered by
 * `teams/content/meetings.js` (Teams top frame and the Outlook calendar frame).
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
  // MCP (background) → content: extract the open chat and return it (no viewer)
  "exportActiveChat",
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
  "meetings:seriesResult",
  // Extension workbench → background
  "liveBrowse",
  "org:status",
  "org:profile",
  "org:connect",
  "org:pollSignIn",
  "org:disconnect",
  "org:sync",
  "org:refreshIfStale",
  "org:downloadResult"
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
  "getRecapContext",
  "getRecapOccurrences",
  // MCP (background) → content: download methods of the frame with the player
  "getRecordingInfo",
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

export function isTeamsAction(value: unknown): value is TeamsAction {
  return typeof value === "string" && (TEAMS_ACTIONS as readonly string[]).includes(value);
}

export function isSharePointAction(value: unknown): value is SharePointAction {
  return typeof value === "string" && (SHAREPOINT_ACTIONS as readonly string[]).includes(value);
}

// ---------------------------------------------------------------------------
// Chat data (stored in chrome.storage.local, read by the chat viewer)
// ---------------------------------------------------------------------------

export interface ChatAttachment {
  type: string;
  name: string;
  href?: string;
}

export interface ChatEmbeddedImage {
  src: string;
  alt: string;
  title?: string;
  itemtype?: string;
  isEmoji: boolean;
}

export interface ChatReaction {
  emoji: string;
  key: string;
  count: number;
  users: string[];
}

/** One message as the extractors produce it (API and chat-pane paths). */
export interface ChatMessage {
  id?: string | null;
  author: string;
  timestamp: string;
  isoTimestamp: string | null;
  message: string;
  content: string;
  attachments: ChatAttachment[];
  embeddedImages: ChatEmbeddedImage[];
  reactions: ChatReaction[];
  type: string | null;
  /** Avatar URL, replaced by a data: URI (or null) once avatars are embedded. */
  avatar?: string | null;
  /** Original avatar URL, set when the avatar was embedded. */
  avatarUrl?: string;
}

/** `{ [conversation name]: messages }` — one extraction. */
export type ChatExtraction = Record<string, ChatMessage[]>;

/** Storage keys, unchanged from Teams Chat Exporter. */
export const SAVED_EXTRACTIONS_KEY = "savedExtractions";
export const SAVED_EXTRACTIONS_META_KEY = "savedExtractionsMeta";
export const LATEST_EXTRACTION_KEY = "teamsChatData";

/**
 * savedExtractions:     { "[<locale time>] <chat name>": messages[] }
 * savedExtractionsMeta: { <same key>: { name, source: 'extract', savedAt } }
 * teamsChatData:        the latest extraction only (fallback for the viewer)
 */
export interface SavedExtractionMeta {
  name: string;
  source: string;
  savedAt: string;
}

// ---------------------------------------------------------------------------
// Payloads and replies
// ---------------------------------------------------------------------------

/** Extraction progress broadcast (content → extension pages). */
export interface ExtractionProgress {
  status: "started" | "progress" | "empty" | "done" | "error";
  count?: number;
  message?: string;
}

/** `getState` reply. */
export interface ChatStateReply {
  currentChat: string;
  calendar?: boolean;
  chatOpen?: boolean;
}

/** `openResults` / `download` reply. */
export interface OpenResultsReply {
  success: boolean;
  keys?: string[];
  error?: string;
}

/** `exportActiveChat` reply. */
export type ExportActiveChatReply =
  | { ok: true; data: ChatExtraction | null }
  | { ok: false; error: string };

/** `getTranscriptStatus` reply. */
export interface TranscriptStatusReply {
  recap?: boolean;
  series?: boolean;
  available: boolean;
  hasVideo: boolean;
  isVideoPage: boolean;
  source: "api" | "dom" | null;
  apiAvailable: boolean;
  domAvailable: boolean;
}

/** `extractTranscript` reply. */
export type ExtractTranscriptReply =
  | { success: true; vtt: string; txt: string; title: string; source: string }
  | { success: false; error: string };

export interface VideoModuleInfo {
  name: "directDownload" | "manifestDownload" | "mseCaptureDownload" | "captureStreamDownload";
  label: string;
  description: string;
  available: boolean;
}

/** `getVideoModules` reply. */
export interface VideoModulesReply {
  modules: VideoModuleInfo[];
}

/** `getRecordingInfo` reply (MCP). */
export interface RecordingInfoReply extends VideoModulesReply {
  title: string;
  hasVideo: boolean;
  hasPlayer: boolean;
  isVideoPage: boolean;
  topFrame: boolean;
  url: string;
  durationSeconds: number | null;
  file: { name: string | null; sizeBytes: number | null; hasDownloadUrl: boolean } | null;
}

/** A captured SharePoint token (background memory and `sharePointTokens` storage). */
export interface SharePointTokenEntry {
  token: string;
  capturedAt: number;
  host?: string;
}
export type SharePointTokenMap = Record<string, SharePointTokenEntry>;
export const SHAREPOINT_TOKENS_STORAGE_KEY = "sharePointTokens";

/** Transcript API metadata (from `readcollabobject`), keyed by meeting. */
export interface TranscriptApiResource {
  location?: string;
  [key: string]: unknown;
}
export interface TranscriptApiMeta {
  resources?: Record<string, TranscriptApiResource>;
  [key: string]: unknown;
}
export type TranscriptApiMetaMap = Record<string, TranscriptApiMeta>;

/** `getTranscriptAPIMeta` reply. */
export interface TranscriptApiCacheEntry {
  metadata?: TranscriptApiMetaMap;
  tokens?: SharePointTokenMap;
}

/** Summary of an observed chat history request (background → content console). */
export interface ChatHistoryRequestSummary {
  method: string;
  host: string;
  route: string;
  queryKeys: string[];
  status: number;
  browserWorker: boolean;
  matchedChat: boolean;
}

// ---------------------------------------------------------------------------
// Scripts and hosts
// ---------------------------------------------------------------------------

/** Built content scripts and their CSS (relative to the extension root). */
export const TEAMS_CONTENT_JS = "teams/content/main.js";
export const TEAMS_MEETINGS_JS = "teams/content/meetings.js";
export const TEAMS_CONTENT_CSS = "teams/transcriptStyles.css";

export const TEAMS_HOST_MATCHES = [
  "*://teams.microsoft.com/*",
  "*://*.teams.microsoft.com/*",
  "*://teams.cloud.microsoft/*"
];
export const SHAREPOINT_HOST_MATCHES = ["*://*.sharepoint.com/*", "https://*/*stream.aspx*"];
export const OUTLOOK_CALENDAR_MATCHES = ["https://outlook.office.com/hosted/calendar/*"];

/** Page-world scripts, in injection order (built to `teams/page/<name>.js`). */
export const PAGE_SCRIPTS = {
  /** Shared panel/toast helpers and transcript formatting for page-world scripts. */
  sharedUi: ["tceUI", "transcriptUtils"],
  /** Chat export: token capture and context bridge. */
  chat: ["chatFetchOverride", "contextBridge"],
  /** Transcripts and recordings. */
  transcript: ["transcriptAPIFetcher", "transcriptFetchOverride"],
  video: [
    "videoDownloadOverride",
    "videoDownload/directDownload",
    "videoDownload/manifestDownload",
    "videoDownload/mseCaptureDownload",
    "videoDownload/captureStreamDownload",
    "videoDownload/fmp4ToMp4",
    "videoDownload/coordinator"
  ],
  batch: ["batchTranscriptDownload"]
} as const;

export function pageScriptPath(name: string): string {
  return `teams/page/${name}.js`;
}

export function isTeamsHostname(hostname: string): boolean {
  return hostname === "teams.cloud.microsoft" || hostname === "teams.microsoft.com" || hostname.endsWith(".teams.microsoft.com");
}

/** Same classification as the original popup: Teams, SharePoint/Stream, or other. */
export function classifyUrl(url: string | undefined): { site: "teams" | "stream" | "other"; isTeamsCloud?: boolean } {
  try {
    if (!url) return { site: "other" };
    const { protocol, hostname } = new URL(url);
    if (protocol !== "https:" && protocol !== "http:") return { site: "other" };
    const isTeamsCloud = hostname === "teams.cloud.microsoft";
    if (isTeamsHostname(hostname)) return { site: "teams", isTeamsCloud };
    if (hostname === "sharepoint.com" || hostname.endsWith(".sharepoint.com") || url.includes("stream.aspx")) {
      return { site: "stream" };
    }
  } catch {
    return { site: "other" };
  }
  return { site: "other" };
}
