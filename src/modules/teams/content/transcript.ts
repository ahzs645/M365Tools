/**
 * Transcripts (module `sharepoint`): speaker names, SharePoint tokens,
 * cross-frame transcript API metadata, transcript data and readiness.
 */
import { getTceUI } from "../lib/tceUI.ts";
import { getTranscriptUtils, type TranscriptEntry } from "../lib/transcriptUtils.ts";
import {
  sharepointMessage,
  type SharePointTokenMap,
  type TranscriptApiCacheEntry,
  type TranscriptApiMeta,
  type TranscriptApiMetaMap,
  type TranscriptApiResource
} from "../protocol.ts";
import { readJsonAttribute } from "./dom.ts";
import { sendQuiet } from "./runtime.ts";

export interface TranscriptData {
  vtt: string;
  txt: string;
  source: string;
}

export interface TranscriptReadiness {
  ready: boolean;
  api: boolean;
  dom: boolean;
  source: "api" | "dom" | null;
}

/** Captured cdnmedia/transcripts response (written by transcriptAPIFetcher). */
interface CapturedTranscript {
  rawVtt?: string;
  entryCount?: number;
  entries?: TranscriptEntry[];
}

/**
 * Helpers the page-world transcriptFetchOverride exposes as
 * `window.__teamsTranscriptUtils`. That global lives in the page world, so in
 * this isolated world it is normally undefined; the original content script
 * read it anyway and the fallbacks below are what actually run.
 */
interface PageTranscriptUtils {
  buildVttTranscript(entries: TranscriptEntry[]): string;
  buildTxtTranscript(entries: TranscriptEntry[]): string;
  parsePTDuration?(value: unknown): string;
  extractFromReactState?(): TranscriptEntry[] | null;
}

/** Page-world globals as seen from this world (normally all undefined here). */
interface PageGlobals {
  __teamsTranscriptUtils?: PageTranscriptUtils;
  __transcriptAPIData?: TranscriptApiMetaMap;
  __sharePointTokens?: SharePointTokenMap;
  __capturedTranscriptContent?: Record<string, CapturedTranscript>;
}
const pageGlobals = (): PageGlobals => window as unknown as PageGlobals;

const TOKEN_MAX_AGE_MS = 30 * 60 * 1000;

// --- Forward SharePoint tokens from background to page context ---
export const forwardTokenToPage = (host: string, token: string, capturedAt: number): void => {
  document.dispatchEvent(new CustomEvent("teamsSharePointToken", { detail: { host, token, capturedAt } }));
};

/** Load any previously captured tokens (on startup). */
export const loadCapturedTokens = async (): Promise<void> => {
  const response = await sendQuiet<{ tokens?: SharePointTokenMap }>(sharepointMessage("getSharePointTokens"));
  if (!response) return;
  for (const [host, entry] of Object.entries(response.tokens || {})) {
    if (entry?.token) forwardTokenToPage(host, entry.token, entry.capturedAt);
  }
};

// --- Cross-frame transcript API metadata ---
let lastAPIMetaUpdate = 0;
/** Forward API metadata from the page's hidden div to the background. */
const forwardAPIMetaToBackground = (): void => {
  const apiDiv = document.getElementById("transcript-api-data");
  if (!apiDiv) return;
  const updated = parseInt(apiDiv.getAttribute("data-updated") || "0");
  if (updated <= lastAPIMetaUpdate) return;
  lastAPIMetaUpdate = updated;
  try {
    const metadata = JSON.parse(apiDiv.getAttribute("data-transcript-api") || "{}") as TranscriptApiMetaMap;
    const tokens = JSON.parse(apiDiv.getAttribute("data-sp-tokens") || "{}") as SharePointTokenMap;
    if (Object.keys(metadata).length > 0 || Object.keys(tokens).length > 0) {
      void sendQuiet(sharepointMessage("storeTranscriptAPIMeta", { metadata, tokens }));
    }
  } catch {
    // ignore malformed bridge data
  }
};

// Cross-frame metadata received from the background
let crossFrameAPIMeta: TranscriptApiMetaMap = {};
let crossFrameTokens: SharePointTokenMap = {};

export const setCrossFrameMeta = (metadata: unknown, tokens: unknown): void => {
  crossFrameAPIMeta = (metadata && typeof metadata === "object" ? metadata : {}) as TranscriptApiMetaMap;
  crossFrameTokens = (tokens && typeof tokens === "object" ? tokens : {}) as SharePointTokenMap;
  console.log(
    "[Teams Chat Extractor] Received cross-frame API metadata:",
    Object.keys(crossFrameAPIMeta).length,
    "entries"
  );
};

export const getLocalTranscriptSpeakers = (): Record<string, string> => {
  const div = document.getElementById("teams-chat-exporter-transcript-data");
  return getTranscriptUtils().speakerMap(div?.getAttribute("data-vtt") || div?.textContent || "");
};

let transcriptSpeakers: Record<string, string> = {};
export const refreshTranscriptSpeakers = async (): Promise<void> => {
  const response = await sendQuiet<{ speakers?: Record<string, string> }>(sharepointMessage("getTranscriptSpeakers"));
  const speakers = response?.speakers || {};
  transcriptSpeakers = { ...speakers, ...getLocalTranscriptSpeakers() };
  let bridge = document.getElementById("tce-transcript-speakers");
  if (!bridge) {
    bridge = document.createElement("div");
    bridge.id = "tce-transcript-speakers";
    bridge.hidden = true;
    document.body.appendChild(bridge);
  }
  bridge.setAttribute("data-speakers", JSON.stringify(transcriptSpeakers));
};

let timers: number[] = [];
/** Start polling: API metadata → background, and speaker names → page world. */
export const startTranscriptPolling = (): void => {
  if (timers.length) return;
  // The page script updates the hidden div
  timers.push(window.setInterval(forwardAPIMetaToBackground, 2000));
  // Keep the page-world batch downloader supplied with names from other frames.
  timers.push(window.setInterval(() => void refreshTranscriptSpeakers(), 2000));
};
export const stopTranscriptPolling = (): void => {
  timers.forEach((id) => clearInterval(id));
  timers = [];
};

/** Title of the current recording, safe to use in a filename. */
export const getVideoTitle = (): string => {
  const heading = document.querySelector<HTMLElement>('h1[class*="videoTitleViewModeHeading"] label');
  const h2 = document.querySelector<HTMLElement>("h2");
  const videoTitle = heading?.innerText?.trim() || h2?.innerText?.trim() || document.title?.trim() || "";
  return getTceUI().sanitizeFilename(videoTitle, "transcript");
};

// === API-based transcript fetch (same approach as batch downloader) ===

const getAPIMetadata = (): TranscriptApiMetaMap => {
  const fromPage = pageGlobals().__transcriptAPIData;
  if (fromPage && Object.keys(fromPage).length > 0) return { ...fromPage };
  return readJsonAttribute<TranscriptApiMetaMap>("transcript-api-data", "data-transcript-api", {});
};

const getSharePointTokens = (): SharePointTokenMap => {
  const fromPage = pageGlobals().__sharePointTokens;
  if (fromPage && Object.keys(fromPage).length > 0) return { ...fromPage };
  return readJsonAttribute<SharePointTokenMap>("transcript-api-data", "data-sp-tokens", {});
};

const getTokenForUrl = (transcriptUrl: string | undefined): string | null => {
  // Check local tokens and cross-frame tokens
  const allTokens = { ...crossFrameTokens, ...getSharePointTokens() };
  if (!transcriptUrl || Object.keys(allTokens).length === 0) return null;
  try {
    const host = new URL(transcriptUrl).hostname;
    const tokenEntry = allTokens[host];
    if (tokenEntry && tokenEntry.token && Date.now() - tokenEntry.capturedAt < TOKEN_MAX_AGE_MS) {
      return tokenEntry.token;
    }
  } catch {
    // invalid URL
  }
  return null;
};

const transcriptResourceOf = (apiMeta: TranscriptApiMeta | null | undefined): TranscriptApiResource | undefined => {
  if (!apiMeta || !apiMeta.resources) return undefined;
  return (
    apiMeta.resources["TranscriptV2"] ||
    apiMeta.resources["transcriptV2"] ||
    Object.values(apiMeta.resources).find((r) => r.location && r.location.includes("transcript"))
  );
};

const convertVttToTxt = (vtt: string): string => getTranscriptUtils().convertVttToTxt(vtt);
const enrichVtt = (vtt: string): string => getTranscriptUtils().enrichVtt(vtt, transcriptSpeakers);
const field = (e: TranscriptEntry, ...keys: string[]): string => {
  for (const key of keys) {
    const value = e[key];
    if (value) return String(value);
  }
  return "";
};

const fetchTranscriptViaAPI = async (apiMeta: TranscriptApiMeta | undefined): Promise<TranscriptData | null> => {
  const transcriptResource = transcriptResourceOf(apiMeta);
  if (!transcriptResource || !transcriptResource.location) return null;

  const transcriptUrl = transcriptResource.location;
  const token = getTokenForUrl(transcriptUrl);
  if (!token) return null;
  const transcript = getTranscriptUtils();

  try {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 15000);

    const response = await fetch(transcriptUrl, {
      headers: { Authorization: token },
      signal: controller.signal
    });
    clearTimeout(timeout);

    if (!response.ok) return null;

    const contentType = response.headers.get("content-type") || "";
    const text = await response.text();
    if (!text || text.length < 10) return null;

    let vtt = "";
    let txt = "";

    if (text.startsWith("WEBVTT")) {
      vtt = enrichVtt(text);
      txt = convertVttToTxt(vtt);
    } else if (contentType.includes("json") || text.startsWith("{") || text.startsWith("[")) {
      try {
        const data: unknown = JSON.parse(text);
        const record = (data && typeof data === "object" ? data : {}) as { entries?: unknown; captions?: unknown };
        const rawEntries = Array.isArray(data) ? data : record.entries || record.captions || [];
        const entries = transcript.resolveSpeakers<TranscriptEntry>(rawEntries, transcript.rosterFrom(data));
        if (entries.length > 0) {
          const utils = pageGlobals().__teamsTranscriptUtils;
          if (utils) {
            vtt = utils.buildVttTranscript(entries);
            txt = utils.buildTxtTranscript(entries);
          } else {
            txt = entries
              .map((e) => {
                const ts = field(e, "startOffset", "offset") || "00:00:00";
                const speaker = transcript.entryName(e) || "Unknown";
                const content = field(e, "text", "content");
                return `[${ts}] ${speaker}: ${content}`;
              })
              .join("\n");
            vtt =
              "WEBVTT\n\n" +
              entries
                .map((e, i) => {
                  const ts = field(e, "startOffset", "offset") || "00:00:00";
                  const speaker = transcript.entryName(e) || "Unknown";
                  const content = field(e, "text", "content");
                  return `${i + 1}\n${ts}.000 --> ${ts}.000\n<v ${speaker}>${content}</v>`;
                })
                .join("\n\n");
          }
        }
      } catch {
        return null;
      }
    } else {
      txt = text;
      vtt = "WEBVTT\n\nNOTE Raw transcript from API\n\n1\n00:00:00.000 --> 99:59:59.000\n" + text;
    }

    if (!vtt && !txt) return null;
    return { vtt, txt, source: "api" };
  } catch (err) {
    console.error("[Teams Chat Extractor] API fetch failed:", err);
    return null;
  }
};

/** Captured transcript content from the cdnmedia/transcripts intercept. */
const getCapturedTranscriptContent = (): Record<string, CapturedTranscript> => {
  const fromPage = pageGlobals().__capturedTranscriptContent;
  if (fromPage && Object.keys(fromPage).length > 0) return { ...fromPage };
  return readJsonAttribute<Record<string, CapturedTranscript>>("captured-transcript-content", "data-transcripts", {});
};

const latestEntry = <T>(map: Record<string, T> | null | undefined): T | null => {
  const keys = Object.keys(map || {});
  return keys.length ? map![keys[keys.length - 1]] : null;
};

/** Priority: 1) API metadata fetch (local or cross-frame), 2) captured cdnmedia, 3) React state, 4) DOM. */
export const getTranscriptData = async (): Promise<TranscriptData | null> => {
  await refreshTranscriptSpeakers();
  const utils = pageGlobals().__teamsTranscriptUtils;
  const transcript = getTranscriptUtils();

  // 1a. API approach via local readcollabobject metadata
  const localMeta = latestEntry(getAPIMetadata());
  if (localMeta) {
    const apiResult = await fetchTranscriptViaAPI(localMeta);
    if (apiResult) {
      console.log("[Teams Chat Extractor] Using API-fetched transcript (complete, local)");
      return apiResult;
    }
  }

  // 1b. Cross-frame API metadata (from another frame in the same tab, via the background)
  const crossMeta = latestEntry(crossFrameAPIMeta);
  if (crossMeta) {
    const apiResult = await fetchTranscriptViaAPI(crossMeta);
    if (apiResult) {
      console.log("[Teams Chat Extractor] Using API-fetched transcript (complete, cross-frame)");
      return apiResult;
    }
  }

  // 1c. Ask the background for any cached metadata (fallback)
  try {
    const bgMeta = (await sendQuiet<TranscriptApiCacheEntry>(sharepointMessage("getTranscriptAPIMeta"))) || {};
    const latest = latestEntry(bgMeta.metadata);
    if (latest) {
      const apiResult = await fetchTranscriptViaAPI(latest);
      if (apiResult) {
        console.log("[Teams Chat Extractor] Using API-fetched transcript (complete, from background cache)");
        return apiResult;
      }
    }
  } catch {
    // ignore
  }

  // 2. Captured cdnmedia/transcripts response (intercepted at page load)
  const latest = latestEntry(getCapturedTranscriptContent());
  if (latest) {
    // Case A: raw VTT captured directly
    if (latest.rawVtt) {
      console.log(`[Teams Chat Extractor] Using captured cdnmedia VTT (${latest.entryCount} entries, complete)`);
      return {
        vtt: enrichVtt(latest.rawVtt),
        txt: convertVttToTxt(enrichVtt(latest.rawVtt)),
        source: "cdnmedia-vtt"
      };
    }

    // Case B: JSON entries captured
    if (latest.entries && latest.entries.length > 0 && utils) {
      const entries = transcript
        .resolveSpeakers<TranscriptEntry>(latest.entries)
        .map((e, i) => ({
          startOffset:
            field(e, "startOffset", "offset") ||
            (utils.parsePTDuration ? utils.parsePTDuration(e.timestamp) : "00:00:00"),
          endOffset: field(e, "endOffset", "startOffset") || "00:00:00",
          speakerDisplayName: transcript.entryName(e) || "Unknown",
          text: field(e, "text", "content"),
          id: field(e, "entryId") || `captured-${i + 1}`
        }))
        .filter((e) => e.text.trim());

      if (entries.length > 0) {
        console.log(`[Teams Chat Extractor] Using captured cdnmedia transcript (${entries.length} entries, complete)`);
        return {
          vtt: utils.buildVttTranscript(entries),
          txt: utils.buildTxtTranscript(entries),
          source: "cdnmedia"
        };
      }
    }
  }

  // 3. React state extraction - gets all entries from virtualized list
  if (utils && utils.extractFromReactState) {
    const reactEntries = utils.extractFromReactState();
    if (reactEntries && reactEntries.length > 0) {
      console.log(`[Teams Chat Extractor] Using React state transcript (${reactEntries.length} entries, complete)`);
      return {
        vtt: utils.buildVttTranscript(reactEntries),
        txt: utils.buildTxtTranscript(reactEntries),
        source: "react"
      };
    }
  }

  // 4. Fall back to the hidden div (populated by transcriptFetchOverride, which uses React state)
  const container = document.getElementById("teams-chat-exporter-transcript-data");
  if (!container) return null;
  const entryCount = container.getAttribute("data-count") || "?";
  const dataSource = container.getAttribute("data-source") || "unknown";
  console.log(`[Teams Chat Extractor] Using transcript from hidden div (${entryCount} entries, source: ${dataSource})`);
  return {
    vtt: container.getAttribute("data-vtt") || container.textContent || "",
    txt: container.getAttribute("data-txt") || container.textContent || "",
    source: dataSource
  };
};

// === TRANSCRIPT READINESS ===
// Mirrors what getTranscriptData() can actually use, so "Transcript ready"
// matches what extraction will do.

/** Same resource selection as fetchTranscriptViaAPI. */
const apiReadyFor = (apiMeta: TranscriptApiMeta | null): boolean => {
  const res = transcriptResourceOf(apiMeta);
  return !!(res && res.location && getTokenForUrl(res.location));
};

const hasDomTranscript = (): boolean => {
  const container = document.getElementById("teams-chat-exporter-transcript-data");
  if (container && (container.textContent || container.getAttribute("data-vtt"))) return true;
  const captured = latestEntry(getCapturedTranscriptContent());
  return !!(captured && captured.rawVtt);
};

export const getLocalTranscriptReadiness = (): TranscriptReadiness => {
  const api = apiReadyFor(latestEntry(getAPIMetadata())) || apiReadyFor(latestEntry(crossFrameAPIMeta));
  const dom = hasDomTranscript();
  return { ready: api || dom, api, dom, source: api ? "api" : dom ? "dom" : null };
};

export const getBackgroundTranscriptReadiness = async (): Promise<TranscriptReadiness> => {
  const none: TranscriptReadiness = { ready: false, api: false, dom: false, source: null };
  const resp = await sendQuiet<TranscriptApiCacheEntry>(sharepointMessage("getTranscriptAPIMeta"));
  if (!resp || !resp.metadata) return none;
  const api = apiReadyFor(latestEntry(resp.metadata));
  return api ? { ready: true, api: true, dom: false, source: "api" } : none;
};

/** API metadata exists on this page (used to detect a Teams recap page). */
export const hasLocalAPIMeta = (): boolean =>
  Object.keys(readJsonAttribute<TranscriptApiMetaMap>("transcript-api-data", "data-transcript-api", {})).length > 0;
