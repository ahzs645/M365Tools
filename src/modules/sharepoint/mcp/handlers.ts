import { catalog, readForMcp, matchingFolders, folderFiles } from "../listReader.ts";
import { savedPresets, siteOfPage } from "../extraction.ts";
/**
 * SharePoint & Stream MCP tools, extension side (read-only). Tool names and
 * inputs match ./tools.ts. Transcripts come from the same content-script
 * action the side panel uses, so speaker names are the ones the extension
 * produces for Copy / Download.
 */
import { openServicePage } from "../../../background/servicePages.ts";
import type { McpToolHandler } from "../../../background/types.ts";
import {
  RESULT_BUDGET_BYTES,
  askTab,
  jsonBytes,
  matchingTabs,
  optionalInt,
  optionalTabId,
  resolveTab,
  sliceWithinBudget,
  tabSummary,
  takeWithinBudget
} from "../../teams/mcp/shared.ts";
import { getTranscriptUtils } from "../../teams/lib/transcriptUtils.ts";
import {
  classifyUrl,
  sharepointMessage,
  type ExtractTranscriptReply,
  type RecordingInfoReply,
  type TranscriptStatusReply
} from "../../teams/protocol.ts";
import { TOKEN_FRESH_MS, capturedTokens } from "../tokens.ts";
import { searchContent } from "./search.ts";

/** Teams (recaps, Stream-in-Teams), SharePoint and Stream pages. */
const isRecordingUrl = (url: string | undefined) => classifyUrl(url).site !== "other";
const RECORDING_TAB = "Teams, SharePoint or Stream";
const TRANSCRIPT_TIMEOUT_MS = 29_000;

// ---------------------------------------------------------------------------
// VTT → cues (JSON format)
// ---------------------------------------------------------------------------

export interface TranscriptCue {
  id?: string;
  start: string;
  end: string;
  speaker: string | null;
  text: string;
}

const decode = (s: string) =>
  s.replace(/&(amp|lt|gt|nbsp);/g, (_, key: string) => ({ amp: "&", lt: "<", gt: ">", nbsp: " " })[key] ?? "");

/** Same cue rules as the extension's transcript helpers (transcriptUtils). */
export function parseVttCues(vtt: string): TranscriptCue[] {
  const cues: TranscriptCue[] = [];
  for (const block of String(vtt || "").replace(/^﻿/, "").split(/\r?\n\s*\r?\n/)) {
    const lines = block.split(/\r?\n/);
    if (/^(WEBVTT|NOTE|STYLE|REGION)(?:\s|$)/.test(lines[0])) continue;
    const timingIndex = lines[0]?.includes("-->") ? 0 : 1;
    const timing = lines[timingIndex] || "";
    if (!/^\d{2,}:\d{2}(?::\d{2})?\.\d{3}\s+-->/.test(timing)) continue;
    const [start, rest = ""] = timing.split("-->");
    const payload = lines.slice(timingIndex + 1).join("\n");
    const voice = payload.match(/<v(?:\.[^\s>]+)*\s+([^>]+)>/);
    const text = decode(payload.replace(/<[^>]*>/g, "")).trim();
    if (!text) continue;
    cues.push({
      ...(timingIndex ? { id: lines[0] } : {}),
      start: start.trim(),
      end: rest.trim().split(/\s+/)[0] ?? "",
      speaker: voice ? decode(voice[1]) : null,
      text
    });
  }
  return cues;
}

// ---------------------------------------------------------------------------
// Handlers
// ---------------------------------------------------------------------------

async function transcriptStatus(tab: chrome.tabs.Tab): Promise<TranscriptStatusReply> {
  return askTab<TranscriptStatusReply>(tab, sharepointMessage("getTranscriptStatus"), 4000, "the transcript status request");
}

async function listTabs() {
  const candidates = await matchingTabs(isRecordingUrl);
  const probed = await Promise.all(
    candidates.map(async (tab) => {
      const [status, recording] = await Promise.all([
        transcriptStatus(tab).catch(() => null),
        askTab<RecordingInfoReply>(tab, sharepointMessage("getRecordingInfo"), 3000, "the recording request").catch(
          () => null
        )
      ]);
      return { tab, status, recording };
    })
  );
  const tabs = probed
    .filter(({ status, recording }) => status?.available || status?.hasVideo || status?.isVideoPage || recording?.hasVideo)
    .map(({ tab, status, recording }) => ({
      ...tabSummary(tab),
      site: classifyUrl(tab.url).site,
      transcriptAvailable: !!status?.available,
      transcriptSource: status?.source ?? null,
      hasVideo: !!(status?.hasVideo || recording?.hasVideo),
      isVideoPage: !!(status?.isVideoPage || recording?.isVideoPage),
      downloadMethods: recording?.modules.filter((m) => m.available).map((m) => m.name) ?? []
    }));
  return {
    checkedTabs: candidates.length,
    unreachableTabs: probed.filter(({ status, recording }) => !status && !recording).length,
    tabs
  };
}

async function getTranscript(input: Record<string, unknown>) {
  const format = input.format;
  if (format !== "vtt" && format !== "txt" && format !== "json") throw new Error("format must be vtt, txt or json.");
  const offset = optionalInt(input, "offset", { min: 0, max: Number.MAX_SAFE_INTEGER, fallback: 0 })!;
  const tab = await resolveTab(optionalTabId(input), isRecordingUrl, RECORDING_TAB);
  const reply = await askTab<ExtractTranscriptReply>(
    tab,
    sharepointMessage("extractTranscript"),
    TRANSCRIPT_TIMEOUT_MS,
    "the transcript request"
  );
  if (!reply.success) throw new Error(reply.error || "The transcript is not available.");

  const utils = getTranscriptUtils();
  const base = {
    tab: tabSummary(tab),
    title: reply.title,
    source: reply.source,
    format,
    speakers: utils.speakerNames(reply.vtt),
    speakerCoverage: utils.speakerCoverage(reply.vtt)
  };
  const budget = RESULT_BUDGET_BYTES - jsonBytes(base) - 1024;

  if (format === "json") {
    const cues = parseVttCues(reply.vtt);
    const page = takeWithinBudget(cues.slice(offset), budget);
    const end = offset + page.items.length;
    return {
      ...base,
      totalCues: cues.length,
      offset,
      returned: page.items.length,
      nextOffset: end < cues.length ? end : null,
      truncated: page.truncated,
      cues: page.items
    };
  }

  const text = format === "txt" ? reply.txt : reply.vtt;
  const chunk = sliceWithinBudget(text, Math.min(offset, text.length), budget);
  const end = Math.min(offset, text.length) + chunk.length;
  return {
    ...base,
    totalChars: text.length,
    offset,
    returnedChars: chunk.length,
    nextOffset: end < text.length ? end : null,
    truncated: end < text.length || offset > 0,
    text: chunk
  };
}

export const sharepointMcpHandlers: Record<string, McpToolHandler> = {
  async sharepoint_list_site_tabs() {
    const tabs = await chrome.tabs.query({ url: "https://*.sharepoint.com/*" });
    return { tabs: tabs.flatMap(t => {
      const siteUrl = !t.pendingUrl && siteOfPage(t.url);
      return siteUrl ? [{ tabId: t.id, siteUrl, title: t.title, active: t.active }] : [];
    }) };
  },
  sharepoint_open_site: input => openServicePage("sharepoint-site", input),
  sharepoint_search: searchContent,
  sharepoint_browse_lists: catalog,
  sharepoint_list_presets: async () => ({ presets: await savedPresets() }),
  sharepoint_preview_folders: matchingFolders,
  sharepoint_list_folder_files: folderFiles,
  sharepoint_read_list: readForMcp,
  sharepoint_open_recording: input => openServicePage("sharepoint", input),
  sharepoint_list_tabs: listTabs,

  async sharepoint_get_transcript_status(input) {
    const tab = await resolveTab(optionalTabId(input), isRecordingUrl, RECORDING_TAB);
    return { tab: tabSummary(tab), ...(await transcriptStatus(tab)) };
  },

  sharepoint_get_transcript: getTranscript,

  async sharepoint_get_recording_info(input) {
    const tab = await resolveTab(optionalTabId(input), isRecordingUrl, RECORDING_TAB);
    const info = await askTab<RecordingInfoReply>(tab, sharepointMessage("getRecordingInfo"), 4000, "the recording request");
    const { url: frameUrl, ...rest } = info;
    return { tab: tabSummary(tab), ...rest, frameUrl };
  },

  async sharepoint_list_token_hosts() {
    const tokens = await capturedTokens();
    const now = Date.now();
    // Hosts and capture times only: token values are never returned.
    const hosts = Object.entries(tokens)
      .filter(([, entry]) => entry && typeof entry.capturedAt === "number")
      .map(([host, entry]) => ({
        host,
        capturedAt: new Date(entry.capturedAt).toISOString(),
        ageMinutes: Math.max(0, Math.round((now - entry.capturedAt) / 60000)),
        fresh: now - entry.capturedAt < TOKEN_FRESH_MS
      }))
      .sort((a, b) => b.capturedAt.localeCompare(a.capturedAt));
    return { hosts };
  }
};
