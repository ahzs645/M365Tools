/**
 * Batch Transcript Download
 * Two-phase approach for maximum speed:
 *
 * Phase 1 (Sequential — fast click-through):
 *   Click each meeting in the dropdown quickly (~2s each) just to trigger
 *   the readcollabobject API call. Collect all metadata without waiting
 *   for DOM to stabilize.
 *
 * Phase 2 (Parallel — API fetch):
 *   Fire all transcript API fetches in parallel (concurrency-limited).
 *   For meetings where API fails, fall back to slow DOM extraction.
 *
 * Runs in page context (injected script). Communicates with content script
 * via CustomEvent pattern.
 * Port of TeamsChatExport/batchTranscriptDownload.js.
 */
import type {
  BatchTranscriptCommand,
  BatchTranscriptResult,
  PageTranscriptEntry,
  SharePointTokenEntry,
  TranscriptAPIEntry,
  TranscriptAPIResource
} from "./types.ts";

type Json = Record<string, unknown>;

interface MeetingOption {
  id: string;
  text: string;
}

interface ExtractedTranscript {
  hasTranscript: boolean;
  vtt: string;
  txt: string;
  entryCount: number;
  source: string;
}

(() => {
  const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));
  const errMsg = (err: unknown): string => (err as Error | undefined)?.message as string;

  const DROPDOWN_SELECTOR = [
    '[data-testid="intelligent-recap-instance-select-dropdown"]',
    '[data-testid="intelligent-recap-call-select-dropdown"]'
  ].join(", ");
  const OPTION_SELECTOR = '[role="option"]';
  const NO_TRANSCRIPT_SELECTOR = '[data-testid="one-transcript-panel-transcript-status-page"]';
  const LOAD_MORE_TEXT = "Load more meetings";
  const LOAD_MORE_WAIT = 1500;
  const API_FETCH_TIMEOUT = 15000;
  const API_CONCURRENCY = 4;
  const METADATA_POLL_INTERVAL = 200;
  const STABILIZE_INTERVAL = 500;
  const STABILIZE_CHECKS = 2;
  const DOM_WAIT_TIMEOUT = 15000;

  let batchRunning = false;
  let batchCancelled = false;

  const dispatchProgress = (data: Json): void => {
    document.dispatchEvent(new CustomEvent("teamsBatchTranscriptProgress", { detail: data }));
  };

  // ========== DROPDOWN & NAVIGATION ==========

  const getDropdown = (): HTMLElement | undefined =>
    [...document.querySelectorAll<HTMLElement>(DROPDOWN_SELECTOR)].find((node) => node.getClientRects().length);
  const optionText = (node: Element): string => node.textContent!.trim();
  const optionId = (node: Element): string => node.getAttribute("data-testid") || "";
  const optionKey = (node: Element): string => optionId(node) || optionText(node);
  const isLoadMore = (node: Element): boolean => (node.getAttribute("aria-label") || optionText(node)).trim() === LOAD_MORE_TEXT;
  const getPickerList = (): Document | HTMLElement | null => {
    const dropdown = getDropdown();
    const controlledId = dropdown?.getAttribute("aria-controls");
    if (controlledId) return document.getElementById(controlledId);
    return (
      [...document.querySelectorAll<HTMLElement>('[role="listbox"]')].find((node) => node.getClientRects().length) || (dropdown ? document : null)
    );
  };
  const pickerOptions = (): HTMLElement[] =>
    [...(getPickerList()?.querySelectorAll<HTMLElement>(OPTION_SELECTOR) || [])].filter((node) => node.getClientRects().length);
  const getVisibleOptions = (): HTMLElement[] => pickerOptions().filter((node) => !isLoadMore(node));

  const getSeriesName = (): string => {
    const host = getDropdown()?.closest("#intelligent-recap-focus-container");
    const title = host?.previousElementSibling?.querySelector('[class*="title"], h2');
    return (
      title?.textContent?.trim() ||
      document.querySelector('[id^="chat-header-"] h2')?.textContent!.trim() ||
      document.title.split(" | ").at(-2)?.trim() ||
      "Meeting"
    );
  };

  const openDropdown = async (): Promise<void> => {
    const dropdown = getDropdown();
    if (!dropdown) throw new Error("Meeting occurrence picker not found. Open the recurring meeting recap first.");
    if (dropdown.getAttribute("aria-expanded") !== "true") dropdown.click();
    for (let i = 0; i < 20; i++) {
      if (pickerOptions().length) return;
      if (batchCancelled) break;
      await sleep(200);
    }
    if (!batchCancelled) throw new Error("Meeting options did not appear");
  };

  const closeDropdown = (): void => {
    const dropdown = getDropdown();
    if (dropdown && (dropdown.getAttribute("aria-expanded") === "true" || pickerOptions().length)) dropdown.click();
  };

  const loadMoreOptions = async (): Promise<boolean> => {
    const list = getPickerList();
    const more = [...(list?.querySelectorAll<HTMLElement>(`${OPTION_SELECTOR}, button`) || [])].find(
      (node) => node.getClientRects().length && isLoadMore(node)
    ) as (HTMLElement & { disabled?: boolean }) | undefined;
    if (!more || more.disabled || more.getAttribute("aria-disabled") === "true") return false;
    const before = getVisibleOptions().map(optionKey).join("\n");
    more.click();
    for (let i = 0; !batchCancelled && i < LOAD_MORE_WAIT / 150; i++) {
      await sleep(150);
      if (getVisibleOptions().map(optionKey).join("\n") !== before) return true;
    }
    throw new Error("Teams did not load the next page of meeting occurrences. Retry the series export.");
  };

  const getAllMeetingOptions = async (report = true): Promise<MeetingOption[]> => {
    await openDropdown();
    try {
      const meetings = new Map<string, MeetingOption>();
      do {
        const options = getVisibleOptions();
        const size = meetings.size;
        for (const option of options) {
          meetings.set(optionKey(option), { id: optionId(option), text: optionText(option) });
        }
        if (size && meetings.size === size) throw new Error("Teams repeated a page of meeting occurrences.");
        if (report) dispatchProgress({ phase: "enumerating", message: `Found ${meetings.size} meeting occurrences so far…` });
      } while (!batchCancelled && (await loadMoreOptions()));
      return [...meetings.values()];
    } finally {
      closeDropdown();
    }
  };

  const selectMeeting = async (meeting: MeetingOption): Promise<{ wasSelected: boolean } | null> => {
    await openDropdown();
    try {
      do {
        const matches = getVisibleOptions().filter((option) => (meeting.id ? optionId(option) === meeting.id : optionText(option) === meeting.text));
        if (matches.length > 1) return null;
        if (matches.length === 1) {
          const option = matches[0];
          const wasSelected = option.getAttribute("aria-selected") === "true";
          option.click();
          return { wasSelected };
        }
      } while (!batchCancelled && (await loadMoreOptions()));
      return null;
    } finally {
      if (getDropdown()?.getAttribute("aria-expanded") === "true") closeDropdown();
    }
  };

  const clickTranscriptTab = async (): Promise<void> => {
    const tabs = document.querySelectorAll<HTMLElement>('[role="tab"]');
    const transcriptTab = Array.from(tabs).find(
      (t) => t.getClientRects().length && (t.getAttribute("data-tid") === "Transcript" || t.textContent!.trim() === "Transcript")
    );
    if (transcriptTab) {
      transcriptTab.click();
      await sleep(500);
    }
  };

  const visibleTranscriptRows = (): Element[] =>
    [...document.querySelectorAll('[role="group"][aria-label]')].filter(
      (row) =>
        /\b(?:hours?|minutes?|seconds?)$/i.test(row.getAttribute("aria-label") as string) &&
        row.getClientRects().length &&
        row.querySelector('[role="listitem"]')?.textContent!.trim()
    );

  const transcriptSignature = (): string =>
    visibleTranscriptRows()
      .slice(0, 4)
      .map((row) => `${row.getAttribute("aria-label")}: ${row.textContent!.trim()}`)
      .join("\n");

  const selectMeetingAndWaitForDOM = async (meeting: MeetingOption): Promise<boolean> => {
    const previous = transcriptSignature();
    const selection = await selectMeeting(meeting);
    if (!selection) return false;
    await clickTranscriptTab();

    const deadline = Date.now() + DOM_WAIT_TIMEOUT;
    let signature = "";
    let stable = 0;
    while (!batchCancelled && Date.now() < deadline) {
      const empty = document.querySelector(NO_TRANSCRIPT_SELECTOR);
      if (empty?.getClientRects().length && !transcriptSignature()) {
        // A status from the prior occurrence can remain visible during the switch.
        if (selection.wasSelected || Date.now() > deadline - DOM_WAIT_TIMEOUT + 2500) return false;
      }
      const next = transcriptSignature();
      if (next && (selection.wasSelected || next !== previous)) {
        stable = next === signature ? stable + 1 : 1;
        if (stable >= STABILIZE_CHECKS) return true;
      } else {
        stable = 0;
      }
      signature = next;
      await sleep(STABILIZE_INTERVAL);
    }
    return false;
  };

  // ========== API METADATA & FETCH ==========

  const getAPIMetadata = (): Record<string, TranscriptAPIEntry> => {
    if (window.__transcriptAPIData && Object.keys(window.__transcriptAPIData).length > 0) {
      return { ...window.__transcriptAPIData };
    }
    const div = document.getElementById("transcript-api-data");
    if (!div) return {};
    try {
      return JSON.parse(div.getAttribute("data-transcript-api") || "{}");
    } catch {
      return {};
    }
  };

  const getSharePointTokens = (): Record<string, SharePointTokenEntry> => {
    if (window.__sharePointTokens && Object.keys(window.__sharePointTokens).length > 0) {
      return { ...window.__sharePointTokens };
    }
    const div = document.getElementById("transcript-api-data");
    if (!div) return {};
    try {
      return JSON.parse(div.getAttribute("data-sp-tokens") || "{}");
    } catch {
      return {};
    }
  };

  const getTranscriptResource = (meta: TranscriptAPIEntry | null | undefined): TranscriptAPIResource | undefined =>
    Object.entries(meta?.resources || {}).find(([kind, resource]) => /transcript/i.test(kind) && resource.location)?.[1];
  const isCallId = (value: string | undefined): boolean => /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(value || "");

  const getMeetingWindow = (text: string): { start: number; end: number } | null => {
    const match = text.match(/^(.*?\d{4})\s+(\d{1,2}:\d{2}\s*[AP]M)\s*[-–]\s*(\d{1,2}:\d{2}\s*[AP]M)$/i);
    if (!match) return null;
    const start = Date.parse(`${match[1]} ${match[2]}`);
    let end = Date.parse(`${match[1]} ${match[3]}`);
    if (!Number.isFinite(start) || !Number.isFinite(end)) return null;
    if (end < start) end += 24 * 60 * 60 * 1000;
    return { start, end };
  };

  const findOccurrenceMetadata = (meeting: MeetingOption, capturedAfter: number): TranscriptAPIEntry | null => {
    const timeWindow = getMeetingWindow(meeting.text);
    const entries = Object.values(getAPIMetadata()).filter(getTranscriptResource);
    const exact = entries.filter((meta) => meeting.id && getTranscriptResource(meta)!.callId?.toLowerCase() === meeting.id.toLowerCase());
    if (exact.length === 1) return exact[0];
    if (exact.length || !timeWindow) return null;

    const timed = entries.filter((meta) => {
      const transcript = getTranscriptResource(meta)!;
      // Modern picker IDs and call IDs identify actual calls. A conflicting
      // ID wins over a coincident timestamp, including back-to-back calls.
      if (isCallId(meeting.id) && isCallId(transcript.callId)) return false;
      const startTime = Date.parse(transcript.startTime as string);
      const end = Math.max(timeWindow.end, timeWindow.start + 60000);
      return Date.parse(meta.capturedAt) >= capturedAfter && startTime >= timeWindow.start && startTime < end;
    });
    return timed.length === 1 ? timed[0] : null;
  };

  const waitForOccurrenceMetadata = async (meeting: MeetingOption, capturedAfter: number, timeoutMs = 2800): Promise<TranscriptAPIEntry | null> => {
    const deadline = Date.now() + timeoutMs;
    while (!batchCancelled && Date.now() < deadline) {
      const meta = findOccurrenceMetadata(meeting, capturedAfter);
      if (meta) return meta;
      await sleep(METADATA_POLL_INTERVAL);
    }
    return null;
  };

  const getTokenForUrl = (transcriptUrl: string | undefined): string | null => {
    const tokens = getSharePointTokens();
    if (!transcriptUrl || Object.keys(tokens).length === 0) return null;
    try {
      const host = new URL(transcriptUrl).hostname;
      const tokenEntry = tokens[host];
      if (tokenEntry && tokenEntry.token) {
        if (Date.now() - tokenEntry.capturedAt < 30 * 60 * 1000) {
          return tokenEntry.token;
        }
      }
    } catch {
      // invalid URL
    }
    return null;
  };

  const convertVttToTxt = (vtt: string): string => window.__tceTranscript!.convertVttToTxt(vtt);
  const enrichVtt = (vtt: string): string => {
    let speakers: Record<string, unknown> = {};
    try {
      speakers = JSON.parse(document.getElementById("tce-transcript-speakers")?.getAttribute("data-speakers") || "{}");
    } catch {
      /* ignore */
    }
    const local = document.getElementById("teams-chat-exporter-transcript-data");
    return window.__tceTranscript!.enrichVtt(vtt, {
      ...speakers,
      ...window.__tceTranscript!.speakerMap(local?.getAttribute("data-vtt") || "")
    });
  };

  /**
   * Fetch transcript content directly via SharePoint API.
   */
  const fetchTranscriptViaAPI = async (apiMeta: TranscriptAPIEntry | null): Promise<ExtractedTranscript | null> => {
    if (!apiMeta || !apiMeta.resources) return null;

    const transcriptResource = getTranscriptResource(apiMeta);

    if (!transcriptResource || !transcriptResource.location) return null;

    const transcriptUrl = transcriptResource.location;
    const token = getTokenForUrl(transcriptUrl);
    if (!token) return null;

    try {
      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), API_FETCH_TIMEOUT);

      const response = await fetch(transcriptUrl, {
        headers: { Authorization: token },
        signal: controller.signal
      });
      clearTimeout(timeout);

      if (!response.ok) return null;

      const contentType = response.headers.get("content-type") || "";
      const text = await response.text();
      if (!text || text.length < 10 || /html/i.test(contentType) || /^\s*</.test(text)) return null;

      let vtt = "";
      let txt = "";
      let entryCount = 0;

      if (text.startsWith("WEBVTT")) {
        vtt = enrichVtt(text);
        txt = convertVttToTxt(vtt);
        entryCount = (text.match(/-->/g) || []).length;
      } else if (contentType.includes("json") || text.startsWith("{") || text.startsWith("[")) {
        try {
          const data = JSON.parse(text) as Json | unknown[];
          const rawEntries = Array.isArray(data) ? data : data.entries || data.captions || [];
          const t = window.__tceTranscript!;
          const entries = t.resolveSpeakers<Json>(rawEntries, t.rosterFrom(data));
          if (entries.length > 0) {
            const utils = window.__teamsTranscriptUtils;
            if (utils) {
              vtt = utils.buildVttTranscript(entries);
              txt = utils.buildTxtTranscript(entries);
            } else {
              txt = entries
                .map((e) => {
                  const ts = e.startOffset || e.offset || "00:00:00";
                  const speaker = t.entryName(e) || "Unknown";
                  const content = e.text || e.content || "";
                  return `[${ts}] ${speaker}: ${content}`;
                })
                .join("\n");
              vtt =
                "WEBVTT\n\n" +
                entries
                  .map((e, i) => {
                    const ts = e.startOffset || e.offset || "00:00:00";
                    const speaker = t.entryName(e) || "Unknown";
                    const content = e.text || e.content || "";
                    return `${i + 1}\n${ts}.000 --> ${ts}.000\n<v ${speaker}>${content}</v>`;
                  })
                  .join("\n\n");
            }
            entryCount = entries.length;
          }
        } catch {
          return null;
        }
      } else {
        txt = text;
        vtt = "WEBVTT\n\nNOTE Raw transcript from API\n\n1\n00:00:00.000 --> 99:59:59.000\n" + text;
        entryCount = text.split("\n").filter((l) => l.trim()).length;
      }

      if (entryCount === 0 && txt.length < 10) return null;

      return { hasTranscript: true, vtt, txt, entryCount, source: "api" };
    } catch {
      return null;
    }
  };

  // ========== DOM EXTRACTION (fallback) ==========

  const extractCurrentTranscript = (): ExtractedTranscript => {
    const utils = window.__teamsTranscriptUtils;
    if (utils) {
      const entries = utils.extractFromDOM();
      if (!entries || entries.length === 0) {
        return { hasTranscript: false, vtt: "", txt: "", entryCount: 0, source: "dom" };
      }
      return {
        hasTranscript: true,
        vtt: utils.buildVttTranscript(entries),
        txt: utils.buildTxtTranscript(entries),
        entryCount: entries.length,
        source: "dom"
      };
    }

    const entries: PageTranscriptEntry[] = [];
    const groups = visibleTranscriptRows();
    groups.forEach((group, index) => {
      const listitem = group.querySelector('[role="listitem"]');
      if (listitem && listitem.textContent!.trim()) {
        const groupLabel = group.getAttribute("aria-label") || "";
        const match = groupLabel.match(
          /^(.*?)\s*(\d+\s+hours?\s+\d+\s+minutes?\s+\d+\s+seconds?|\d+\s+minutes?\s+\d+\s+seconds?|\d+\s+seconds?)$/i
        );
        let speaker = "Unknown";
        let timestamp = "00:00:00";
        if (match) {
          speaker = match[1].trim() || "Unknown";
          let h = 0,
            m = 0,
            s = 0;
          const hm = groupLabel.match(/(\d+)\s*hours?/i);
          const mm = groupLabel.match(/(\d+)\s*minutes?/i);
          const sm = groupLabel.match(/(\d+)\s*seconds?/i);
          if (hm) h = parseInt(hm[1], 10);
          if (mm) m = parseInt(mm[1], 10);
          if (sm) s = parseInt(sm[1], 10);
          timestamp = `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
        }
        entries.push({
          startOffset: timestamp,
          endOffset: timestamp,
          speakerDisplayName: speaker,
          text: listitem.textContent!.trim(),
          id: `dom-${index + 1}`
        });
      }
    });

    if (entries.length === 0) {
      return { hasTranscript: false, vtt: "", txt: "", entryCount: 0, source: "dom" };
    }
    const txtLines = entries.map((e) => `[${e.startOffset}] ${e.speakerDisplayName}: ${e.text}`);
    const vttCues = entries.map((entry) => {
      const parts = entry.startOffset.split(":").map(Number);
      const startSec = (parts[0] || 0) * 3600 + (parts[1] || 0) * 60 + (parts[2] || 0);
      const endSec = startSec + 5;
      const fmt = (sec: number) => {
        const hh = String(Math.floor(sec / 3600)).padStart(2, "0");
        const mm = String(Math.floor((sec % 3600) / 60)).padStart(2, "0");
        const ss = String(sec % 60).padStart(2, "0");
        return `${hh}:${mm}:${ss}.000`;
      };
      return `${entry.id}\n${fmt(startSec)} --> ${fmt(endSec)}\n<v ${entry.speakerDisplayName}>${entry.text}</v>`;
    });
    return {
      hasTranscript: true,
      vtt: ["WEBVTT", ...vttCues].join("\n\n"),
      txt: txtLines.join("\n"),
      entryCount: entries.length,
      source: "dom"
    };
  };

  // ========== CONCURRENCY HELPER ==========

  /**
   * Run async tasks with a concurrency limit.
   * tasks: array of () => Promise
   */
  const runWithConcurrency = async <T>(tasks: Array<() => Promise<T>>, limit: number): Promise<T[]> => {
    const results = new Array<T>(tasks.length);
    let nextIndex = 0;

    const runNext = async () => {
      while (nextIndex < tasks.length) {
        if (batchCancelled) return;
        const i = nextIndex++;
        results[i] = await tasks[i]();
      }
    };

    const workers: Promise<void>[] = [];
    for (let w = 0; w < Math.min(limit, tasks.length); w++) {
      workers.push(runNext());
    }
    await Promise.all(workers);
    return results;
  };

  // ========== MAIN ORCHESTRATOR ==========

  interface MeetingResult extends ExtractedTranscript {
    meetingDate: string;
    index: number;
    apiMetadata: TranscriptAPIEntry | null;
  }

  const downloadAllTranscripts = async (): Promise<Json> => {
    if (batchRunning) {
      return { error: "Batch download already in progress" };
    }

    batchRunning = true;
    batchCancelled = false;

    try {
      const seriesName = getSeriesName();
      dispatchProgress({ phase: "enumerating", message: "Loading meeting list..." });

      const meetings = await getAllMeetingOptions();
      if (batchCancelled) return { cancelled: true };
      if (meetings.length === 0) {
        return { error: "No meetings found in dropdown" };
      }

      dispatchProgress({
        phase: "started",
        total: meetings.length,
        current: 0,
        message: `Found ${meetings.length} meetings. Phase 1: collecting metadata...`,
        seriesName
      });

      // ===== PHASE 1: Fast click-through to collect API metadata =====
      // Click each meeting quickly to trigger readcollabobject calls.
      // Associate a response with the selected call ID or its time window.

      const meetingMetadata: Array<TranscriptAPIEntry | null> = new Array(meetings.length).fill(null);

      for (let i = 0; i < meetings.length; i++) {
        if (batchCancelled) break;

        const meeting = meetings[i];
        dispatchProgress({
          phase: "collecting",
          total: meetings.length,
          current: i + 1,
          currentMeeting: meeting.text,
          message: `Collecting metadata ${i + 1}/${meetings.length}: ${meeting.text}`
        });

        const beforeClick = Date.now();

        try {
          const selection = await selectMeeting(meeting);
          if (selection) meetingMetadata[i] = await waitForOccurrenceMetadata(meeting, beforeClick);
        } catch (err) {
          console.warn(`[Batch] Failed to click meeting ${i}:`, errMsg(err));
        }
      }

      if (batchCancelled) {
        dispatchProgress({ phase: "cancelled", message: "Batch cancelled by user" });
        return { cancelled: true };
      }

      const metaCollected = meetingMetadata.filter(Boolean).length;
      dispatchProgress({
        phase: "fetching",
        total: meetings.length,
        current: 0,
        message: `Phase 2: fetching ${metaCollected} transcripts via API (${API_CONCURRENCY} parallel)...`
      });

      // ===== PHASE 2: Parallel API fetches =====
      const results: Array<MeetingResult | null> = new Array(meetings.length).fill(null);
      let apiSuccessCount = 0;
      let fetchedSoFar = 0;

      // Build tasks for meetings that have metadata
      const apiTasks = meetings.map((meeting, i) => async (): Promise<void> => {
        if (batchCancelled) return;

        const meta = meetingMetadata[i];
        if (!meta) return; // no metadata — will try DOM later

        const transcript = await fetchTranscriptViaAPI(meta);
        fetchedSoFar++;

        if (transcript && transcript.hasTranscript) {
          apiSuccessCount++;
          results[i] = {
            meetingDate: meeting.text,
            index: i,
            ...transcript,
            apiMetadata: meta
          };
          dispatchProgress({
            phase: "extracted",
            total: meetings.length,
            current: fetchedSoFar,
            currentMeeting: meeting.text,
            entryCount: transcript.entryCount,
            source: "api",
            message: `[API] ${transcript.entryCount} entries from ${meeting.text}`
          });
        } else {
          // API failed — mark for DOM fallback
          dispatchProgress({
            phase: "api_failed",
            total: meetings.length,
            current: fetchedSoFar,
            currentMeeting: meeting.text,
            message: `API failed for ${meeting.text}, will try DOM`
          });
        }
      });

      await runWithConcurrency(apiTasks, API_CONCURRENCY);

      if (batchCancelled) {
        dispatchProgress({ phase: "cancelled", message: "Batch cancelled by user" });
        return { cancelled: true };
      }

      // ===== PHASE 3: DOM fallback for meetings that API missed =====
      const needDom = meetings.map((m, i) => ({ meeting: m, i })).filter(({ i }) => !results[i] && !batchCancelled);

      let domFallbackCount = 0;

      if (needDom.length > 0) {
        dispatchProgress({
          phase: "dom_fallback",
          total: meetings.length,
          current: 0,
          message: `Phase 3: DOM fallback for ${needDom.length} meetings...`
        });

        await clickTranscriptTab();

        for (const { meeting, i } of needDom) {
          if (batchCancelled) break;

          dispatchProgress({
            phase: "dom_processing",
            total: meetings.length,
            current: i + 1,
            currentMeeting: meeting.text,
            message: `[DOM] Processing ${meeting.text}...`
          });

          try {
            const hasDOM = await selectMeetingAndWaitForDOM(meeting);
            if (hasDOM) {
              await sleep(500);
              const transcript = extractCurrentTranscript();
              if (transcript.hasTranscript) {
                domFallbackCount++;
                results[i] = {
                  meetingDate: meeting.text,
                  index: i,
                  ...transcript,
                  apiMetadata: meetingMetadata[i] || null
                };
                dispatchProgress({
                  phase: "extracted",
                  total: meetings.length,
                  current: i + 1,
                  currentMeeting: meeting.text,
                  entryCount: transcript.entryCount,
                  source: "dom",
                  message: `[DOM] ${transcript.entryCount} entries from ${meeting.text}`
                });
                continue;
              }
            }
          } catch (err) {
            console.warn(`[Batch] DOM fallback error for meeting ${i}:`, errMsg(err));
          }

          // No transcript available
          results[i] = {
            meetingDate: meeting.text,
            index: i,
            hasTranscript: false,
            vtt: "",
            txt: "",
            entryCount: 0,
            source: "none",
            apiMetadata: meetingMetadata[i] || null
          };
          dispatchProgress({
            phase: "skipped",
            total: meetings.length,
            current: i + 1,
            currentMeeting: meeting.text,
            message: `No transcript retrieved for ${meeting.text}`
          });
        }
      }

      // Fill in any remaining nulls (cancelled meetings, etc.)
      for (let i = 0; i < results.length; i++) {
        if (!results[i]) {
          results[i] = {
            meetingDate: meetings[i].text,
            index: i,
            hasTranscript: false,
            vtt: "",
            txt: "",
            entryCount: 0,
            source: "none",
            apiMetadata: meetingMetadata[i] || null
          };
        }
      }

      const finalResults = results as MeetingResult[];
      const withTranscript = finalResults.filter((r) => r.hasTranscript);
      const totalEntries = withTranscript.reduce((sum, r) => sum + r.entryCount, 0);

      dispatchProgress({
        phase: "complete",
        total: meetings.length,
        transcriptsFound: withTranscript.length,
        totalEntries,
        apiSuccessCount,
        domFallbackCount,
        message: `Done! ${withTranscript.length}/${meetings.length} had transcripts (${totalEntries} entries) — ${apiSuccessCount} API, ${domFallbackCount} DOM`
      });

      return {
        success: true,
        seriesName,
        results: finalResults,
        summary: {
          total: meetings.length,
          withTranscript: withTranscript.length,
          totalEntries,
          apiSuccessCount,
          domFallbackCount
        }
      };
    } catch (err) {
      console.error("[Batch Transcript] Fatal error:", err);
      return { error: errMsg(err) };
    } finally {
      batchRunning = false;
    }
  };

  const inspectOccurrences = async (): Promise<Json> => {
    if (batchRunning) return { error: "A transcript operation is already running in Teams." };
    batchRunning = true;
    batchCancelled = false;
    try {
      const occurrences = (await getAllMeetingOptions(false)).map(({ text }) => text);
      return batchCancelled ? { error: "Occurrence check cancelled." } : { occurrences };
    } catch (error) {
      return { error: errMsg(error) };
    } finally {
      batchRunning = false;
    }
  };

  const cancelBatch = (): void => {
    batchCancelled = true;
  };

  // === Command listener ===
  document.addEventListener("teamsBatchTranscriptCommand", async (e) => {
    const { command } = ((e as CustomEvent).detail || {}) as { command?: BatchTranscriptCommand | string };
    let result: BatchTranscriptResult;

    switch (command) {
      case "start":
        result = await downloadAllTranscripts();
        break;
      case "inventory":
        result = await inspectOccurrences();
        break;
      case "cancel":
        cancelBatch();
        result = { cancelled: true };
        break;
      case "status":
        result = { running: batchRunning };
        break;
      case "ping":
        result = { available: true };
        break;
      default:
        result = { error: `Unknown command: ${command}` };
    }

    document.dispatchEvent(
      new CustomEvent("teamsBatchTranscriptResponse", {
        detail: { command, result }
      })
    );
  });

  console.log("[Teams Chat Exporter] Batch transcript download initialized (fast parallel mode)");
})();
