/**
 * Teams Chat Exporter content script (`teams/content/main.js`).
 *
 * One bundle for two modules, registered by both on the hosts they need:
 *   - `teams`: chat export (Teams hosts);
 *   - `sharepoint`: transcripts, recordings and series batch export (Teams
 *     recaps, SharePoint and Stream).
 * Features of a module that is off are not started, its page-world helpers
 * are not injected and its messages are ignored. Settings changes are
 * followed while the page is open (already injected page scripts stay).
 *
 * Runs in every frame at document_start. Page-world helpers are injected
 * with <script src>; data comes back through hidden DOM elements and
 * CustomEvents whose formats are unchanged from the original extension.
 */
import { isModuleMessage, type ModuleMessage } from "../../../core/messages.ts";
import type {
  ExportActiveChatReply,
  ExtractTranscriptReply,
  TranscriptStatusReply
} from "../protocol.ts";
import { BATCH_PANEL_ID, sendBatchCommand, setupBatchTranscriptPanel } from "./batch.ts";
import { getCurrentChatName, getCurrentChatTitle, isChatExtractionRunning, runChatExtraction } from "./chat.ts";
import { isVideoPage } from "./dom.ts";
import { FRAME_RELEVANCE, IS_TOP_FRAME, hasPlayerVideo, listenForClaims, runInOneFrame } from "./frames.ts";
import { injectPageScripts } from "./inject.ts";
import { onFlagsChanged, readFlags, type ContentFlags } from "./settings.ts";
import { startToolbarIntegration, stopToolbarIntegration } from "./toolbar.ts";
import {
  forwardTokenToPage,
  getBackgroundTranscriptReadiness,
  getLocalTranscriptReadiness,
  getLocalTranscriptSpeakers,
  getTranscriptData,
  getVideoTitle,
  loadCapturedTokens,
  setCrossFrameMeta,
  startTranscriptPolling,
  stopTranscriptPolling,
  type TranscriptReadiness
} from "./transcript.ts";
import { getRecordingInfo, getVideoModules, installVideoListeners, writeDownloadCommand, writeStopCommand } from "./video.ts";

type SendResponse = (response?: unknown) => void;
type Request = ModuleMessage & Record<string, unknown>;

const errorMessage = (error: unknown): string => (error instanceof Error ? error.message : String(error));

// ---------------------------------------------------------------------------
// Teams (chat) messages
// ---------------------------------------------------------------------------

const visible = (selectors: string): boolean =>
  [...document.querySelectorAll<HTMLElement>(selectors)].some(node => node.getClientRects().length > 0 && !node.closest('[aria-hidden="true"], [hidden]'));

const recapContext = () => ({
  series: visible('[data-testid="intelligent-recap-instance-select-dropdown"], [data-testid="intelligent-recap-call-select-dropdown"]'),
  recap: visible('#intelligent-recap-focus-container, [id="com.microsoft.chattabs.recap"][aria-selected="true"], [aria-label="Audio recap"]')
});

function handleTeams(request: Request, sendResponse: SendResponse): boolean {
  // My meetings actions are answered by teams/content/meetings.js.
  if (request.action.startsWith("meetings:")) return false;
  switch (request.action) {
    case "chatHistoryRequestObserved":
      console.info("[Teams native chat history]", JSON.stringify(request.summary));
      return false;

    case "getState":
      // Sub-frames (e.g. a Stream player iframe) only answer if they host a
      // chat, so their <h2> video title can't win the race against the top frame.
      if (!IS_TOP_FRAME && !FRAME_RELEVANCE.extractActiveChat()) return false;
      sendResponse({
        currentChat: getCurrentChatName(),
        chatOpen: visible('[id^="chat-header-"], [data-tid="chat-header-title"], [data-tid="thread-header-title"], [data-tid="message-pane-list-viewport"], [data-tid="chat-pane-message"], #message-list'),
        calendar: /(?:^|[\/#])calendar(?:[/?#]|$)/i.test(location.href) ||
          visible('iframe[title="Calendar"], [aria-label="Calendar"][aria-pressed="true"]')
      });
      return true;

    case "extractActiveChat":
      // Progress is shown in-page (toast) and broadcast to the extension as
      // { module: 'teams', action: 'extractionProgress', status, count, message }.
      return runInOneFrame("extractActiveChat", () => {
        void runChatExtraction();
        sendResponse({ status: "extracting" });
      });

    case "exportActiveChat":
      // MCP: same extraction, but the result is returned instead of opening the viewer.
      return runInOneFrame("extractActiveChat", async () => {
        const reply = (value: ExportActiveChatReply) => sendResponse(value);
        if (isChatExtractionRunning()) {
          reply({ ok: false, error: "A chat extraction is already running in this tab." });
          return;
        }
        try {
          const data = await runChatExtraction({ openViewer: false });
          if (data === undefined) reply({ ok: false, error: "A chat extraction is already running in this tab." });
          else reply({ ok: true, data });
        } catch (error) {
          reply({ ok: false, error: errorMessage(error) });
        }
      });

    case "getCurrentChat":
      sendResponse({ chatTitle: getCurrentChatTitle() });
      return true;

    default:
      sendResponse({ status: "unknown action" });
      return true;
  }
}

// ---------------------------------------------------------------------------
// SharePoint (transcripts and recordings) messages
// ---------------------------------------------------------------------------

function handleSharePoint(request: Request, sendResponse: SendResponse): boolean {
  switch (request.action) {
    case "getLocalTranscriptSpeakers": {
      const speakers = getLocalTranscriptSpeakers();
      // Only a frame with names responds; the top frame must not win with {}.
      if (!Object.keys(speakers).length) return false;
      sendResponse({ speakers });
      return false;
    }
    case "transcriptAPIMetaUpdated":
      // API metadata from another frame (via the background)
      setCrossFrameMeta(request.metadata, request.tokens);
      sendResponse({ received: true });
      return true;
    case "sharePointTokenCaptured":
      // Forward from the background to the page context
      forwardTokenToPage(String(request.host), String(request.token), Number(request.capturedAt));
      sendResponse({ received: true });
      return true;

    case "getRecapContext":
      sendResponse(recapContext());
      return false;
    case "getRecapOccurrences":
      return runInOneFrame("startBatchTranscript", async () => {
        const result = await sendBatchCommand("inventory");
        sendResponse(result || { error: "Teams did not return the occurrence list." });
      });

    case "startBatchTranscript":
      return runInOneFrame("startBatchTranscript", () => {
        if (request.libraryScanId && document.getElementById(BATCH_PANEL_ID)) {
          sendResponse({ error: "Close the open batch panel in Teams before starting another export." });
          return;
        }
        setupBatchTranscriptPanel(request.libraryScanId);
        sendResponse({ status: "panel_opened" });
      });

    case "downloadVideo":
      // Write command to a hidden div, coordinator (page world) picks it up
      return runInOneFrame("downloadVideo", () => {
        const data = request.data as { method?: unknown } | undefined;
        writeDownloadCommand(typeof data?.method === "string" ? data.method : "");
        sendResponse({ status: "download_started" });
      });

    case "getVideoModules":
      // Check available modules by reading hidden divs from the page world
      sendResponse({ modules: getVideoModules() });
      return true;

    case "getRecordingInfo": {
      // MCP: the frame with the player answers first, then any frame with a
      // <video>, then the top frame, so the most useful answer arrives first.
      const player = hasPlayerVideo();
      const anyVideo = !!document.querySelector("video");
      if (!player && !anyVideo && !IS_TOP_FRAME) return false;
      const delay = player ? 0 : anyVideo ? 150 : 500;
      setTimeout(() => sendResponse(getRecordingInfo()), delay);
      return true;
    }

    case "stopVideoDownload":
      writeStopCommand();
      sendResponse({ stopped: true });
      return true;

    case "cancelBatchTranscript":
      void sendBatchCommand("cancel");
      sendResponse({ status: "cancelled" });
      return true;

    case "getBatchTranscriptStatus":
      void sendBatchCommand("status").then((result) => sendResponse(result || { running: false }));
      return true;

    case "getTranscriptStatus": {
      // `available` means "extractTranscript would succeed": true if the API
      // path is usable (metadata + fresh token, local or cross-frame) or
      // DOM/captured transcript data exists. Frames with data answer at once;
      // frames with a player answer after a short delay; the top frame answers
      // last, so the most useful frame's answer arrives first.
      const hasVideo = !!document.querySelector("video");
      const onVideoPage = isVideoPage();
      const { series, recap } = recapContext();
      const build = (r: TranscriptReadiness): TranscriptStatusReply => ({
        available: r.ready,
        series,
        recap,
        hasVideo,
        isVideoPage: onVideoPage,
        source: r.source,
        apiAvailable: r.api,
        domAvailable: r.dom
      });
      const local = getLocalTranscriptReadiness();
      if (local.ready) {
        sendResponse(build(local));
        return false;
      }
      if (!hasVideo && !onVideoPage && !recap && !IS_TOP_FRAME) return false;
      void getBackgroundTranscriptReadiness().then((bg) => {
        const r = bg.ready ? bg : local;
        if (r.ready) sendResponse(build(r));
        else setTimeout(() => sendResponse(build(r)), hasVideo || onVideoPage ? 150 : 400);
      });
      return true;
    }

    case "extractTranscript": {
      // API first, then DOM fallback. A frame that finds nothing answers
      // late, so a frame that has the transcript wins.
      const relevantFrame =
        IS_TOP_FRAME ||
        isVideoPage() ||
        !!document.querySelector("video") ||
        !!document.getElementById("teams-chat-exporter-transcript-data");
      if (!relevantFrame) return false;
      const reply = (value: ExtractTranscriptReply) => sendResponse(value);
      const failLater = (payload: ExtractTranscriptReply) =>
        setTimeout(() => reply(payload), IS_TOP_FRAME ? 1500 : 2500);
      void (async () => {
        try {
          const data = await getTranscriptData();
          if (!data) {
            failLater({ success: false, error: "Transcript not ready. Start playback to load the transcript." });
            return;
          }
          reply({
            success: true,
            vtt: data.vtt,
            txt: data.txt,
            title: getVideoTitle(),
            source: data.source || "unknown"
          });
        } catch (err) {
          failLater({ success: false, error: "Failed to extract transcript: " + errorMessage(err) });
        }
      })();
      return true;
    }

    default:
      sendResponse({ status: "unknown action" });
      return true;
  }
}

// ---------------------------------------------------------------------------
// Startup
// ---------------------------------------------------------------------------

const waitForBody = async (): Promise<void> => {
  if (document.body) return;
  await new Promise<void>((resolve) => {
    if (document.readyState === "complete" || document.readyState === "interactive") {
      resolve();
      return;
    }
    document.addEventListener("DOMContentLoaded", () => resolve(), { once: true });
  });
};

let sharepointRunning = false;
const startSharePointFeatures = (): void => {
  if (sharepointRunning) return;
  sharepointRunning = true;
  void loadCapturedTokens();
  startTranscriptPolling();
  installVideoListeners();
  startToolbarIntegration();
};
const stopSharePointFeatures = (): void => {
  if (!sharepointRunning) return;
  sharepointRunning = false;
  stopTranscriptPolling();
  stopToolbarIntegration();
};

async function main(): Promise<void> {
  // Both modules may register this file on the same host, and the side panel
  // can retry startup on Teams tabs that were already open.
  const holder = globalThis as { __tceContentStarted?: boolean };
  if (holder.__tceContentStarted) return;
  holder.__tceContentStarted = true;

  let flags: ContentFlags = await readFlags();
  if (!flags.teams && !flags.sharepoint) {
    // Injected by the panel's reconnect while both modules are off: stay idle
    // but follow settings so a module turned on later starts here.
    console.log("[Teams Chat Extractor] Teams and SharePoint modules are off");
  }

  // Start the page-world helpers early. DOM chat export can still run when a
  // site policy blocks those helpers.
  injectPageScripts(flags);

  console.log("[Teams Chat Extractor] Content script starting...");
  listenForClaims();

  let ready = false;
  const applyFlags = (next: ContentFlags) => {
    flags = next;
    injectPageScripts(flags);
    if (!ready) return;
    if (flags.sharepoint) startSharePointFeatures();
    else stopSharePointFeatures();
  };
  onFlagsChanged(applyFlags);

  // Ensure body is ready when running at document_start
  await waitForBody();
  ready = true;
  console.log("Teams Chat Extractor initialized");

  chrome.runtime.onMessage.addListener((message: unknown, sender, sendResponse) => {
    if (sender.id !== chrome.runtime.id || !isModuleMessage(message)) return false;
    const request = message as Request;
    if (request.module === "teams") return flags.teams ? handleTeams(request, sendResponse) : false;
    if (request.module === "sharepoint") return flags.sharepoint ? handleSharePoint(request, sendResponse) : false;
    return false;
  });

  applyFlags(flags);
  console.log("Teams Chat Extractor ready");
}

void main();
