/**
 * SharePoint & Stream side-panel tools, ported from the Teams Chat Exporter
 * toolbar popup: Transcript (copy, VTT, TXT, series batch) and Recording
 * (video download methods, stop).
 *
 * Tab messages (module "sharepoint"): getTranscriptStatus and getVideoModules
 * (polled while the tool is shown), extractTranscript, startBatchTranscript,
 * downloadVideo, stopVideoDownload. Sent to every frame, like the popup did:
 * the frame that holds the player or transcript answers.
 */
import "./panel.css";

import type { PanelContext, PanelModule, PanelTool } from "../../../sidepanel/types.ts";
import { sharepointMessage } from "../../teams/protocol.ts";
import {
  RegionRenderer,
  ackFailed,
  classifyUrl,
  element,
  isDisabled,
  pollWhileShown,
  reconnectTab,
  saveFile,
  setBusy,
  setDisabled,
  setStatus,
  shouldReconnect,
  unreachableMessage,
  type Site
} from "../../teams/panel/tabSupport.ts";

const TOOL_TRANSCRIPT = "sharepoint-transcript";
const TOOL_RECORDING = "sharepoint-recording";

const ICONS = {
  transcript: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M8.5 12.5h7"/><path d="M8.5 16h5"/></svg>`,
  recording: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="6" width="13" height="12" rx="2"/><path d="m16 10.5 5-3v9l-5-3"/><path d="M9.5 9.5v5"/><path d="m7.5 12.5 2 2 2-2"/></svg>`
};

interface TranscriptStatus {
  available?: boolean;
  hasVideo?: boolean;
  isVideoPage?: boolean;
}

interface VideoModule {
  name: string;
  label: string;
  description: string;
  available: boolean;
}

interface TranscriptReply {
  success?: boolean;
  error?: string;
  vtt?: string;
  txt?: string;
  title?: string;
}

interface PageModel {
  site: Site;
  reachable: boolean;
  recording: boolean;
  hasVideo: boolean;
  transcriptReady: boolean;
  modules: VideoModule[] | null;
}

const emptyModel = (site: Site): PageModel => ({
  site,
  reachable: false,
  recording: false,
  hasVideo: false,
  transcriptReady: false,
  modules: null
});

// Plain-language names for the video download modules reported by the content script.
const METHOD_INFO: Record<string, { name: string; desc: string; unavailable: string }> = {
  directDownload: {
    name: "Original file",
    desc: "Downloads the original MP4 as it was uploaded.",
    unavailable: "Needs download permission on this recording."
  },
  manifestDownload: {
    name: "Fast download",
    desc: "Downloads the video in parallel pieces. Quickest for long recordings.",
    unavailable: "Play the video for a few seconds to turn this on."
  },
  mseCaptureDownload: {
    name: "Save what was played",
    desc: "Saves the video your browser has already loaded, without downloading it again.",
    unavailable: "Needs the video player on the page."
  },
  captureStreamDownload: {
    name: "Record playback",
    desc: "Plays the video at high speed and records it. Keep this tab in front.",
    unavailable: "Needs the video player on the page."
  }
};

function methodInfo(mod: VideoModule) {
  const known = METHOD_INFO[mod.name];
  return {
    name: known ? known.name : mod.label || mod.name,
    desc: known ? known.desc : mod.description || "",
    unavailable: known ? known.unavailable : "Not available on this page right now.",
    tech: mod.label || mod.name
  };
}

let context: PanelContext;

/** Probes the active tab. `withVideo` also asks for the video download methods. */
async function readPage(tab: chrome.tabs.Tab | undefined, withVideo: boolean): Promise<PageModel> {
  const { site, isTeamsCloud } = classifyUrl(tab?.url);
  const next = emptyModel(site);
  if (tab?.id === undefined || site === "other") return next;
  const tabId = tab.id;
  const probe = () =>
    Promise.all([
      context.sendToTab<TranscriptStatus>(tabId, sharepointMessage("getTranscriptStatus"), { timeoutMs: 3000 }),
      withVideo
        ? context.sendToTab<{ modules?: unknown }>(tabId, sharepointMessage("getVideoModules"), { timeoutMs: 3000 })
        : Promise.resolve({ ok: false as const, error: "skipped" })
    ]);
  let [transcript, video] = await probe();
  if (!transcript.ok && !video.ok && shouldReconnect(tabId, isTeamsCloud)) {
    await reconnectTab(tabId);
    [transcript, video] = await probe();
  }
  next.reachable = transcript.ok || video.ok;
  if (transcript.ok && transcript.response) {
    next.recording = !!transcript.response.isVideoPage;
    next.hasVideo = !!transcript.response.hasVideo;
    next.transcriptReady = !!transcript.response.available;
  }
  const mods = video.ok ? (video.response as { modules?: unknown } | undefined)?.modules : undefined;
  if (Array.isArray(mods)) {
    next.modules = mods.map((raw) => {
      const mod = (raw ?? {}) as Partial<Record<keyof VideoModule, unknown>>;
      return {
        name: String(mod.name || ""),
        label: String(mod.label || ""),
        description: String(mod.description || ""),
        available: !!mod.available
      };
    });
  }
  return next;
}

function pageChip(m: PageModel): { tone: string; label: string; badge: string } {
  if (m.site === "loading") return { tone: "neutral", label: "Checking page…", badge: "" };
  if (m.site === "other") return { tone: "neutral", label: "Not a Teams, SharePoint or Stream page", badge: "" };
  if (!m.reachable) return { tone: "warning", label: "Reload the page to connect", badge: "Not connected" };
  if (m.recording || m.hasVideo) return { tone: "success", label: "Meeting recording", badge: "Recording" };
  return { tone: "neutral", label: m.site === "teams" ? "Teams: no recording on this page" : "No recording on this page", badge: "" };
}

function renderChip(regions: RegionRenderer, label: HTMLElement, badge: HTMLElement, m: PageModel): void {
  regions.render("chip", null, pageChip(m), (v) => {
    label.textContent = v.label;
    label.title = v.label;
    badge.dataset.tone = v.tone;
    badge.textContent = v.badge;
    badge.hidden = !v.badge;
  });
}

const OTHER_SITE_HINT = "Open a meeting recording or recap in Teams, SharePoint or Stream on the web.";

// ---------------------------------------------------------------------------
// Transcript
// ---------------------------------------------------------------------------

function mountTranscript(tool: PanelTool): void {
  const el = {
    page: element("sharepoint-transcript-page"),
    badge: element("sharepoint-transcript-badge"),
    card: element("sharepoint-transcript-card"),
    hint: element("sharepoint-transcript-hint"),
    copy: element<HTMLButtonElement>("sharepoint-copy-transcript"),
    vtt: element<HTMLButtonElement>("sharepoint-download-vtt"),
    txt: element<HTMLButtonElement>("sharepoint-download-txt"),
    batch: element<HTMLButtonElement>("sharepoint-batch-transcripts"),
    status: element("sharepoint-transcript-status"),
    note: element("sharepoint-transcript-note")
  };
  const regions = new RegionRenderer();
  let currentTab: chrome.tabs.Tab | undefined;
  let model = emptyModel("loading");
  const busy: { transcript: "copy" | "vtt" | "txt" | null; batch: boolean } = { transcript: null, batch: false };

  const render = (force = false) => {
    const m = model;
    renderChip(regions, el.page, el.badge, m);
    let hint: string;
    let tone = "warning";
    if (m.site === "loading") hint = "Checking for a transcript…";
    else if (m.site === "other") hint = OTHER_SITE_HINT;
    else if (!m.reachable) hint = "Check the extension’s site access for this tab, then reload the page.";
    else if (m.transcriptReady) {
      hint = "Transcript ready";
      tone = "success";
    } else hint = "Play the recording for a few seconds to load the transcript.";

    regions.render(
      "transcript",
      el.card,
      { hint, tone, ready: m.transcriptReady, busy: busy.transcript, batchBusy: busy.batch, reachable: m.reachable },
      (v) => {
        el.hint.textContent = v.hint;
        el.hint.dataset.tone = v.tone;
        const labels: Array<[HTMLButtonElement, "copy" | "vtt" | "txt", string]> = [
          [el.copy, "copy", "Copy transcript"],
          [el.vtt, "vtt", "Download subtitles (.vtt)"],
          [el.txt, "txt", "Download text (.txt)"]
        ];
        for (const [button, key, label] of labels) {
          button.textContent = v.busy === key ? "Getting transcript…" : label;
          setDisabled(button, !v.ready || !!v.busy);
          setBusy(button, v.busy === key);
        }
        el.batch.textContent = v.batchBusy ? "Opening…" : "Download all meeting transcripts";
        setDisabled(el.batch, v.batchBusy || !v.reachable);
        setBusy(el.batch, v.batchBusy);
      },
      force
    );

    // SharePoint & Stream registers the content script on Teams pages too, so
    // an unreachable Teams tab was usually open before the module was turned on.
    const note =
      m.site === "teams" && !m.reachable
        ? "M365 Tools isn't running on this tab yet. Reload the tab, then reopen this tool."
        : "";
    regions.render("note", null, { note }, (v) => {
      el.note.textContent = v.note;
      el.note.hidden = !v.note;
    });
  };

  const poller = pollWhileShown(context, [TOOL_TRANSCRIPT], async (reason) => {
    const tab = await context.activeTab();
    if (reason !== "tick" && tab?.id !== currentTab?.id) {
      model = emptyModel("loading");
      render();
    }
    currentTab = tab;
    model = await readPage(tab, false);
    render();
  });

  const withTranscript = async (key: "copy" | "vtt" | "txt", button: HTMLElement, onData: (reply: TranscriptReply) => void | Promise<void>) => {
    if (isDisabled(button) || currentTab?.id === undefined) return;
    busy.transcript = key;
    render(true);
    setStatus(el.status, "Getting transcript…");

    const reply = await context.sendToTab<TranscriptReply>(currentTab.id, sharepointMessage("extractTranscript"), { timeoutMs: 30000 });
    busy.transcript = null;
    render(true);

    const response = reply.ok ? reply.response : null;
    if (!response || !response.success) {
      setStatus(el.status, response?.error || "Couldn't get the transcript. Play the recording for a few seconds and try again.", "error");
      return;
    }
    try {
      await onData(response);
    } catch (error) {
      setStatus(el.status, `Something went wrong: ${error instanceof Error ? error.message : String(error)}`, "error");
    }
  };

  el.copy.addEventListener("click", () =>
    withTranscript("copy", el.copy, async (reply) => {
      try {
        await navigator.clipboard.writeText(reply.vtt ?? "");
      } catch {
        setStatus(el.status, "Couldn't copy to the clipboard. Try one of the download buttons instead.", "error");
        return;
      }
      setStatus(el.status, "Transcript copied to the clipboard.", "success");
    })
  );

  el.vtt.addEventListener("click", () =>
    withTranscript("vtt", el.vtt, (reply) => {
      const filename = `transcript-${reply.title}.vtt`;
      saveFile(reply.vtt ?? "", filename, "text/vtt;charset=utf-8");
      setStatus(el.status, `Saved ${filename}.`, "success");
    })
  );

  el.txt.addEventListener("click", () =>
    withTranscript("txt", el.txt, (reply) => {
      const filename = `transcript-${reply.title}.txt`;
      saveFile(reply.txt ?? "", filename, "text/plain;charset=utf-8");
      setStatus(el.status, `Saved ${filename}.`, "success");
    })
  );

  el.batch.addEventListener("click", async () => {
    if (isDisabled(el.batch) || currentTab?.id === undefined) return;
    if (classifyUrl(currentTab.url).site === "other") {
      setStatus(el.status, "Open a Teams meeting recap or recording to download transcripts in bulk.", "error");
      return;
    }
    busy.batch = true;
    render(true);
    const reply = await context.sendToTab(currentTab.id, sharepointMessage("startBatchTranscript"));
    busy.batch = false;
    render(true);
    if (ackFailed(reply)) {
      setStatus(el.status, unreachableMessage(reply), "error");
      return;
    }
    setStatus(el.status, "Batch download panel opened on the page.", "success");
  });

  tool.onOpen = () => {
    setStatus(el.status, "");
    regions.reset();
    render(true);
    poller.start();
  };
  tool.onClose = () => poller.stop();
}

// ---------------------------------------------------------------------------
// Recording
// ---------------------------------------------------------------------------

function mountRecording(tool: PanelTool): void {
  const el = {
    page: element("sharepoint-recording-page"),
    badge: element("sharepoint-recording-badge"),
    card: element("sharepoint-video-card"),
    button: element<HTMLButtonElement>("sharepoint-download-video"),
    hint: element("sharepoint-video-hint"),
    more: element<HTMLDetailsElement>("sharepoint-video-more"),
    list: element("sharepoint-video-methods"),
    stop: element<HTMLButtonElement>("sharepoint-stop-video"),
    status: element("sharepoint-recording-status")
  };
  const regions = new RegionRenderer();
  let currentTab: chrome.tabs.Tab | undefined;
  let model = emptyModel("loading");
  let busy: string | null = null;

  const render = (force = false) => {
    const m = model;
    renderChip(regions, el.page, el.badge, m);
    const modules = m.modules;
    const chosen = modules?.find((mod) => mod.available) ?? null;
    const data = { site: m.site, reachable: m.reachable, modules, chosen: chosen?.name ?? null, busy };
    regions.render(
      "video",
      el.card,
      data,
      (v) => {
        const chosenMod = v.modules?.find((mod) => mod.name === v.chosen);
        el.button.textContent = v.busy ? "Starting download…" : "Download video";
        setDisabled(el.button, !chosenMod || !!v.busy);
        setBusy(el.button, !!v.busy && v.busy === v.chosen);
        el.button.dataset.method = chosenMod?.name ?? "";
        setDisabled(el.stop, !v.reachable);

        if (v.site === "loading") el.hint.textContent = "";
        else if (v.site === "other") el.hint.textContent = OTHER_SITE_HINT;
        else if (!v.modules) el.hint.textContent = "Video download isn't available on this page.";
        else if (!chosenMod) el.hint.textContent = "Play the recording for a few seconds, then try again.";
        else {
          const info = methodInfo(chosenMod);
          el.hint.textContent = `Uses “${info.name}”: ${info.desc}`;
        }

        const others = (v.modules ?? []).filter((mod) => mod.name !== v.chosen);
        el.more.hidden = others.length === 0;
        // Update method rows in place when the set of methods is unchanged, so
        // a focused row survives a forced render (e.g. after it was clicked).
        const existing = Array.from(el.list.querySelectorAll<HTMLButtonElement>("button.sharepoint-method"));
        const sameSet = existing.length === others.length && existing.every((button, i) => button.dataset.method === others[i].name);
        if (!sameSet) {
          el.list.replaceChildren(
            ...others.map((mod) => {
              const item = document.createElement("li");
              const button = document.createElement("button");
              button.type = "button";
              button.className = "sharepoint-method";
              button.dataset.method = mod.name;
              const name = document.createElement("span");
              name.className = "sharepoint-method__name";
              const desc = document.createElement("span");
              desc.className = "sharepoint-method__desc";
              const tech = document.createElement("span");
              tech.className = "sharepoint-method__tech";
              button.append(name, desc, tech);
              item.append(button);
              return item;
            })
          );
        }
        el.list.querySelectorAll<HTMLButtonElement>("button.sharepoint-method").forEach((button, i) => {
          const mod = others[i];
          const info = methodInfo(mod);
          button.querySelector(".sharepoint-method__name")!.textContent = v.busy === mod.name ? "Starting download…" : info.name;
          button.querySelector(".sharepoint-method__desc")!.textContent = mod.available ? info.desc : info.unavailable;
          button.querySelector(".sharepoint-method__tech")!.textContent = info.tech;
          setDisabled(button, !mod.available || !!v.busy);
          setBusy(button, v.busy === mod.name);
        });
      },
      force
    );
  };

  const poller = pollWhileShown(context, [TOOL_RECORDING], async (reason) => {
    const tab = await context.activeTab();
    if (reason !== "tick" && tab?.id !== currentTab?.id) {
      model = emptyModel("loading");
      render();
    }
    currentTab = tab;
    model = await readPage(tab, true);
    render();
  });

  const startVideoDownload = async (method: string | undefined, button: HTMLElement) => {
    if (currentTab?.id === undefined || !method || isDisabled(button)) return;
    busy = method;
    render(true);
    setStatus(el.status, "Starting video download…");

    const reply = await context.sendToTab(currentTab.id, sharepointMessage("downloadVideo", { data: { method } }));
    busy = null;
    render(true);
    if (ackFailed(reply)) {
      setStatus(el.status, unreachableMessage(reply), "error");
      return;
    }
    setStatus(el.status, "Video download started. Progress is shown on the page; keep the tab open until it finishes.", "success");
  };

  el.button.addEventListener("click", () => void startVideoDownload(el.button.dataset.method, el.button));
  el.list.addEventListener("click", (event) => {
    const button = (event.target as Element | null)?.closest<HTMLButtonElement>("button.sharepoint-method");
    if (button) void startVideoDownload(button.dataset.method, button);
  });

  el.stop.addEventListener("click", async () => {
    if (isDisabled(el.stop) || currentTab?.id === undefined) return;
    const reply = await context.sendToTab(currentTab.id, sharepointMessage("stopVideoDownload"));
    if (!reply.ok) {
      setStatus(el.status, unreachableMessage(reply), "error");
      return;
    }
    setStatus(el.status, "Asked the page to stop the video download.", "success");
  });

  tool.onOpen = () => {
    setStatus(el.status, "");
    regions.reset();
    render(true);
    poller.start();
  };
  tool.onClose = () => poller.stop();
}

// ---------------------------------------------------------------------------

const transcriptTool: PanelTool = {
  id: TOOL_TRANSCRIPT,
  title: "Transcript",
  subtitle: "Copy or download a meeting transcript, or every transcript in a series.",
  icon: ICONS.transcript,
  searchTerms: "transcript captions vtt txt subtitles meeting recap series batch stream sharepoint"
};

const recordingTool: PanelTool = {
  id: TOOL_RECORDING,
  title: "Recording",
  subtitle: "Download a meeting recording as a video file.",
  icon: ICONS.recording,
  searchTerms: "recording video download mp4 meeting stream sharepoint"
};

export const sharepointPanel: PanelModule = {
  module: "sharepoint",
  tools: [transcriptTool, recordingTool],
  mount(panelContext) {
    context = panelContext;
    mountTranscript(transcriptTool);
    mountRecording(recordingTool);
  }
};
