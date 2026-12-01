/**
 * Native toolbar integration (module `sharepoint`): Copy / Download / Batch /
 * Video buttons in the recap toolbar, the transcript actions menubar and the
 * Teams recap page.
 */
import { getTceUI, type MenuItem } from "../lib/tceUI.ts";
import { getTranscriptUtils } from "../lib/transcriptUtils.ts";
import { setupBatchTranscriptPanel } from "./batch.ts";
import { downloadFile, isTeamsPage, isVideoPage } from "./dom.ts";
import { getTranscriptData, getVideoTitle, hasLocalAPIMeta, type TranscriptData } from "./transcript.ts";
import { handleDirectVideoDownload } from "./video.ts";

const NOT_READY_MESSAGE =
  "Transcript not ready yet. Start playback (or open the Transcript tab) so it loads, then try again.";

/**
 * Fetch transcript data; show a progress toast if it takes a moment and an
 * error toast if nothing is available.
 */
const getTranscriptWithFeedback = async (): Promise<TranscriptData | null> => {
  const UI = getTceUI();
  let busy: { close(): void } | null = null;
  const timer = setTimeout(() => {
    busy = UI.toast({ kind: "progress", message: "Fetching transcript…" });
  }, 400);
  try {
    const data = await getTranscriptData();
    if (!data) UI.toast({ kind: "error", title: "Transcript not available", message: NOT_READY_MESSAGE });
    else {
      const coverage = getTranscriptUtils().speakerCoverage(data.vtt);
      if (coverage.named < coverage.total)
        UI.toast({
          kind: "warning",
          title: "Some speaker names are unavailable",
          message: "Open the Transcript tab so Teams loads the names, then export again."
        });
    }
    return data;
  } catch (err) {
    UI.toast({
      kind: "error",
      title: "Transcript not available",
      message: (err instanceof Error ? err.message : "") || String(err)
    });
    return null;
  } finally {
    clearTimeout(timer);
    (busy as { close(): void } | null)?.close();
  }
};

/** Brief "copied" state on a toolbar/command button (icon swaps to a check). */
const flashCopied = (btn: HTMLElement | null): void => {
  if (!btn || btn.classList.contains("tce-copied")) return;
  // Restores the button's own markup (built from the static ICONS strings).
  const origHTML = btn.innerHTML;
  btn.classList.add("tce-copied");
  const svg = btn.querySelector("svg");
  if (svg) svg.outerHTML = getTceUI().ICONS.check;
  const label = btn.querySelector(".tce-label-text");
  if (label) label.textContent = "Copied";
  setTimeout(() => {
    btn.classList.remove("tce-copied");
    btn.innerHTML = origHTML;
  }, 1500);
};

const handleCopy = async (btn: HTMLElement | null): Promise<void> => {
  const UI = getTceUI();
  const data = await getTranscriptWithFeedback();
  if (!data) return;
  const ok = await UI.copyText(data.vtt);
  if (ok) {
    flashCopied(btn);
    UI.toast({ kind: "success", message: "Transcript copied to clipboard." });
  } else {
    console.error("[Teams Chat Extractor] Failed to copy transcript to clipboard");
    UI.toast({
      kind: "error",
      title: "Couldn’t copy transcript",
      message:
        "The browser blocked clipboard access. Click on the page so it has focus, then try again, or use Download instead."
    });
  }
};

const handleDownload = async (format: "vtt" | "txt"): Promise<void> => {
  const data = await getTranscriptWithFeedback();
  if (!data) return;
  const filename = `transcript-${getVideoTitle()}.${format}`;
  downloadFile(format === "txt" ? data.txt : data.vtt, filename);
  getTceUI().toast({ kind: "success", message: `Saved ${filename}` });
};
const handleDownloadVTT = () => void handleDownload("vtt");
const handleDownloadTXT = () => void handleDownload("txt");

const downloadMenuItems = (): MenuItem[] => [
  { label: "Download VTT", icon: "download", onSelect: handleDownloadVTT },
  { label: "Download TXT", icon: "download", onSelect: handleDownloadTXT }
];

const copyFromEvent = (e: Event) => void handleCopy(e.currentTarget as HTMLElement | null);

/** Icon-only button for Teams' recap toolbar: inherits the toolbar's colour. */
const makeToolbarBtn = (icon: string, label: string, handler?: (e: MouseEvent) => void): HTMLButtonElement => {
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "tce-toolbar-btn";
  btn.title = label;
  btn.setAttribute("aria-label", label);
  btn.innerHTML = icon; // static SVG from ICONS
  if (handler) btn.addEventListener("click", handler);
  return btn;
};

/** Labelled command button (transcript actions menubar, recap bar). */
const makeCmdBtn = (label: string, icon: string, handler?: (e: MouseEvent) => void, ariaLabel?: string) => {
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "tce-cmd-btn";
  btn.innerHTML = icon; // static SVG from ICONS
  const span = document.createElement("span");
  span.className = "tce-label-text";
  span.textContent = label;
  btn.appendChild(span);
  if (ariaLabel) btn.setAttribute("aria-label", ariaLabel);
  if (handler) btn.addEventListener("click", handler);
  return btn;
};

// === LOCATION 1: Recap Action Toolbar ===
const injectRecapToolbarButtons = (): void => {
  const ICONS = getTceUI().ICONS;
  const anchorBtn = document.querySelector('[aria-label="Audio recap"]');
  const toolbar = anchorBtn?.closest(".fui-Toolbar");
  if (!toolbar || toolbar.hasAttribute("data-tce-injected")) return;
  toolbar.setAttribute("data-tce-injected", "true");

  const copyBtn = makeToolbarBtn(ICONS.copy, "Copy transcript", copyFromEvent);
  const downloadBtn = makeToolbarBtn(ICONS.download + ICONS.chevron, "Download transcript");
  getTceUI().bindMenuButton(downloadBtn, downloadMenuItems, { label: "Download transcript" });
  const batchBtn = makeToolbarBtn(ICONS.batch, "Batch download all transcripts", () => setupBatchTranscriptPanel());
  const videoBtn = makeToolbarBtn(ICONS.video, "Download video", () => void handleDirectVideoDownload());

  toolbar.appendChild(copyBtn);
  toolbar.appendChild(downloadBtn);
  toolbar.appendChild(batchBtn);
  toolbar.appendChild(videoBtn);

  console.log("[Teams Chat Extractor] Injected buttons into recap action toolbar");
};

// === LOCATION 2: Transcript Actions Menubar ===
const injectTranscriptActionButtons = (): void => {
  const ICONS = getTceUI().ICONS;
  const menubar = document.querySelector('[aria-label="Transcript actions"]');
  if (!menubar || menubar.hasAttribute("data-tce-injected")) return;
  menubar.setAttribute("data-tce-injected", "true");

  const sep = document.createElement("span");
  sep.className = "tce-cmd-separator";
  sep.setAttribute("role", "separator");
  menubar.appendChild(sep);

  menubar.appendChild(makeCmdBtn("Copy", ICONS.copy, copyFromEvent, "Copy transcript"));
  menubar.appendChild(makeCmdBtn("Download VTT", ICONS.download, handleDownloadVTT));
  menubar.appendChild(makeCmdBtn("Download TXT", ICONS.download, handleDownloadTXT));
  menubar.appendChild(
    makeCmdBtn("Batch Download", ICONS.batch, () => setupBatchTranscriptPanel(), "Batch download all transcripts")
  );

  console.log("[Teams Chat Extractor] Injected buttons into transcript actions menubar");
};

// === LOCATION 3: Teams Recap Page (teams.cloud.microsoft) ===
const injectTeamsRecapButtons = (): void => {
  const ICONS = getTceUI().ICONS;
  if (!window.location.hostname.includes("teams.cloud.microsoft")) return;
  if (document.querySelector(".tce-recap-bar")) return;

  // API metadata means we're on a recap page. It lives in the page world, so
  // read it from the hidden DOM element.
  if (!hasLocalAPIMeta()) return;

  // Find the Notes/AI summary/Transcript tablist
  let targetTablist: Element | null = null;
  for (const tl of document.querySelectorAll('[role="tablist"]')) {
    if (tl.textContent?.includes("Transcript")) {
      targetTablist = tl;
      break;
    }
  }
  if (!targetTablist) return;
  const recapPanel = targetTablist.parentElement;
  if (!recapPanel) return;

  // Compact toolbar using the same command-button style as the other locations
  const bar = document.createElement("div");
  bar.className = "tce-recap-bar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-label", "Teams Chat Exporter");

  bar.appendChild(makeCmdBtn("Copy", ICONS.copy, copyFromEvent, "Copy transcript"));
  bar.appendChild(makeCmdBtn("VTT", ICONS.download, handleDownloadVTT, "Download transcript as VTT"));
  bar.appendChild(makeCmdBtn("TXT", ICONS.download, handleDownloadTXT, "Download transcript as TXT"));
  bar.appendChild(makeCmdBtn("Video", ICONS.video, () => void handleDirectVideoDownload(), "Download video"));

  // Insert after the tablist's parent container (below the tabs, inside the scrollable area)
  recapPanel.insertAdjacentElement("afterend", bar);
  console.log("[Teams Chat Extractor] Injected buttons into Teams recap page");
};

const tryInjectToolbarButtons = (): void => {
  injectRecapToolbarButtons();
  injectTranscriptActionButtons();
  injectTeamsRecapButtons();
};

let observer: MutationObserver | null = null;
let initialTimer: ReturnType<typeof setTimeout> | undefined;

/** Inject toolbar buttons into Teams' native UI and keep them there. */
export const startToolbarIntegration = (): void => {
  if (observer || !(isVideoPage() || isTeamsPage())) return;
  // Initial attempt after page loads
  initialTimer = setTimeout(tryInjectToolbarButtons, 2000);

  // Watch for toolbar elements appearing (React re-renders, navigation)
  observer = new MutationObserver(() => {
    const recapToolbar = document.querySelector('[aria-label="Audio recap"]')?.closest(".fui-Toolbar");
    if (recapToolbar && !recapToolbar.hasAttribute("data-tce-injected")) {
      injectRecapToolbarButtons();
    }
    const transcriptBar = document.querySelector('[aria-label="Transcript actions"]');
    if (transcriptBar && !transcriptBar.hasAttribute("data-tce-injected")) {
      injectTranscriptActionButtons();
    }
    if (!document.querySelector(".tce-recap-bar")) {
      injectTeamsRecapButtons();
    }
  });
  observer.observe(document.body, { childList: true, subtree: true });
};

/** Stop adding buttons (module turned off). Buttons already shown stay until Teams re-renders. */
export const stopToolbarIntegration = (): void => {
  clearTimeout(initialTimer);
  observer?.disconnect();
  observer = null;
};
