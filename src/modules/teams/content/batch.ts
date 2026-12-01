/**
 * Series batch transcripts (module `sharepoint`): the in-page panel and the
 * CustomEvent protocol with the page-world batchTranscriptDownload script.
 */
import { getTceUI } from "../lib/tceUI.ts";
import { getTranscriptUtils } from "../lib/transcriptUtils.ts";
import { createZipBlob } from "../lib/zip.ts";
import { teamsMessage } from "../protocol.ts";
import { downloadFile, makeStatus, saveBlob, statRow } from "./dom.ts";

export const BATCH_PANEL_ID = "tce-batch-panel";

/** One occurrence in a batch result (page payload). */
interface BatchOccurrence {
  index: number;
  meetingDate: string;
  hasTranscript: boolean;
  vtt: string;
  txt: string;
}

/** Results posted by batchTranscriptDownload (page world). Loose: page payload. */
export interface BatchResult {
  success?: boolean;
  cancelled?: boolean;
  error?: string;
  running?: boolean;
  seriesName?: string;
  results?: BatchOccurrence[];
  [key: string]: unknown;
}

interface BatchProgressDetail {
  message?: string;
  total?: number;
  current?: number;
  transcriptsFound?: number;
  phase?: string;
  source?: string;
  currentMeeting?: string;
  entryCount?: number;
  apiSuccessCount?: number;
  domFallbackCount?: number;
}

/** Send a command to the injected batch transcript script (CustomEvent protocol unchanged). */
export const sendBatchCommand = (command: string, data: Record<string, unknown> = {}): Promise<BatchResult | null> => {
  return new Promise((resolve) => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const complete = (result: BatchResult | null) => {
      clearTimeout(timer);
      document.removeEventListener("teamsBatchTranscriptResponse", handler);
      document.removeEventListener("teamsBatchTranscriptProgress", resetTimeout);
      resolve(result);
    };
    const handler = (event: Event) => {
      const detail = (event as CustomEvent<{ command?: string; result?: BatchResult }>).detail;
      if (detail?.command === command) complete(detail.result ?? null);
    };
    const resetTimeout = () => {
      clearTimeout(timer);
      timer = setTimeout(() => complete(null), command === "start" || command === "inventory" ? 60000 : 5000);
    };
    document.addEventListener("teamsBatchTranscriptResponse", handler);
    if (command === "start") document.addEventListener("teamsBatchTranscriptProgress", resetTimeout);
    resetTimeout();
    document.dispatchEvent(new CustomEvent("teamsBatchTranscriptCommand", { detail: { command, data } }));
  });
};

export const setupBatchTranscriptPanel = (libraryScanId?: unknown): void => {
  const UI = getTceUI();
  const existing = document.getElementById(BATCH_PANEL_ID);
  if (existing) {
    UI.applyTheme(UI.getStack());
    existing.querySelector<HTMLButtonElement>("button:not([disabled])")?.focus();
    return;
  }

  const recapPicker = () =>
    document.querySelector<HTMLElement>(
      '[data-testid="intelligent-recap-instance-select-dropdown"], [data-testid="intelligent-recap-call-select-dropdown"]'
    );
  const initialPicker = recapPicker();
  const initialOccurrence = initialPicker?.innerText.trim();
  const initialTitle = document.title;

  const totalEl = UI.h("span", { text: "–" });
  const foundEl = UI.h("span", { text: "–" });
  const currentEl = UI.h("span", { text: "0 / –" });
  const progress = UI.progressBar({ label: "Batch progress", value: 0, max: 1 });
  const status = makeStatus("Start to find every meeting in this series and extract each transcript.");
  const logEl = UI.h("ul", { class: "tce-log", "aria-label": "Activity log" });

  const startBtn = UI.button({ label: "Start", icon: "play", variant: "primary", className: "tce-btn--grow" });
  const cancelBtn = UI.button({ label: "Cancel", variant: "secondary", disabled: true });

  const formatName = UI.uid("fmt");
  const formatGroup = UI.h(
    "div",
    { class: "tce-segmented", role: "radiogroup", "aria-label": "File format" },
    [
      ["vtt", "VTT"],
      ["txt", "TXT"],
      ["both", "Both"]
    ].map(([value, label], i) =>
      UI.h("label", null, [
        UI.h("input", { type: "radio", name: formatName, value, checked: i === 0 }),
        UI.h("span", { text: label })
      ])
    )
  );
  const zipBtn = UI.button({
    label: "Download .zip",
    icon: "zip",
    variant: "primary",
    className: "tce-btn--grow",
    disabled: true
  });
  const separateBtn = UI.button({
    label: "Save as separate files",
    variant: "subtle",
    className: "tce-btn--small",
    disabled: true
  });

  let batchResults: (BatchResult & { results: BatchOccurrence[] }) | null = null;
  let total = 0;

  const addLog = (text: string, type = "info") => {
    logEl.appendChild(UI.h("li", { class: `tce-log__${type}`, text, title: text }));
    logEl.scrollTop = logEl.scrollHeight;
  };

  // Progress events from the injected script
  const progressHandler = (e: Event) => {
    const d = (e as CustomEvent<BatchProgressDetail>).detail;
    if (d.message) status.set(d.message);

    if (d.total) {
      total = d.total;
      totalEl.textContent = String(d.total);
    }
    if (d.current && total) {
      currentEl.textContent = `${d.current} / ${total}`;
      progress.set(d.current, total);
    }
    if (d.transcriptsFound !== undefined) {
      foundEl.textContent = String(d.transcriptsFound);
    }

    if (d.phase === "extracted") {
      const src = d.source === "api" ? "[API]" : "[DOM]";
      addLog(`${src} ${d.currentMeeting}: ${d.entryCount} entries`, "success");
    } else if (d.phase === "api_attempt") {
      addLog(`Trying API for ${d.currentMeeting}…`, "info");
    } else if (d.phase === "skipped") {
      addLog(`${d.currentMeeting}: no transcript retrieved`, "warn");
    } else if (d.phase === "complete") {
      const apiNote = (d.apiSuccessCount ?? 0) > 0 ? ` (${d.apiSuccessCount} API, ${d.domFallbackCount} DOM)` : "";
      addLog(`Complete: ${d.transcriptsFound}/${d.total} meetings had transcripts${apiNote}`, "success");
      foundEl.textContent = String(d.transcriptsFound);
      progress.set(total || 1, total || 1);
    }
  };
  document.addEventListener("teamsBatchTranscriptProgress", progressHandler);

  UI.createPanel({
    id: BATCH_PANEL_ID,
    title: "Batch transcripts",
    initialFocus: startBtn,
    onClose: () => {
      void sendBatchCommand("cancel");
      document.removeEventListener("teamsBatchTranscriptProgress", progressHandler);
    }
  }).body.append(
    UI.h("dl", { class: "tce-stats" }, [
      ...statRow("Meetings", totalEl),
      ...statRow("With transcript", foundEl),
      ...statRow("Processed", currentEl)
    ]),
    progress.el,
    status.el,
    logEl,
    UI.h("div", { class: "tce-row" }, [startBtn, cancelBtn]),
    UI.h("div", { class: "tce-label", text: "Save" }),
    UI.h("div", { class: "tce-row" }, [formatGroup, zipBtn]),
    UI.h("div", { class: "tce-row" }, [separateBtn])
  );

  const selectedFormats = (): string[] => {
    const v = formatGroup.querySelector<HTMLInputElement>("input:checked")?.value || "vtt";
    return v === "both" ? ["vtt", "txt"] : [v];
  };

  const buildFiles = (results: BatchResult & { results: BatchOccurrence[] }) => {
    const withTranscript = results.results.filter((r) => r.hasTranscript);
    const series = UI.sanitizeFilename(results.seriesName, "Meeting", 80);
    const files: { name: string; data: string }[] = [];
    for (const r of withTranscript) {
      const base = `${series} - ${String(r.index + 1).padStart(3, "0")} - ${UI.sanitizeFilename(r.meetingDate, "Occurrence", 80)}`;
      for (const fmt of selectedFormats()) {
        files.push({ name: `${base}.${fmt}`, data: fmt === "txt" ? r.txt : r.vtt });
      }
    }
    return { series, files, count: withTranscript.length };
  };

  // Start
  startBtn.addEventListener("click", async () => {
    if (
      libraryScanId &&
      (initialPicker !== recapPicker() ||
        initialOccurrence !== initialPicker?.innerText.trim() ||
        initialTitle !== document.title)
    ) {
      status.set("Teams changed the open recap. Open this series again from My meetings.", "error");
      return;
    }
    startBtn.disabled = true;
    cancelBtn.disabled = false;
    zipBtn.disabled = true;
    separateBtn.disabled = true;
    logEl.replaceChildren();
    batchResults = null;
    total = 0;
    progress.set(null);
    status.set("Finding meetings…");

    addLog("Starting batch extraction…");
    const result = await sendBatchCommand("start");

    startBtn.disabled = false;
    cancelBtn.disabled = true;

    if (!result) {
      status.set("No response from the batch script. Reload the page and try again.", "error");
      addLog("Error: no response", "error");
      progress.set(0, 1);
      return;
    }
    if (result.cancelled) {
      status.set("Batch cancelled.", "warning");
      return;
    }
    if (result.error) {
      status.set(result.error, "error");
      addLog(`Error: ${result.error}`, "error");
      progress.set(0, 1);
      return;
    }
    if (result.success) {
      const occurrencesResult = result.results ?? [];
      batchResults = { ...result, results: occurrencesResult };
      if (libraryScanId && initialPicker === recapPicker() && initialTitle === document.title) {
        const transcript = getTranscriptUtils();
        const occurrences = occurrencesResult.map(({ meetingDate, hasTranscript, vtt }) => ({
          label: meetingDate,
          retrieved: hasTranscript,
          speakers: hasTranscript ? transcript.speakerNames(vtt) : []
        }));
        chrome.runtime
          .sendMessage(teamsMessage("meetings:seriesResult", { libraryScanId, occurrences }))
          .catch(() => {});
      }

      const withTranscript = occurrencesResult.filter((r) => r.hasTranscript);
      const n = occurrencesResult.length || 1;
      progress.set(n, n);
      zipBtn.disabled = withTranscript.length === 0;
      separateBtn.disabled = withTranscript.length === 0;
      if (withTranscript.length) {
        status.set(
          `${withTranscript.length} of ${occurrencesResult.length} meetings have transcripts. Ready to download.`,
          "success"
        );
        zipBtn.focus();
      } else {
        status.set("No transcripts could be retrieved for these occurrences.", "warning");
      }
    }
  });

  // Cancel
  cancelBtn.addEventListener("click", () => {
    void sendBatchCommand("cancel");
    cancelBtn.disabled = true;
    addLog("Cancelled by user", "warn");
    status.set("Cancelling…", "warning");
  });

  // Download everything as a single .zip
  zipBtn.addEventListener("click", async () => {
    if (!batchResults) return;
    zipBtn.disabled = true;
    try {
      const { series, files, count } = buildFiles(batchResults);
      const zipName = `${series} transcripts.zip`;
      saveBlob(createZipBlob(files), zipName);
      addLog(`Saved ${zipName} (${count} meetings, ${files.length} files)`, "success");
      UI.toast({ kind: "success", message: `Saved ${zipName}` });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      console.error("[Teams Chat Extractor] Zip failed:", err);
      addLog(`Error: ${message}`, "error");
      UI.toast({ kind: "error", title: "Couldn’t create the .zip", message: `${message}. Try “Save as separate files”.` });
    } finally {
      zipBtn.disabled = false;
    }
  });

  // Secondary: one download per file (Chrome may ask to allow multiple downloads)
  separateBtn.addEventListener("click", async () => {
    if (!batchResults) return;
    separateBtn.disabled = true;
    const { files } = buildFiles(batchResults);
    for (const f of files) {
      downloadFile(f.data, f.name);
      await new Promise((r) => setTimeout(r, 250));
    }
    addLog(`Downloaded ${files.length} files`);
    separateBtn.disabled = false;
  });
};
