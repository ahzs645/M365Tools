/**
 * Recording download (module `sharepoint`): direct download tiers, the
 * high-speed capture panel, and the hidden command div read by the
 * page-world coordinator.
 */
import { getTceUI } from "../lib/tceUI.ts";
import type { RecordingInfoReply, VideoModuleInfo } from "../protocol.ts";
import { IS_TOP_FRAME, hasPlayerVideo } from "./frames.ts";
import { commandDiv, formatDuration, isVideoPage, makeStatus, statRow } from "./dom.ts";
import { getVideoTitle } from "./transcript.ts";

/** Result objects posted back by videoDownloadOverride (page world). Loose: page payload. */
interface VideoCommandResult {
  available?: boolean;
  success?: boolean;
  error?: string;
  message?: string;
  isDrmProtected?: boolean;
  videoCount?: number;
  audioCount?: number;
  title?: string;
  sizeMB?: number | string;
}

interface SegmentUpdateDetail {
  videoCount: number;
  audioCount: number;
  videoPending: number;
  audioPending: number;
}

/** Drive item captured by transcriptAPIFetcher (page world) into #video-drive-data. */
interface VideoDriveItem {
  driveId?: string;
  itemId?: string;
  downloadUrl?: string;
  fileName?: string;
  fileSize?: number;
  apiBase?: string;
}

let videoCaptureAvailable = false;

/** Send a command to the injected video capture script (CustomEvent protocol unchanged). */
export const sendVideoCommand = (
  command: string,
  data: Record<string, unknown> = {},
  timeoutMs = 2000
): Promise<VideoCommandResult | null> => {
  // Use longer timeout for download operations
  if (command === "downloadFiles" || command === "directDownload" || command === "downloadCombined") {
    timeoutMs = 300000; // 5 minutes for downloads
  }

  return new Promise((resolve) => {
    const handler = (e: Event) => {
      const detail = (e as CustomEvent<{ command?: string; result?: VideoCommandResult }>).detail;
      if (detail?.command === command) {
        document.removeEventListener("teamsVideoResponse", handler);
        resolve(detail.result ?? null);
      }
    };
    document.addEventListener("teamsVideoResponse", handler);
    document.dispatchEvent(new CustomEvent("teamsVideoCommand", { detail: { command, data } }));
    setTimeout(() => {
      document.removeEventListener("teamsVideoResponse", handler);
      resolve(null);
    }, timeoutMs);
  });
};

const checkVideoCaptureAvailable = async (): Promise<boolean> => {
  const result = await sendVideoCommand("ping");
  videoCaptureAvailable = result?.available === true;
  return videoCaptureAvailable;
};

let videoReadyListening = false;
/** Listen for the video capture ready event; expose the developer URL analyzer. */
export const installVideoListeners = (): void => {
  if (videoReadyListening) return;
  videoReadyListening = true;
  document.addEventListener("teamsVideoReady", () => {
    videoCaptureAvailable = true;
    console.log("[Teams Chat Extractor] Video capture ready");
  });

  // Developer aid: logs captured segment URL patterns. Run from the page console:
  //   document.dispatchEvent(new CustomEvent('teamsVideoCommand', {detail: {command: 'analyzeUrls'}}))
  // or from the extension's content-script console: __tceAnalyzeVideoUrls()
  (globalThis as { __tceAnalyzeVideoUrls?: () => Promise<unknown> }).__tceAnalyzeVideoUrls = async () => {
    const result = await sendVideoCommand("analyzeUrls");
    console.log("[URL Analysis]", result);
    return result;
  };
};

/** Popup/panel "download video": write the command for the page-world coordinator. */
export const writeDownloadCommand = (method: string): void => {
  const cmdDiv = commandDiv("tce-video-cmd");
  cmdDiv.setAttribute("data-command", "download");
  cmdDiv.setAttribute("data-method", method);
  cmdDiv.setAttribute("data-timestamp", Date.now().toString());
};

/** Inline <script> injection is blocked by the page CSP; use the command div the coordinator polls. */
export const writeStopCommand = (): void => {
  const cmdDiv = commandDiv("tce-video-cmd");
  cmdDiv.setAttribute("data-command", "stop");
  cmdDiv.setAttribute("data-timestamp", Date.now().toString());
};

const getVideoDriveItem = (): VideoDriveItem | null => {
  // Read from hidden div (populated by transcriptAPIFetcher in the page world)
  const div = document.getElementById("video-drive-data");
  if (!div) return null;
  try {
    const data = JSON.parse(div.getAttribute("data-drive-item") || "{}") as VideoDriveItem;
    if (data.driveId && data.itemId) return data;
  } catch {
    // ignore
  }
  return null;
};

/** Available download methods, from the hidden divs written by page-world scripts. */
export const getVideoModules = (): VideoModuleInfo[] => {
  const hasCrypto = document.getElementById("video-crypto-data")?.getAttribute("data-ready") === "1";
  const hasDrive = !!document.getElementById("video-drive-data");
  const hasVideo = !!document.querySelector("video");
  // If crypto key was captured, the video played and segment URLs should be available
  const hasTemplates = hasCrypto;

  return [
    {
      name: "directDownload",
      label: "Direct Download",
      description: "Download original MP4 (needs download permission)",
      available: hasDrive
    },
    {
      name: "manifestDownload",
      label: "Fast Download",
      description: "Parallel fetch + decrypt (play video briefly first)",
      available: hasTemplates
    },
    {
      name: "mseCaptureDownload",
      label: "Save MSE Capture",
      description: "Save exact decrypted bytes the browser played (no re-fetch)",
      available: hasVideo
    },
    {
      name: "captureStreamDownload",
      label: "Record Stream",
      description: "Record video at high speed (keep tab in foreground)",
      available: hasVideo
    }
  ];
};

/** MCP: download methods plus what this frame knows about the recording (no download). */
export const getRecordingInfo = (): RecordingInfoReply => {
  const video = document.querySelector("video");
  const drive = getVideoDriveItem();
  const duration = video && Number.isFinite(video.duration) ? Math.round(video.duration) : null;
  return {
    modules: getVideoModules(),
    title: getVideoTitle(),
    hasVideo: !!video,
    hasPlayer: hasPlayerVideo(),
    isVideoPage: isVideoPage(),
    topFrame: IS_TOP_FRAME,
    url: location.href,
    durationSeconds: duration,
    file: drive
      ? {
          name: drive.fileName || null,
          sizeBytes: typeof drive.fileSize === "number" ? drive.fileSize : null,
          hasDownloadUrl: !!drive.downloadUrl
        }
      : null
  };
};

// === DIRECT VIDEO DOWNLOAD (preferred, uses SharePoint API) ===
const DIRECT_DOWNLOAD_TOAST = "The original file is downloading in a new tab.";

export const handleDirectVideoDownload = async (): Promise<void> => {
  const UI = getTceUI();
  // Tier 1: Use pre-authenticated download URL if already captured by page-world script
  const driveItem = getVideoDriveItem();
  if (driveItem && driveItem.downloadUrl) {
    const filename = driveItem.fileName || "recording.mp4";
    const sizeMB = driveItem.fileSize ? Math.round(driveItem.fileSize / 1024 / 1024) : "?";
    console.log(`[Teams Chat Extractor] Direct video download: ${filename} (${sizeMB}MB)`);
    window.open(driveItem.downloadUrl, "_blank");
    UI.toast({ kind: "success", title: "Video download started", message: DIRECT_DOWNLOAD_TOAST });
    return;
  }

  // Tier 2: Use download.aspx with the file path from URL (cookie-based, most reliable)
  const urlParams = new URLSearchParams(window.location.search);
  const filePath = urlParams.get("id");
  if (filePath) {
    const siteMatch = window.location.pathname.match(/^(\/personal\/[^/]+|\/sites\/[^/]+)/);
    const siteBase = siteMatch ? siteMatch[0] : "";
    const downloadUrl = `https://${window.location.hostname}${siteBase}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(filePath)}`;
    console.log("[Teams Chat Extractor] Video download via download.aspx");
    window.open(downloadUrl, "_blank");
    UI.toast({ kind: "success", title: "Video download started", message: DIRECT_DOWNLOAD_TOAST });
    return;
  }

  // Tier 3: Discover drive item from performance entries, then fetch download URL
  if (driveItem && driveItem.apiBase) {
    const busy = UI.toast({ kind: "progress", message: "Looking up the video download link…" });
    // Ask page world to fetch the download URL via CustomEvent
    document.dispatchEvent(new CustomEvent("tceRequestVideoDownloadUrl", { detail: { apiBase: driveItem.apiBase } }));
    const waitResult = await new Promise<{ downloadUrl?: string } | null>((resolve) => {
      const handler = (e: Event) => {
        document.removeEventListener("tceVideoDownloadUrlReady", handler);
        resolve((e as CustomEvent<{ downloadUrl?: string } | null>).detail);
      };
      document.addEventListener("tceVideoDownloadUrlReady", handler);
      setTimeout(() => {
        document.removeEventListener("tceVideoDownloadUrlReady", handler);
        resolve(null);
      }, 5000);
    });
    busy.close();
    if (waitResult && waitResult.downloadUrl) {
      window.open(waitResult.downloadUrl, "_blank");
      UI.toast({ kind: "success", title: "Video download started", message: DIRECT_DOWNLOAD_TOAST });
      return;
    }
  }

  // Tier 4: Fall back to MSE capture panel
  console.log("[Teams Chat Extractor] No direct download available, opening capture panel");
  setupVideoDownloadPanel();
};

// === VIDEO DOWNLOAD PANEL ===
const VIDEO_PANEL_ID = "tce-video-panel";

const setupVideoDownloadPanel = (): void => {
  const UI = getTceUI();
  const existing = document.getElementById(VIDEO_PANEL_ID);
  if (existing) {
    UI.applyTheme(UI.getStack());
    existing.querySelector<HTMLButtonElement>("button:not([disabled])")?.focus();
    return;
  }

  const video = document.querySelector("video");
  if (!video) {
    UI.toast({
      kind: "error",
      title: "No video found",
      message: "Open the recording so the player is on screen, then try again."
    });
    return;
  }

  const totalDuration = video.duration || 0;
  // Estimate expected segments (roughly 2 seconds per segment)
  const expectedSegments = Math.ceil(totalDuration / 2);

  const videoCountEl = UI.h("span", { text: "0" });
  const audioCountEl = UI.h("span", { text: "0" });
  const durationEl = UI.h("span", { text: expectedSegments ? `0 / ${expectedSegments}` : "0" });
  const progress = UI.progressBar({ label: "Capture progress", value: 0, max: 100 });
  const status = makeStatus("Start capture to play the video at high speed and collect its segments.");

  const captureBtn = UI.button({
    label: "Start capture",
    icon: "play",
    variant: "primary",
    className: "tce-btn--grow",
    title: "Best for DRM content - captures decrypted video at 16x speed"
  });
  const stopBtn = UI.button({ label: "Stop", icon: "stop", variant: "secondary", disabled: true });
  const combinedBtn = UI.button({
    label: "Save combined",
    icon: "download",
    variant: "primary",
    className: "tce-btn--grow",
    disabled: true,
    title: "Save video and audio merged into a single MP4"
  });
  const downloadBtn = UI.button({
    label: "Save separately",
    variant: "secondary",
    className: "tce-btn--grow",
    disabled: true,
    title: "Save video and audio as two files"
  });
  const directBtn = UI.button({ label: "Try direct download (non-DRM only)", variant: "subtle", className: "tce-btn--small" });
  const mergeSlot = UI.h("div");

  let isCapturing = false;

  // Segment updates from the injected script
  const updateHandler = (e: Event) => {
    const { videoCount, audioCount, videoPending, audioPending } = (e as CustomEvent<SegmentUpdateDetail>).detail;
    videoCountEl.textContent = videoPending > 0 ? `${videoCount} (+${videoPending})` : String(videoCount);
    audioCountEl.textContent = audioPending > 0 ? `${audioCount} (+${audioPending})` : String(audioCount);

    // Show segment-based progress (more reliable than time)
    const capturedCount = videoCount || 0;
    durationEl.textContent = `${capturedCount} / ${expectedSegments}`;

    // Enable download if we have segments
    if (videoCount > 0 && !isCapturing) {
      downloadBtn.disabled = false;
      combinedBtn.disabled = false;
    }
  };
  window.addEventListener("teamsVideoSegmentUpdate", updateHandler);

  const panel = UI.createPanel({
    id: VIDEO_PANEL_ID,
    title: "Download video",
    initialFocus: captureBtn,
    onClose: () => {
      if (isCapturing) void sendVideoCommand("stopCapture");
      isCapturing = false;
      window.removeEventListener("teamsVideoSegmentUpdate", updateHandler);
    }
  });

  panel.body.append(
    UI.h("p", {
      text: "Direct download isn’t available for this recording, so it will be captured while it plays at high speed. Keep this tab in the foreground."
    }),
    UI.h("dl", { class: "tce-stats" }, [
      ...statRow("Video segments", videoCountEl),
      ...statRow("Audio segments", audioCountEl),
      ...statRow("Captured", durationEl),
      ...statRow("Length", UI.h("span", { text: formatDuration(totalDuration) }))
    ]),
    progress.el,
    status.el,
    UI.h("div", { class: "tce-row" }, [captureBtn, stopBtn]),
    UI.h("div", { class: "tce-label", text: "Save" }),
    UI.h("div", { class: "tce-row" }, [combinedBtn, downloadBtn]),
    mergeSlot
  );
  panel.footer.append(directBtn);

  // Check if capture is available
  void checkVideoCaptureAvailable().then((available) => {
    if (available) {
      status.set("Ready. Start capture to begin.");
    } else {
      status.set("Waiting for video capture to initialize…");
      // Retry after a short delay
      setTimeout(async () => {
        if (await checkVideoCaptureAvailable()) {
          status.set("Ready. Start capture to begin.");
        }
      }, 1000);
    }
  });

  // Start high-speed capture
  captureBtn.addEventListener("click", async () => {
    if (!videoCaptureAvailable) {
      const available = await checkVideoCaptureAvailable();
      if (!available) {
        status.set("Video capture isn’t available. Reload the page and try again.", "error");
        return;
      }
    }

    isCapturing = true;
    captureBtn.disabled = true;
    stopBtn.disabled = false;
    downloadBtn.disabled = true;
    mergeSlot.replaceChildren();

    status.set("Starting capture…");

    // Clear previous capture, then start
    await sendVideoCommand("clear");
    await sendVideoCommand("startCapture", { downloadImmediately: true });

    // Configure video for high-speed playback
    const wasMuted = video.muted;
    const wasTime = video.currentTime;
    const wasRate = video.playbackRate;

    video.muted = true;
    video.currentTime = 0;

    try {
      await video.play();
      // Set playback rate AFTER play starts (some browsers reject high rates before play)
      video.playbackRate = 16; // Start with 16x (most reliable)
      status.set(`Playing at ${video.playbackRate}x speed…`);
    } catch {
      status.set("Click the video’s play button first, then try again.", "warning");
      isCapturing = false;
      captureBtn.disabled = false;
      stopBtn.disabled = true;
      return;
    }

    // Monitor progress
    const progressInterval = setInterval(async () => {
      if (!isCapturing) {
        clearInterval(progressInterval);
        return;
      }

      const currentTime = video.currentTime;
      const pct = (currentTime / totalDuration) * 100;
      progress.set(Math.min(pct, 100), 100);

      const stats = await sendVideoCommand("getStats");
      if (stats) {
        videoCountEl.textContent = String(stats.videoCount || 0);
        audioCountEl.textContent = String(stats.audioCount || 0);
        status.set(`${Math.round(pct)}% · ${stats.videoCount || 0} video, ${stats.audioCount || 0} audio segments`);
      }

      // Check if done
      if (currentTime >= totalDuration - 1 || video.ended) {
        clearInterval(progressInterval);
        video.pause();
        video.muted = wasMuted;
        video.playbackRate = wasRate;
        video.currentTime = wasTime;

        await sendVideoCommand("stopCapture");
        isCapturing = false;
        captureBtn.disabled = false;
        stopBtn.disabled = true;

        const finalStats = await sendVideoCommand("getStats");
        if (finalStats && (finalStats.videoCount ?? 0) > 0) {
          status.set(
            `Capture complete: ${finalStats.videoCount} video + ${finalStats.audioCount} audio segments. Choose how to save.`,
            "success"
          );
          downloadBtn.disabled = false;
          combinedBtn.disabled = false;
          combinedBtn.focus();
        } else {
          status.set("Capture finished but no segments were captured.", "warning");
        }
      }
    }, 500);
  });

  // Stop capture
  stopBtn.addEventListener("click", async () => {
    await sendVideoCommand("stopCapture");
    video.pause();
    isCapturing = false;
    captureBtn.disabled = false;
    stopBtn.disabled = true;

    const stats = await sendVideoCommand("getStats");
    if (stats && (stats.videoCount ?? 0) > 0) {
      status.set(`Stopped. ${stats.videoCount} segments captured. Choose how to save.`);
      downloadBtn.disabled = false;
      combinedBtn.disabled = false;
      combinedBtn.focus();
    } else {
      status.set("Capture stopped.");
      captureBtn.focus();
    }
  });

  // One listener per operation, as in the original.
  const makeProgressHandler = () => (e: Event) => {
    status.set((e as CustomEvent<{ message?: string } | null>).detail?.message || "Processing…");
  };

  // Direct download button
  directBtn.addEventListener("click", async () => {
    status.set("Testing direct API access…");
    const progressHandler = makeProgressHandler();
    document.addEventListener("teamsVideoDownloadProgress", progressHandler);
    const result = await sendVideoCommand("directDownload");
    document.removeEventListener("teamsVideoDownloadProgress", progressHandler);

    if (result) {
      console.log("[Direct Download Result]", result);
      if (result.success) {
        if (result.isDrmProtected) {
          // DRM detected - guide user to MSE capture
          status.set("This video is DRM-protected. Use Start capture instead.", "warning");
        } else {
          status.set(result.message ?? "", "success");
        }
      } else {
        status.set(result.error || result.message || "Direct download failed.", "error");
      }
    } else {
      status.set("No response from the page. Reload and try again.", "error");
    }
  });

  // Save captured files (separate video + audio)
  downloadBtn.addEventListener("click", async () => {
    downloadBtn.disabled = true;
    status.set("Starting download…");
    const progressHandler = makeProgressHandler();
    document.addEventListener("teamsVideoDownloadProgress", progressHandler);

    try {
      // Use the downloadFiles command (handled by videoDownloadOverride)
      const result = await sendVideoCommand("downloadFiles");
      document.removeEventListener("teamsVideoDownloadProgress", progressHandler);

      if (!result) {
        status.set("No response from the page. Reload and try again.", "error");
      } else if (result.error) {
        status.set(result.error, "error");
      } else if (result.success) {
        videoCountEl.textContent = String(result.videoCount);
        audioCountEl.textContent = String(result.audioCount || "N/A");
        progress.set(100, 100);
        status.set("Saved video and audio as separate files.", "success");
        mergeSlot.replaceChildren(
          UI.codeDisclosure(
            "Show manual merge command",
            `ffmpeg -i "${result.title}-video.mp4" -i "${result.title}-audio.mp4" -c copy "${result.title}.mp4"`
          )
        );
      }
    } catch (err) {
      document.removeEventListener("teamsVideoDownloadProgress", progressHandler);
      console.error("[Teams Chat Extractor] Save failed:", err);
      status.set(err instanceof Error ? err.message : String(err), "error");
    }

    downloadBtn.disabled = false;
  });

  // Save combined file (video+audio muxed together)
  combinedBtn.addEventListener("click", async () => {
    combinedBtn.disabled = true;
    downloadBtn.disabled = true;
    status.set("Preparing combined file…");
    const progressHandler = makeProgressHandler();
    document.addEventListener("teamsVideoDownloadProgress", progressHandler);

    try {
      const result = await sendVideoCommand("downloadCombined");
      document.removeEventListener("teamsVideoDownloadProgress", progressHandler);

      if (!result) {
        status.set("No response from the page. Reload and try again.", "error");
      } else if (result.error) {
        status.set(result.error, "error");
      } else if (result.success) {
        progress.set(100, 100);
        status.set(`Downloaded ${result.title}.mp4 (${result.sizeMB} MB)`, "success");
      }
    } catch (err) {
      document.removeEventListener("teamsVideoDownloadProgress", progressHandler);
      console.error("[Teams Chat Extractor] Combined save failed:", err);
      status.set(err instanceof Error ? err.message : String(err), "error");
    }

    combinedBtn.disabled = false;
    downloadBtn.disabled = false;
  });
};
