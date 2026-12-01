/**
 * Manifest Download Module
 * Downloads video by fetching encrypted segments in parallel and decrypting them
 * using the captured AES-CBC key from the player's crypto.subtle.decrypt calls.
 *
 * Flow:
 * 1. Player briefly plays -> crypto.subtle.decrypt is called -> we capture key + IV
 * 2. We discover segment URL templates from performance entries
 * 3. We fetch ALL encrypted segments in parallel (fast, no playback needed)
 * 4. We decrypt each segment with crypto.subtle.decrypt(algo, key, data)
 * 5. Fix timestamps (tfdt baseDecodeTime) so segments are sequential
 * 6. Combine init segments + fixed moof segments -> playable MP4
 *
 * This is the fastest approach for encrypted content:
 * - No full playback needed (just 1-2 seconds to capture the key)
 * - Parallel downloads (~6 concurrent)
 * - Original quality (no re-encoding)
 * - Correct timestamps for full-duration playback
 * Port of TeamsChatExport/videoDownload/manifestDownload.js.
 */
import type { ManifestInitSegments, VideoCryptoCapture, VideoDownloadResult, VideoProgressCallback } from "../types.ts";

interface SegmentTemplates {
  videoTemplate: string;
  audioTemplate: string;
  source: "capture" | "performance";
}

interface SegmentProgress {
  completed: number;
  total: number;
  failed: number;
  label: string;
}

interface SavePanelOptions {
  fileName: string;
  combinedBlob: Blob | null;
  vBlob: Blob;
  aBlob: Blob;
  elapsed: number;
  fixed: number;
}

type BufferLike = ArrayBuffer | ArrayBufferView;

(() => {
  const MODULE_NAME = "manifestDownload";
  const MAX_CONCURRENT = 6;
  const SEGMENT_TIMEOUT = 30000;
  const SEGMENT_FETCH_INTERVAL_MS = 2000; // URL parameter interval
  let ACTUAL_SEGMENT_DURATION_MS = 0; // Real content duration per segment (detected at runtime)

  // === Crypto Access ===

  const getCrypto = (): Partial<VideoCryptoCapture> & { ready: boolean } => window.__videoCryptoCapture || { ready: false };
  const hasCryptoKey = (): boolean => getCrypto().ready === true;

  // === Segment Template Discovery ===

  /**
   * Find segment URL templates from multiple sources.
   * Priority: 1) videoDownloadOverride capture, 2) performance entries
   */
  const findSegmentTemplates = (): SegmentTemplates | null => {
    // Source 1: videoDownloadOverride's captured templates
    if (window.__teamsVideoCapture) {
      const tokens = window.__teamsVideoCapture.getTokens?.();
      if (tokens?.videoTemplate && tokens?.audioTemplate) {
        return { videoTemplate: tokens.videoTemplate, audioTemplate: tokens.audioTemplate, source: "capture" };
      }
    }

    // Source 2: Discover from performance entries (most reliable)
    const entries = performance.getEntriesByType("resource") as PerformanceResourceTiming[];
    const segEntries = entries.filter((e) => e.name.includes("segmentTime="));
    if (segEntries.length < 2) return null;

    // Group by URL pattern (ignoring segmentTime value), identify video vs audio by size
    const byPattern: Record<string, { totalSize: number; count: number; url?: string }> = {};
    for (const e of segEntries) {
      try {
        const u = new URL(e.name);
        u.searchParams.set("segmentTime", "X");
        const key = u.toString();
        if (!byPattern[key]) byPattern[key] = { totalSize: 0, count: 0 };
        byPattern[key].count++;
        byPattern[key].totalSize += e.transferSize || 0;
        byPattern[key].url = key;
      } catch {
        /* ignore */
      }
    }

    const patterns = Object.values(byPattern);
    if (patterns.length < 2) return null;

    // Sort by average size descending: largest = video, smallest = audio
    patterns.sort((a, b) => b.totalSize / b.count - a.totalSize / a.count);
    return {
      videoTemplate: patterns[0].url!.replace("segmentTime=X", "segmentTime={TIME}"),
      audioTemplate: patterns[1].url!.replace("segmentTime=X", "segmentTime={TIME}"),
      source: "performance"
    };
  };

  // === Init Segment Capture ===

  const getInitSegments = (): ManifestInitSegments | null => window.__manifestInitSegments || null;

  /**
   * Capture init segments by hooking appendBuffer and triggering a seek.
   */
  const captureInitSegments = (): Promise<ManifestInitSegments | null> => {
    return new Promise((resolve) => {
      let videoInit: ArrayBuffer | null = null,
        audioInit: ArrayBuffer | null = null;
      const origAppend = SourceBuffer.prototype.appendBuffer;

      SourceBuffer.prototype.appendBuffer = function (this: SourceBuffer, data: BufferSource): void {
        const arr = new Uint8Array(data instanceof ArrayBuffer ? data : (data.buffer as ArrayBuffer));
        if (arr.length >= 8) {
          const box = String.fromCharCode(arr[4], arr[5], arr[6], arr[7]);
          const mime = this._mseTrackType || "";
          if (box === "ftyp") {
            if (mime.includes("audio") && !audioInit) audioInit = arr.slice().buffer;
            else if (!videoInit) videoInit = arr.slice().buffer;
          }
        }
        const result = origAppend.call(this, data);
        if (videoInit && audioInit) {
          SourceBuffer.prototype.appendBuffer = origAppend;
          window.__manifestInitSegments = { videoInit, audioInit };
          resolve({ videoInit, audioInit });
        }
        return result;
      };

      // Seek far then back to force player to re-send init segments
      const video = document.querySelector("video");
      if (video) {
        const savedTime = video.currentTime;
        video.currentTime = Math.max(0, video.duration / 2);
        setTimeout(() => {
          video.currentTime = savedTime;
          // Timeout: resolve with whatever we have after 8 seconds
          setTimeout(() => {
            SourceBuffer.prototype.appendBuffer = origAppend;
            if (videoInit || audioInit) {
              window.__manifestInitSegments = { videoInit, audioInit };
              resolve({ videoInit, audioInit });
            } else {
              resolve(null);
            }
          }, 4000);
        }, 2000);
      } else {
        resolve(null);
      }
    });
  };

  const readU32 = (d: Uint8Array, p: number): number => (d[p] << 24) | (d[p + 1] << 16) | (d[p + 2] << 8) | d[p + 3];

  // === Segment Duration Detection ===

  /**
   * Detect the real content duration of a segment by reading tfhd + trun.
   * Returns duration in milliseconds.
   */
  const detectSegmentDuration = (decryptedData: ArrayBuffer, timescale: number): number => {
    const d = new Uint8Array(decryptedData);
    let defaultDur = 0,
      sampleCount = 0;

    for (let i = 0; i < d.length - 16; i++) {
      const bt = String.fromCharCode(d[i + 4], d[i + 5], d[i + 6], d[i + 7]);
      if (bt === "tfhd") {
        const fl = (d[i + 9] << 16) | (d[i + 10] << 8) | d[i + 11];
        let o = i + 16;
        if (fl & 0x1) o += 8;
        if (fl & 0x2) o += 4;
        if (fl & 0x8) defaultDur = readU32(d, o);
      }
      if (bt === "trun") {
        sampleCount = readU32(d, i + 12);
      }
    }

    if (defaultDur > 0 && sampleCount > 0 && timescale > 0) {
      return Math.round(((defaultDur * sampleCount) / timescale) * 1000);
    }
    return 0;
  };

  // === Segment Fetch + Decrypt ===

  const fetchAndDecrypt = async (url: string, cryptoKey: CryptoKey, algo: AesCbcParams): Promise<ArrayBuffer> => {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), SEGMENT_TIMEOUT);
    const resp = await fetch(url, { signal: controller.signal });
    clearTimeout(timeout);
    if (!resp.ok) throw new Error("HTTP " + resp.status);
    const encrypted = await resp.arrayBuffer();
    return crypto.subtle.decrypt({ name: algo.name, iv: (algo.iv || getCrypto().iv) as BufferSource }, cryptoKey, encrypted);
  };

  const fetchAndDecryptRetry = async (url: string, key: CryptoKey, algo: AesCbcParams, retries = 2): Promise<ArrayBuffer | undefined> => {
    for (let attempt = 0; attempt <= retries; attempt++) {
      try {
        return await fetchAndDecrypt(url, key, algo);
      } catch (e) {
        if (attempt === retries) throw e;
        await new Promise((r) => setTimeout(r, 1000 * (attempt + 1)));
      }
    }
    return undefined;
  };

  // === Parallel Download Engine ===

  const downloadAllSegments = async (
    template: string,
    count: number,
    key: CryptoKey,
    algo: AesCbcParams,
    onProgress: ((p: SegmentProgress) => void) | undefined,
    label: string
  ): Promise<Array<ArrayBuffer | undefined>> => {
    const results = new Array<ArrayBuffer | undefined>(count);
    let completed = 0,
      failed = 0;
    const queue = Array.from({ length: count }, (_, i) => i);

    const worker = async () => {
      while (queue.length > 0) {
        const i = queue.shift();
        if (i === undefined) break;
        const segTime = String(i * (ACTUAL_SEGMENT_DURATION_MS || SEGMENT_FETCH_INTERVAL_MS));
        const url = template.replace("{TIME}", segTime).replace("%7BTIME%7D", segTime);
        try {
          results[i] = await fetchAndDecryptRetry(url, key, algo);
          completed++;
        } catch {
          failed++;
          completed++;
        }
        if (onProgress) onProgress({ completed, total: count, failed, label });
      }
    };

    await Promise.all(Array.from({ length: MAX_CONCURRENT }, () => worker()));
    return results;
  };

  // === Timestamp Fixer ===

  /**
   * Find the timescale from the init segment's mdhd box.
   * (Reads `data.buffer` when given a view, ignoring its byteOffset, as the original did.)
   */
  const findTimescale = (data: BufferLike): number => {
    const bytes = new Uint8Array(((data as ArrayBufferView).buffer || data) as ArrayBuffer);
    for (let i = 0; i < Math.min(bytes.length, 2000) - 20; i++) {
      if (bytes[i + 4] === 0x6d && bytes[i + 5] === 0x64 && bytes[i + 6] === 0x68 && bytes[i + 7] === 0x64) {
        // 'mdhd'
        const ver = bytes[i + 8];
        if (ver === 0) return new DataView(bytes.buffer, bytes.byteOffset + i + 20, 4).getUint32(0);
        else return new DataView(bytes.buffer, bytes.byteOffset + i + 28, 4).getUint32(0);
      }
    }
    return 16000; // fallback
  };

  /**
   * Fix fragmented MP4 timestamps so each moof's tfdt.baseDecodeTime is sequential.
   * Without this fix, every segment starts at time 0 and the video appears seconds long.
   *
   * Walks the MP4 box structure, finds each moof > traf > tfdt and trun,
   * calculates correct cumulative timestamps based on sample count * sample duration.
   */
  const fixTimestamps = (data: BufferLike, segmentDurationMs?: number): { data: Uint8Array; fixed: number; finalTime: number } => {
    const backing = ((data as ArrayBufferView).buffer || data) as ArrayBuffer;
    const buf = new DataView(backing);
    const bytes = new Uint8Array(backing);
    const total = bytes.length;
    let pos = 0;
    let currentTime = 0;
    let fixed = 0;

    // Calculate the correct duration per segment in timescale units
    const timescale = findTimescale(data);
    const segDurationTs = Math.round(((segmentDurationMs || ACTUAL_SEGMENT_DURATION_MS || SEGMENT_FETCH_INTERVAL_MS) / 1000) * timescale);

    const readU32 = (p: number) => buf.getUint32(p);
    const writeU32 = (p: number, v: number) => buf.setUint32(p, v);
    const writeU64 = (p: number, v: number) => {
      buf.setUint32(p, Math.floor(v / 0x100000000));
      buf.setUint32(p + 4, v >>> 0);
    };
    const boxType = (p: number) => String.fromCharCode(bytes[p + 4], bytes[p + 5], bytes[p + 6], bytes[p + 7]);

    while (pos < total - 8) {
      const size = readU32(pos);
      if (size < 8) break;
      const type = boxType(pos);

      if (type === "moof") {
        let inner = pos + 8;
        while (inner < pos + size - 8) {
          const iSize = readU32(inner);
          if (iSize < 8) break;
          const iType = boxType(inner);

          if (iType === "traf") {
            let tp = inner + 8;
            const trafEnd = inner + iSize;

            while (tp < trafEnd - 8) {
              const tSize = readU32(tp);
              if (tSize < 8) break;
              const tType = boxType(tp);

              if (tType === "tfdt") {
                const version = bytes[tp + 8];
                if (version === 1) {
                  writeU64(tp + 12, currentTime);
                } else {
                  writeU32(tp + 12, currentTime);
                }
                fixed++;
              }

              tp += tSize;
            }

            // Use the known segment duration (from URL interval) rather than tfhd/trun
            // which can report inflated values
            currentTime += segDurationTs;
          }

          inner += iSize;
        }
      }

      pos += size;
    }

    return { data: bytes, fixed, finalTime: currentTime };
  };

  // === Helpers ===

  const concatBuffers = (buffers: Array<ArrayBuffer | null | undefined>): Uint8Array => {
    const totalLength = buffers.reduce((sum, b) => sum + (b ? b.byteLength || 0 : 0), 0);
    const result = new Uint8Array(totalLength);
    let offset = 0;
    for (const buf of buffers) {
      if (buf) {
        result.set(new Uint8Array(buf), offset);
        offset += buf.byteLength;
      }
    }
    return result;
  };

  const getFileName = (): string => {
    const raw = document.querySelector('h1, h2, [class*="videoTitle"] label')?.textContent || "";
    return window.__tceUI
      ? window.__tceUI.sanitizeFilename(raw, "recording")
      : raw
          // eslint-disable-next-line no-control-regex
          .replace(/[\\/:*?"<>|\u0000-\u001f]/g, " ")
          .replace(/\s+/g, " ")
          .trim() || "recording";
  };

  const triggerDownload = (blob: Blob, filename: string): void => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.style.display = "none";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 120000);
  };

  /**
   * Save panel shown when the download finished (kept separate from download()
   * so it can be exercised in the UI harness).
   */
  const showSavePanel = ({ fileName, combinedBlob, vBlob, aBlob, elapsed, fixed }: SavePanelOptions): void => {
    const vMB = Math.round(vBlob.size / 1024 / 1024);
    const aMB = Math.round(aBlob.size / 1024 / 1024);
    const cName = fileName + ".mp4";
    const vName = fileName + "-video.mp4";
    const aName = fileName + "-audio.mp4";

    // Show save panel (shared panel helper window.__tceUI, same stack and
    // style as the other extension panels).
    const ui = window.__tceUI;
    if (ui) {
      document.getElementById("tce-video-save-panel")?.remove();
      const panel = ui.createPanel({ id: "tce-video-save-panel", title: "Video ready to save", wide: true, focus: false });
      const makeSaveBtn = (label: string, blob: Blob, fn: string, variant: "primary" | "secondary") => {
        const btn = ui.button({ label, icon: "download", variant, className: variant === "primary" ? "tce-btn--grow" : "" });
        btn.addEventListener("click", () => {
          triggerDownload(blob, fn);
          ui.setButtonLabel(btn, "Saving…");
          setTimeout(() => ui.setButtonLabel(btn, label), 3000);
        });
        return btn;
      };
      const row = ui.h("div", { class: "tce-row" });
      if (combinedBlob) {
        const cMB = Math.round(combinedBlob.size / 1024 / 1024);
        panel.body.append(ui.h("p", { text: `Downloaded in ${elapsed}s. Video and audio are combined into one MP4.` }), row);
        row.append(makeSaveBtn(`Save MP4 (${cMB} MB)`, combinedBlob, cName, "primary"));
        panel.footer.append(
          makeSaveBtn(`Video only (${vMB} MB)`, vBlob, vName, "secondary"),
          makeSaveBtn(`Audio only (${aMB} MB)`, aBlob, aName, "secondary")
        );
      } else {
        panel.body.append(ui.h("p", { text: `Downloaded ${fixed} segments in ${elapsed}s. Video and audio are saved as separate files.` }), row);
        row.append(makeSaveBtn(`Save video (${vMB} MB)`, vBlob, vName, "primary"), makeSaveBtn(`Save audio (${aMB} MB)`, aBlob, aName, "secondary"));
        panel.body.append(ui.codeDisclosure("Show manual merge command", `ffmpeg -i "${vName}" -i "${aName}" -c copy "${cName}"`));
      }
    } else {
      // UI helpers missing: don't lose the result, save straight away.
      console.warn("[manifestDownload] UI helpers not loaded; saving directly");
      if (combinedBlob) {
        triggerDownload(combinedBlob, cName);
      } else {
        triggerDownload(vBlob, vName);
        triggerDownload(aBlob, aName);
      }
    }
  };

  // === isAvailable ===

  const isAvailable = (): boolean => {
    return !!(findSegmentTemplates() && hasCryptoKey());
  };

  // === Main Download ===

  const download = async (onProgress?: VideoProgressCallback): Promise<VideoDownloadResult> => {
    const templates = findSegmentTemplates();
    if (!templates) {
      return { success: false, error: "No segment URLs found. Play the video for a few seconds first." };
    }

    const cryptoData = getCrypto();
    if (!cryptoData.ready) {
      return { success: false, error: "No decryption key captured. Play the video for a few seconds first." };
    }
    // ready === true implies key and algo were captured together.
    const key = cryptoData.key as CryptoKey;
    const algo = cryptoData.algo as AesCbcParams;

    const video = document.querySelector("video");
    const duration = video?.duration || 0;
    if (!duration) return { success: false, error: "Cannot determine video duration." };

    const startTime = Date.now();

    // Step 0: Detect real segment content duration from first segment
    if (onProgress) onProgress({ stage: "detect", message: "Detecting segment duration...", percent: 0 });
    let segIntervalMs = SEGMENT_FETCH_INTERVAL_MS; // default: 2000ms
    try {
      const testUrl = templates.videoTemplate.replace("{TIME}", "0").replace("%7BTIME%7D", "0");
      const testDec = await fetchAndDecrypt(testUrl, key, algo);
      const initVideo = getInitSegments()?.videoInit;
      const initTimescale = findTimescale(initVideo ? new Uint8Array(initVideo) : new Uint8Array(0));
      const detectedMs = detectSegmentDuration(testDec, initTimescale || 16000);
      if (detectedMs > 0) {
        segIntervalMs = detectedMs;
        console.log(
          `[manifestDownload] Detected segment duration: ${detectedMs}ms (fetching every ${detectedMs}ms instead of ${SEGMENT_FETCH_INTERVAL_MS}ms)`
        );
      }
    } catch (e) {
      console.warn("[manifestDownload] Could not detect segment duration, using default", e);
    }

    ACTUAL_SEGMENT_DURATION_MS = segIntervalMs;
    const totalSegs = Math.ceil((duration * 1000) / segIntervalMs);

    // Step 1: Capture init segments
    if (onProgress) onProgress({ stage: "init", message: "Capturing init segments...", percent: 0 });
    let initSegs = getInitSegments();
    if (!initSegs || !initSegs.videoInit) {
      initSegs = await captureInitSegments();
      if (!initSegs?.videoInit) {
        return { success: false, error: "Failed to capture init segments. Try seeking in the video first." };
      }
    }

    // Step 2: Download + decrypt video segments
    if (onProgress) onProgress({ stage: "video", message: `Downloading ${totalSegs} video segments...`, percent: 0 });
    const videoSegs = await downloadAllSegments(
      templates.videoTemplate,
      totalSegs,
      key,
      algo,
      (p) => {
        if (onProgress) onProgress({ stage: "video", message: `Video: ${p.completed}/${p.total}`, percent: Math.round((p.completed / p.total) * 50) });
      },
      "Video"
    );

    // Step 3: Download + decrypt audio segments
    if (onProgress) onProgress({ stage: "audio", message: `Downloading ${totalSegs} audio segments...`, percent: 50 });
    const audioSegs = await downloadAllSegments(
      templates.audioTemplate,
      totalSegs,
      key,
      algo,
      (p) => {
        if (onProgress)
          onProgress({ stage: "audio", message: `Audio: ${p.completed}/${p.total}`, percent: 50 + Math.round((p.completed / p.total) * 40) });
      },
      "Audio"
    );

    // Step 4: Combine and fix timestamps
    if (onProgress) onProgress({ stage: "fixing", message: "Fixing timestamps...", percent: 90 });

    const validVideoSegs = videoSegs.filter(Boolean);
    const validAudioSegs = audioSegs.filter(Boolean);

    // Build raw blobs
    const rawVideoData = concatBuffers([initSegs.videoInit, ...validVideoSegs]);
    const rawAudioData = concatBuffers([initSegs.audioInit, ...validAudioSegs]);

    // Fix timestamps
    const fixedVideo = fixTimestamps(rawVideoData, ACTUAL_SEGMENT_DURATION_MS);
    const fixedAudio = fixTimestamps(rawAudioData, ACTUAL_SEGMENT_DURATION_MS);

    // Step 5: Convert fMP4 to standard MP4 (for QuickTime compatibility)
    if (onProgress) onProgress({ stage: "converting", message: "Converting to standard MP4...", percent: 93 });

    const fileName = getFileName();

    let combinedBlob: Blob | null = null;
    if (window.__fmp4ToMp4?.convertAndMerge) {
      try {
        const timescale = findTimescale(fixedVideo.data);
        const audioTimescale = findTimescale(fixedAudio.data);
        if (onProgress) onProgress({ stage: "converting", message: "Combining video + audio into single MP4...", percent: 95 });
        const combined = window.__fmp4ToMp4.convertAndMerge(fixedVideo.data, timescale, fixedAudio.data, audioTimescale, ACTUAL_SEGMENT_DURATION_MS);
        combinedBlob = new Blob([combined as Uint8Array<ArrayBuffer>], { type: "video/mp4" });
        console.log("[manifestDownload] Combined MP4: " + Math.round(combinedBlob.size / 1024 / 1024) + "MB");
      } catch (e) {
        console.warn("[manifestDownload] Combined conversion failed:", (e as Error).message);
      }
    }

    // Fallback: separate files
    const vBlob = new Blob([fixedVideo.data as Uint8Array<ArrayBuffer>], { type: "video/mp4" });
    const aBlob = new Blob([fixedAudio.data as Uint8Array<ArrayBuffer>], { type: "audio/mp4" });
    const elapsed = Math.round((Date.now() - startTime) / 1000);

    showSavePanel({ fileName, combinedBlob, vBlob, aBlob, elapsed, fixed: fixedVideo.fixed });

    if (onProgress) onProgress({ stage: "done", message: "Ready! Click buttons to save.", percent: 100 });

    return {
      success: true,
      method: "manifestDecrypt",
      videoSize: vBlob.size,
      audioSize: aBlob.size,
      segments: totalSegs,
      elapsed,
      fixed: fixedVideo.fixed
    };
  };

  // Expose module
  window.__videoDownloadModules = window.__videoDownloadModules || {};
  window.__videoDownloadModules[MODULE_NAME] = {
    name: MODULE_NAME,
    label: "Fast Download",
    description: "Parallel fetch + decrypt (play video briefly first to capture key)",
    isAvailable,
    download,
    // Expose for debugging
    showSavePanel,
    hasCryptoKey,
    findSegmentTemplates,
    getInitSegments,
    fixTimestamps
  };

  console.log("[Teams Chat Exporter] Video download module loaded: manifestDownload");
})();
