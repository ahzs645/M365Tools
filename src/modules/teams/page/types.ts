/**
 * Shapes of the window globals, DOM bridges and CustomEvent payloads shared by
 * the Teams page-world (MAIN) scripts and the content script.
 * Declared on `Window` in ./globals.d.ts.
 */

// ---------------------------------------------------------------------------
// transcriptAPIFetcher → window.__transcriptAPIData / __sharePointTokens / …
// ---------------------------------------------------------------------------

/** A readcollabobject resource (transcript or recording). Fields are "" when absent. */
export interface TranscriptAPIResource {
  location: string;
  callId?: string;
  startTime?: string;
  endTime?: string;
  organizerId?: string;
  threadId?: string;
  transcriptId?: string;
  itemId?: string;
  driveId?: string;
  duration?: string;
}

/** window.__transcriptAPIData[calendarEventId || threadId || `collab-<ts>`] */
export interface TranscriptAPIEntry {
  calendarEventId: string;
  threadId: string;
  /** ISO timestamp. */
  capturedAt: string;
  /** Keyed by resource type (e.g. "Transcript", "Recording"). */
  resources: Record<string, TranscriptAPIResource>;
}

/** window.__sharePointTokens[host] (also serialised to #transcript-api-data[data-sp-tokens]). */
export interface SharePointTokenEntry {
  token: string;
  capturedAt: number;
  host: string;
}

/** window.__capturedTranscriptContent[`stream-<ts>`] (also #captured-transcript-content[data-transcripts]). */
export interface CapturedTranscriptContent {
  entries?: unknown[];
  rawVtt?: string;
  capturedAt: string;
  source: "cdnmedia" | "cdnmedia-json" | "cdnmedia-vtt";
  entryCount: number;
  url: string;
}

/** window.__videoDriveItem (also #video-drive-data[data-drive-item]). Starts as {}. */
export interface VideoDriveItem {
  driveId?: string;
  itemId?: string;
  siteBase?: string;
  host?: string;
  capturedAt?: number;
  apiBase?: string;
  downloadUrl?: string | null;
  fileName?: string | null;
  fileSize?: number | null;
}

/** window.__videoCryptoCapture: the player's AES-CBC key, captured from crypto.subtle.decrypt. */
export interface VideoCryptoCapture {
  key: CryptoKey | null;
  algo: AesCbcParams | null;
  ready: boolean;
  iv?: Uint8Array;
}

// ---------------------------------------------------------------------------
// transcriptFetchOverride → window.__teamsTranscriptUtils
// ---------------------------------------------------------------------------

/** Normalised transcript entry built by the page scripts. */
export interface PageTranscriptEntry {
  /** HH:MM:SS */
  startOffset: string;
  endOffset: string;
  speakerDisplayName: string;
  speakerId?: string;
  text: string;
  id: string;
}

export interface TeamsTranscriptUtils {
  extractFromDOM(): PageTranscriptEntry[];
  extractFromReactState(): PageTranscriptEntry[] | null;
  resolveNames(entries: PageTranscriptEntry[], roster?: Record<string, string>): PageTranscriptEntry[];
  /** Accepts loosely-typed entries (e.g. raw API JSON) as the original did. */
  buildVttTranscript(entries: unknown): string;
  buildTxtTranscript(entries: unknown): string;
  parseTimestampFromLabel(label: string | null | undefined): string;
  parsePTDuration(pt: unknown): string;
  timestampToSeconds(ts: string): number;
  toSimpleTimestamp(offset: unknown): string;
  storeTranscript(entries: PageTranscriptEntry[] | null | undefined, source: string): boolean;
  ensureHiddenDiv(): HTMLElement;
}

// ---------------------------------------------------------------------------
// batchTranscriptDownload: CustomEvents on document
//   content → page  "teamsBatchTranscriptCommand"  detail { command }
//   page → content  "teamsBatchTranscriptResponse" detail { command, result }
//   page → content  "teamsBatchTranscriptProgress" detail { phase, message, … }
// ---------------------------------------------------------------------------

export type BatchTranscriptCommand = "start" | "inventory" | "cancel" | "status" | "ping";
export type BatchTranscriptResult = Record<string, unknown>;

// ---------------------------------------------------------------------------
// videoDownloadOverride → window.__teamsVideoCapture
//   content → page  "teamsVideoCommand"  detail { command, data }
//   page → content  "teamsVideoResponse" detail { command, result }
//   page → content  "teamsVideoDownloadProgress" detail { message }
//   page → content  "teamsVideoReady" detail { version }
//   page (window)   "teamsVideoSegmentUpdate" detail { videoCount, … }
// ---------------------------------------------------------------------------

export interface TeamsVideoCaptureStats {
  videoCount: number;
  audioCount: number;
  videoPending: number;
  audioPending: number;
  maxTime: number;
  errors: number;
  isCapturing: boolean;
  mseVideoCount: number;
  mseAudioCount: number;
  hasVideoInit: boolean;
  hasAudioInit: boolean;
  fetchVideoCount: number;
  fetchAudioCount: number;
  hasVideoToken: boolean;
  hasAudioToken: boolean;
  hasVideoTemplate: boolean;
  hasAudioTemplate: boolean;
}

export interface VideoCaptureBlobs {
  videoBlob: Blob | null;
  audioBlob: Blob | null;
  videoCount: number;
  audioCount: number;
  source: string;
  hasMseInit: boolean;
}

export interface MseRaw {
  videoInit: ArrayBuffer | null;
  videoSegments: ArrayBuffer[];
  audioInit: ArrayBuffer | null;
  audioSegments: ArrayBuffer[];
}

export interface TeamsVideoCapture {
  startCapture(downloadImmediately?: boolean): boolean;
  stopCapture(): { videoCount: number; audioCount: number };
  isCapturing(): boolean;
  setMseCapturing(on: unknown): boolean;
  isMseCapturing(): boolean;
  getMseUsage(): { bytes: number; cap: number };
  getMseRaw(): MseRaw;
  getStats(): TeamsVideoCaptureStats;
  getTokens(): { videoToken: string | null; audioToken: string | null; videoTemplate: string | null; audioTemplate: string | null };
  waitForPending(timeoutMs?: number): Promise<boolean>;
  highSpeedCapture(
    video: HTMLVideoElement | null | undefined,
    onProgress?: (current: number, duration: number, message: string) => void
  ): Promise<{ videoCount: number; audioCount: number; duration: number }>;
  getBlobs(): VideoCaptureBlobs;
  clear(): void;
  debug(): void;
}

// ---------------------------------------------------------------------------
// MP4 helpers
// ---------------------------------------------------------------------------

export interface BoxRef {
  offset: number;
  size: number;
}

/** window.MP4Muxer (mp4muxer.js). */
export interface SimpleMP4Muxer {
  mux(videoInit: ArrayBuffer | null | undefined, videoSegments: ArrayBuffer[], audioInit: ArrayBuffer | null | undefined, audioSegments: ArrayBuffer[]): ArrayBuffer | null;
  muxSimple(videoInit: ArrayBuffer, videoSegments: ArrayBuffer[], audioInit: ArrayBuffer | null | undefined, audioSegments: ArrayBuffer[]): ArrayBuffer | null;
  findBox(data: Uint8Array, type: string, start?: number, end?: number | null): BoxRef | null;
  findAllBoxes(data: Uint8Array, type: string, start?: number, end?: number | null): BoxRef[];
}

/** window.__fmp4ToMp4 (videoDownload/fmp4ToMp4.js). */
export interface Fmp4ToMp4 {
  convert(fmp4Data: Uint8Array, timescale: number, segmentDurationMs: number): Uint8Array;
  convertAndMerge(videoData: Uint8Array, videoTimescale: number, audioData: Uint8Array, audioTimescale: number, segmentDurationMs: number): Uint8Array;
}

/** window.__manifestInitSegments (videoDownload/manifestDownload.js). */
export interface ManifestInitSegments {
  videoInit: ArrayBuffer | null;
  audioInit: ArrayBuffer | null;
}

// ---------------------------------------------------------------------------
// videoDownload/* → window.__videoDownloadModules / __videoDownloadCoordinator
//   content → page  "tceVideoDownloadCommand"  detail { command, data }
//   page → content  "tceVideoDownloadResponse" detail { command, result }
//   page → content  "tceVideoDownloadProgress" detail VideoDownloadProgress
//   content → page  #tce-video-cmd[data-command|data-method|data-timestamp] (polled every 500 ms)
// ---------------------------------------------------------------------------

export interface VideoDownloadProgress {
  stage?: string;
  message?: string;
  percent?: number;
  method?: string;
  [key: string]: unknown;
}

export type VideoProgressCallback = (progress: VideoDownloadProgress) => void;

export interface VideoDownloadResult {
  success: boolean;
  error?: string;
  method?: string;
  [key: string]: unknown;
}

export interface VideoDownloadModule {
  name: string;
  label: string;
  description?: string;
  isAvailable(): boolean;
  download(onProgress?: VideoProgressCallback, options?: Record<string, unknown>): Promise<VideoDownloadResult>;
  stop?(): void;
  getStatus?(): unknown;
  getDownloadUrl?(): Promise<{ downloadUrl: string | null; fileName?: string; fileSize?: number } | null>;
  [key: string]: unknown;
}

export interface AvailableVideoModule {
  name: string;
  label: string;
  description?: string;
  available: boolean;
}

export interface VideoDownloadCoordinator {
  getModules(): Record<string, VideoDownloadModule>;
  getAvailableModules(): AvailableVideoModule[];
  download(onProgress?: VideoProgressCallback, preferredMethod?: string): Promise<VideoDownloadResult>;
  stop(): void;
  METHOD_PRIORITY: string[];
}
