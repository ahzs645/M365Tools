/**
 * Window globals used by the Teams page-world (MAIN) scripts in this folder.
 * They are the contract between those scripts (each injected separately with
 * <script src>, in order) and with the content script's page bridge.
 *
 * `__tceUI` and `__tceTranscript` are declared as globalThis vars in
 * ../lib/tceUI.ts and ../lib/transcriptUtils.ts.
 *
 * Content-script injection flags (`__tceUIInjected`, `__teamsContextBridgeInjected`,
 * `__teamsAPIFetcherInjected`, `__teamsTranscriptOverrideInjected`,
 * `__teamsVideoOverrideInjected`, `__teamsBatchTranscriptInjected`) live in the
 * isolated world and are not declared here, except `__teamsChatOverrideInjectedEarly`,
 * which both worlds set.
 */
import type {
  CapturedTranscriptContent,
  Fmp4ToMp4,
  ManifestInitSegments,
  SharePointTokenEntry,
  SimpleMP4Muxer,
  TeamsTranscriptUtils,
  TeamsVideoCapture,
  TranscriptAPIEntry,
  VideoCryptoCapture,
  VideoDownloadCoordinator,
  VideoDownloadModule,
  VideoDriveItem
} from "./types.ts";

declare global {
  interface Window {
    // chatFetchOverride
    __teamsExtractorMessageApiCache?: unknown[];
    /** Set by the content script while an extraction runs. */
    __teamsExtractorActive?: boolean;
    __teamsChatOverrideInjected?: boolean;
    __teamsChatOverrideInjectedEarly?: boolean;
    __teamsCurrentConversationId?: string | null;
    __teamsAuthToken?: string | null;

    // contextBridge (#teams-extractor-context-bridge, event "teams-extractor-update-bridge")
    __lastBridgeChat?: string | null;
    __teamsExtractorUpdateBridge?: () => {
      token: string | null;
      conversationId: string | null;
      activeChatName: string | null;
      timestamp: number;
    } | null;

    // transcriptAPIFetcher
    __videoCryptoCapture?: VideoCryptoCapture;
    __transcriptAPIData?: Record<string, TranscriptAPIEntry>;
    __sharePointTokens?: Record<string, SharePointTokenEntry>;
    __capturedTranscriptContent?: Record<string, CapturedTranscriptContent>;
    __videoDriveItem?: VideoDriveItem;

    // transcriptFetchOverride
    __teamsTranscriptUtils?: TeamsTranscriptUtils;

    // videoDownloadOverride
    __teamsVideoCapture?: TeamsVideoCapture;

    // mp4muxer
    MP4Muxer?: SimpleMP4Muxer;

    // videoDownload/*
    __videoDownloadModules?: Record<string, VideoDownloadModule>;
    __videoDownloadCoordinator?: VideoDownloadCoordinator;
    __manifestInitSegments?: ManifestInitSegments;
    __fmp4ToMp4?: Fmp4ToMp4;
  }

  interface XMLHttpRequest {
    /** chatFetchOverride: URL passed to open(). */
    __teamsChatApiUrl?: string | URL;
    /** videoDownloadOverride: URL passed to open(). */
    __teamsVideoUrl?: string | URL;
  }

  interface SourceBuffer {
    /** videoDownloadOverride: MIME type passed to MediaSource.addSourceBuffer(). */
    _mseTrackType?: string;
  }

  interface HTMLMediaElement {
    /** Firefox-only fallback used by captureStreamDownload. */
    mozCaptureStream?(frameRate?: number): MediaStream;
    captureStream?(frameRate?: number): MediaStream;
  }
}

export {};
