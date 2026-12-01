/**
 * Page-world helpers, injected with <script src> (web-accessible files built
 * from src/modules/teams/page). Chat helpers only while `teams` is on,
 * transcript/recording helpers only while `sharepoint` is on. The order is the
 * original one; a group enabled later is injected after the others.
 */
import { PAGE_SCRIPTS, pageScriptPath } from "../protocol.ts";
import type { ContentFlags } from "./settings.ts";

type Group = keyof typeof PAGE_SCRIPTS;

/** Injection order and the module each group belongs to. */
const GROUPS: Array<{ group: Group; module: keyof ContentFlags; label: Record<string, string> }> = [
  {
    // Shared panel/toast helpers for page-world scripts (coordinator, manifestDownload)
    group: "sharedUi",
    module: "sharepoint",
    label: { tceUI: "UI helpers", transcriptUtils: "Transcript formatting helpers" }
  },
  {
    group: "chat",
    module: "teams",
    label: { chatFetchOverride: "Fetch override", contextBridge: "Context bridge" }
  },
  {
    group: "transcript",
    module: "sharepoint",
    label: { transcriptAPIFetcher: "Transcript API fetcher", transcriptFetchOverride: "Transcript fetch override" }
  },
  {
    group: "video",
    module: "sharepoint",
    label: {
      videoDownloadOverride: "Video download override",
      "videoDownload/directDownload": "Video direct download",
      "videoDownload/manifestDownload": "Video manifest download",
      "videoDownload/mseCaptureDownload": "Video MSE capture download",
      "videoDownload/captureStreamDownload": "Video capture stream",
      "videoDownload/fmp4ToMp4": "fMP4 to MP4 converter",
      "videoDownload/coordinator": "Video download coordinator"
    }
  },
  { group: "batch", module: "sharepoint", label: { batchTranscriptDownload: "Batch transcript download" } }
];

const injected = new Set<Group>();

const injectScript = (url: string, name: string): void => {
  try {
    const script = document.createElement("script");
    script.async = false;
    script.src = chrome.runtime.getURL(url);
    script.onload = () => {
      console.log(`[Teams Chat Extractor] ${name} injected`);
      script.remove();
    };
    script.onerror = (error) => {
      console.error(`[Teams Chat Extractor] Failed to inject ${name}:`, error);
      script.remove();
    };
    (document.head || document.documentElement).appendChild(script);
  } catch (error) {
    console.error(`[Teams Chat Extractor] Failed to inject ${name}:`, error);
  }
};

/** Inject every not-yet-injected group whose module is on. */
export function injectPageScripts(flags: ContentFlags): void {
  for (const { group, module, label } of GROUPS) {
    if (!flags[module] || injected.has(group)) continue;
    injected.add(group);
    for (const name of PAGE_SCRIPTS[group]) injectScript(pageScriptPath(name), label[name] ?? name);
  }
}
