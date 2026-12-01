// Page-world (MAIN) copy of the transcript helpers: installs
// window.__tceTranscript for transcriptAPIFetcher, transcriptFetchOverride and
// batchTranscriptDownload. Like the original classic script, it (re)installs
// unconditionally.
import { installTranscriptUtils } from "../lib/transcriptUtils.ts";

installTranscriptUtils();
