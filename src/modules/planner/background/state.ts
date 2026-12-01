/**
 * Extraction state shared by the side panel and the toolbar badge.
 * Persisted to `chrome.storage.local.extractionState` like Planner Exporter.
 */
import { plannerMessage, type ExtractionProgress, type ExtractionState } from "../protocol.ts";

let extractionState: ExtractionState = {
  status: "idle",
  progress: null,
  startedAt: null,
  completedAt: null,
  error: null,
  taskCount: 0,
  method: null
};

export function getExtractionState(): ExtractionState {
  return extractionState;
}

export async function updateExtractionState(newState: Partial<ExtractionState>): Promise<void> {
  extractionState = { ...extractionState, ...newState };

  // Persist to storage
  await chrome.storage.local.set({ extractionState });

  // Update badge
  updateBadge(extractionState);

  // Broadcast to any open extension pages (side panel, results)
  chrome.runtime
    .sendMessage(plannerMessage("extractionStateChanged", { state: extractionState }))
    .catch(() => {}); // Ignore if no listeners
}

function setBadge(text: string, color?: string): void {
  void chrome.action.setBadgeText({ text }).catch(() => {});
  if (color) void chrome.action.setBadgeBackgroundColor({ color }).catch(() => {});
}

function updateBadge(state: ExtractionState): void {
  if (state.status === "extracting") {
    const progress = state.progress;
    if (progress?.total && progress?.current !== undefined) {
      const pct = Math.round((progress.current / progress.total) * 100);
      setBadge(`${pct}%`, "#0078d4");
    } else {
      setBadge("...", "#0078d4");
    }
  } else if (state.status === "complete") {
    setBadge("✓", "#107c10");
    // Clear badge after 5 seconds
    setTimeout(() => setBadge(""), 5000);
  } else if (state.status === "error") {
    setBadge("!", "#d13438");
    // Clear badge after 5 seconds
    setTimeout(() => setBadge(""), 5000);
  } else {
    setBadge("");
  }
}

/** Restore state on service-worker start. */
export function restoreExtractionState(): void {
  chrome.storage.local.get("extractionState", (result) => {
    const stored = result.extractionState as ExtractionState | undefined;
    if (stored) {
      extractionState = stored;
      // If it was extracting when service worker died, mark as error
      if (extractionState.status === "extracting") {
        extractionState.status = "error";
        extractionState.error = "Extraction interrupted";
      }
    }
  });
}

export function sendProgressToTab(tabId: number | undefined, progress: ExtractionProgress): void {
  // Update extraction state with progress
  void updateExtractionState({ progress });

  if (!tabId) return;
  chrome.tabs.sendMessage(tabId, plannerMessage("extractionProgress", { progress })).catch(() => {}); // Ignore if tab closed
}
