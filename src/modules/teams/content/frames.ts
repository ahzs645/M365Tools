/**
 * FRAME GATING
 *
 * The content script runs in every frame (all_frames) and the panel messages
 * the whole tab (tabs.sendMessage without a frameId), so every frame gets
 * every message. Actions that create UI must run in exactly one frame:
 *   1. a frame that actually hosts the relevant element (player <video>,
 *      recap meeting picker, chat message list) handles it immediately and
 *      posts a claim to the top frame;
 *   2. otherwise the top frame handles it after a short grace period,
 *      unless a claim arrived meanwhile;
 *   3. every other frame ignores it (returns false so it doesn't hold the
 *      response channel open).
 * "Top frame only" would be wrong for Stream-in-Teams, where the player
 * lives in a SharePoint iframe; "every frame" produced duplicate panels.
 */

export const IS_TOP_FRAME = (() => {
  try {
    return window.top === window;
  } catch {
    return false;
  }
})();

const CLAIM_GRACE_MS = 400;
const recentClaims: Record<string, number> = {};

/** Frame claim posted to the top frame (format unchanged from the original). */
interface FrameClaim {
  __tceFrameClaim: true;
  action: string;
}

const isFrameClaim = (value: unknown): value is FrameClaim =>
  !!value &&
  typeof value === "object" &&
  (value as { __tceFrameClaim?: unknown }).__tceFrameClaim === true &&
  typeof (value as { action?: unknown }).action === "string";

let listening = false;
/** Top frame: record claims from sub-frames. */
export function listenForClaims(): void {
  if (!IS_TOP_FRAME || listening) return;
  listening = true;
  window.addEventListener("message", (e: MessageEvent<unknown>) => {
    if (isFrameClaim(e.data)) recentClaims[e.data.action] = Date.now();
  });
}

const announceClaim = (action: string): void => {
  if (IS_TOP_FRAME) {
    recentClaims[action] = Date.now();
    return;
  }
  try {
    window.top?.postMessage({ __tceFrameClaim: true, action } satisfies FrameClaim, "*");
  } catch {
    // cross-origin top without a window reference: nothing to do
  }
};

/** A real player, not a thumbnail/preview: rendered at a usable size. */
export const hasPlayerVideo = (): boolean =>
  Array.from(document.querySelectorAll("video")).some((v) => v.offsetWidth * v.offsetHeight >= 160 * 90);

export const FRAME_RELEVANCE = {
  downloadVideo: () => hasPlayerVideo(),
  startBatchTranscript: () =>
    !!document.querySelector(
      '[data-testid="intelligent-recap-instance-select-dropdown"], [data-testid="intelligent-recap-call-select-dropdown"], [aria-label="Transcript actions"], [aria-label="Audio recap"]'
    ),
  extractActiveChat: () =>
    !!document.querySelector(
      '[data-tid="message-pane-list-viewport"], [data-tid="message-pane-list-container"], [data-tid="chat-pane-message"], #message-list'
    )
};
export type ClaimAction = keyof typeof FRAME_RELEVANCE;

/**
 * Run `handler` in exactly one frame of the tab (rules above).
 * Returns true if this frame took (or may take) the action.
 */
export function runInOneFrame(action: ClaimAction, handler: () => unknown): boolean {
  let relevant = false;
  try {
    relevant = !!FRAME_RELEVANCE[action]?.();
  } catch {
    // treat as not relevant
  }
  if (relevant) {
    announceClaim(action);
    void handler();
    return true;
  }
  if (!IS_TOP_FRAME) return false;
  const receivedAt = Date.now();
  setTimeout(() => {
    // A frame that claimed this action within ~1s of us receiving it wins.
    if ((recentClaims[action] || 0) > receivedAt - 1000) return;
    void handler();
  }, CLAIM_GRACE_MS);
  return true;
}
