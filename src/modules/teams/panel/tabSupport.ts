/**
 * Helpers shared by the Teams and SharePoint side-panel tools (both talk to
 * the one Teams Chat Exporter content bundle).
 *
 * Ported from the toolbar popup: URL classification, the one-time startup
 * retry on already-open teams.cloud.microsoft tabs, the focus-safe region
 * renderer, and the "poll only while shown" loop.
 */
import type { PanelContext } from "../../../sidepanel/types.ts";
import { TEAMS_CONTENT_CSS, TEAMS_CONTENT_JS } from "../protocol.ts";

export type Site = "loading" | "teams" | "stream" | "other";

export function classifyUrl(url: string | undefined): { site: Exclude<Site, "loading">; isTeamsCloud: boolean } {
  try {
    const { protocol, hostname } = new URL(url ?? "");
    if (protocol !== "https:" && protocol !== "http:") return { site: "other", isTeamsCloud: false };
    const isTeamsCloud = hostname === "teams.cloud.microsoft";
    if (isTeamsCloud || hostname === "teams.microsoft.com" || hostname.endsWith(".teams.microsoft.com")) {
      return { site: "teams", isTeamsCloud };
    }
    if (hostname === "sharepoint.com" || hostname.endsWith(".sharepoint.com") || (url ?? "").includes("stream.aspx")) {
      return { site: "stream", isTeamsCloud: false };
    }
  } catch {
    return { site: "other", isTeamsCloud: false };
  }
  return { site: "other", isTeamsCloud: false };
}

/**
 * Teams on teams.cloud.microsoft can be open from before the extension was
 * installed or reloaded. Like the popup, inject the content script (and its
 * CSS) once per tab when it does not answer, then let the caller probe again.
 */
const recoveryAttempts = new Set<number>();

export function shouldReconnect(tabId: number, isTeamsCloud: boolean): boolean {
  return isTeamsCloud && !recoveryAttempts.has(tabId);
}

export async function reconnectTab(tabId: number): Promise<void> {
  recoveryAttempts.add(tabId);
  const target = { tabId };
  try {
    await chrome.scripting.executeScript({ target, files: [TEAMS_CONTENT_JS] });
    await chrome.scripting.insertCSS({ target, files: [TEAMS_CONTENT_CSS] });
  } catch (error) {
    console.warn("Teams tab could not be reconnected:", error instanceof Error ? error.message : error);
  }
}

// ---------------------------------------------------------------------------
// Focus-safe rendering
// ---------------------------------------------------------------------------

/**
 * Renders named regions only when their data snapshot changes, and never
 * repaints a region that currently holds keyboard focus during a periodic
 * refresh (the snapshot stays stale so the next refresh picks it up).
 */
export class RegionRenderer {
  private snapshots = new Map<string, string>();

  render<T>(name: string, container: HTMLElement | null, data: T, paint: (data: T) => void, force = false): void {
    const snap = JSON.stringify(data);
    if (this.snapshots.get(name) === snap) return;
    if (!force && container && container.matches(":focus-within")) return;
    this.snapshots.set(name, snap);
    paint(data);
  }

  reset(): void {
    this.snapshots.clear();
  }
}

/** aria-disabled keeps the button focusable (no focus loss, hint stays reachable). */
export function setDisabled(button: HTMLElement, disabled: boolean): void {
  if (disabled) button.setAttribute("aria-disabled", "true");
  else button.removeAttribute("aria-disabled");
}

export function isDisabled(button: HTMLElement): boolean {
  return button.getAttribute("aria-disabled") === "true";
}

export function setBusy(button: HTMLElement, busy: boolean): void {
  if (busy) button.setAttribute("aria-busy", "true");
  else button.removeAttribute("aria-busy");
}

export type StatusTone = "info" | "success" | "warning" | "error";

export function setStatus(element: HTMLElement, text: string, tone: StatusTone = "info"): void {
  element.dataset.tone = tone;
  element.textContent = text;
  element.hidden = !text;
}

/** A tab's reply that is missing or reports failure. */
export function ackFailed(reply: { ok: boolean; response?: unknown }): boolean {
  if (!reply.ok) return true;
  const response = reply.response as { success?: boolean; status?: string; error?: unknown } | null | undefined;
  return !response || response.success === false || response.status === "error" || !!response.error;
}

export function unreachableMessage(reply: { ok: boolean; response?: unknown }): string {
  const response = reply.ok ? (reply.response as { error?: unknown } | null | undefined) : undefined;
  return response && typeof response.error === "string" && response.error
    ? response.error
    : "The page didn't respond. Reload the Teams tab and try again.";
}

export function element<T extends HTMLElement = HTMLElement>(id: string): T {
  const found = document.getElementById(id);
  if (!found) throw new Error(`Panel element #${id} is missing.`);
  return found as T;
}

// ---------------------------------------------------------------------------
// Polling while a tool is shown
// ---------------------------------------------------------------------------

/**
 * Calls `poll` every `intervalMs` while one of `toolIds` is the tool shown,
 * immediately when it is opened, and when the active tab changes. Overlapping
 * polls are skipped.
 */
export function pollWhileShown(
  context: PanelContext,
  toolIds: string[],
  poll: (reason: "open" | "tick" | "tab") => Promise<void>,
  intervalMs = 2000
): { start(): void; stop(): void } {
  let timer: number | undefined;
  let running = false;
  let rerun: "open" | "tab" | null = null;
  const shown = () => toolIds.includes(context.currentTool() ?? "");
  const run = async (reason: "open" | "tick" | "tab"): Promise<void> => {
    if (!shown()) return;
    if (running) {
      // A tab switch or reopen during a poll must not be lost.
      if (reason !== "tick") rerun = reason;
      return;
    }
    running = true;
    try {
      await poll(reason);
    } catch (error) {
      console.error(error);
    } finally {
      running = false;
    }
    if (rerun) {
      const next = rerun;
      rerun = null;
      await run(next);
    }
  };
  context.onActiveTabChanged(() => {
    if (shown()) void run("tab");
  });
  return {
    start() {
      window.clearInterval(timer);
      void run("open");
      timer = window.setInterval(() => {
        if (!shown()) {
          window.clearInterval(timer);
          timer = undefined;
          return;
        }
        void run("tick");
      }, intervalMs);
    },
    stop() {
      window.clearInterval(timer);
      timer = undefined;
    }
  };
}

/** Saves text as a file from the panel. */
export function saveFile(content: string, filename: string, type: string): void {
  const blob = new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}
