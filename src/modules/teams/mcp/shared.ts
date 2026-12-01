/**
 * Extension-side helpers for the Teams and SharePoint MCP handlers: tab
 * selection, asking a tab's content scripts, input checks and size limits.
 * No zod here (background bundle).
 */
import { MAX_NATIVE_PAYLOAD } from "../../../core/mcp.ts";
import type { ModuleMessage } from "../../../core/messages.ts";
import { sendToTab } from "../../../shared/chrome.ts";

/** Budget for a tool's data, leaving room for the envelope around it. */
export const RESULT_BUDGET_BYTES = MAX_NATIVE_PAYLOAD - 64 * 1024;

const encoder = new TextEncoder();
export const jsonBytes = (value: unknown): number => encoder.encode(JSON.stringify(value) ?? "").length;

/**
 * Keeps items from the start of `items` while the JSON stays within `budget`
 * bytes. Always returns at least one item if there is one (a single item over
 * budget is the caller's problem to shorten).
 */
export function takeWithinBudget<T>(items: readonly T[], budget = RESULT_BUDGET_BYTES): { items: T[]; truncated: boolean } {
  const out: T[] = [];
  let used = 2;
  for (const item of items) {
    const size = jsonBytes(item) + 1;
    if (out.length && used + size > budget) return { items: out, truncated: true };
    out.push(item);
    used += size;
  }
  return { items: out, truncated: false };
}

/** Longest slice of `text` from `offset` that fits in `budget` UTF-8 bytes (as a JSON string). */
export function sliceWithinBudget(text: string, offset: number, budget = RESULT_BUDGET_BYTES): string {
  let end = Math.min(text.length, offset + budget);
  while (end > offset && jsonBytes(text.slice(offset, end)) > budget) {
    end = offset + Math.floor((end - offset) * 0.9);
  }
  return text.slice(offset, end);
}

// ---------------------------------------------------------------------------
// Input
// ---------------------------------------------------------------------------

export function optionalInt(
  input: Record<string, unknown>,
  name: string,
  { min, max, fallback }: { min: number; max: number; fallback?: number }
): number | undefined {
  const value = input[name];
  if (value === undefined || value === null) return fallback;
  if (typeof value !== "number" || !Number.isInteger(value) || value < min || value > max) {
    throw new Error(`${name} must be a whole number from ${min} to ${max}.`);
  }
  return value;
}

export function optionalTabId(input: Record<string, unknown>): number | undefined {
  return optionalInt(input, "tabId", { min: 0, max: Number.MAX_SAFE_INTEGER });
}

// ---------------------------------------------------------------------------
// Tabs
// ---------------------------------------------------------------------------

export interface TabSummary {
  tabId: number;
  title: string;
  url: string;
  active: boolean;
}

export const tabSummary = (tab: chrome.tabs.Tab): TabSummary => ({
  tabId: tab.id ?? -1,
  title: tab.title ?? "",
  url: tab.url ?? "",
  active: !!tab.active
});

export async function matchingTabs(matches: (url: string | undefined) => boolean): Promise<chrome.tabs.Tab[]> {
  const tabs = await chrome.tabs.query({});
  return tabs.filter((tab) => tab.id !== undefined && matches(tab.url));
}

/**
 * The tab a tool works on: `tabId` when given (must match); otherwise the
 * active tab of the last-focused window if it matches, else the most
 * recently used matching tab.
 */
export async function resolveTab(
  tabId: number | undefined,
  matches: (url: string | undefined) => boolean,
  kind: string
): Promise<chrome.tabs.Tab> {
  if (tabId !== undefined) {
    let tab: chrome.tabs.Tab;
    try {
      tab = await chrome.tabs.get(tabId);
    } catch {
      throw new Error(`There is no tab ${tabId}.`);
    }
    if (!matches(tab.url)) throw new Error(`Tab ${tabId} is not a ${kind} tab.`);
    return tab;
  }
  const [active] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  if (active?.id !== undefined && matches(active.url)) return active;
  const candidates = await matchingTabs(matches);
  if (!candidates.length) throw new Error(`No ${kind} tab is open. Open one in Chrome and try again.`);
  candidates.sort((a, b) => (b.lastAccessed ?? 0) - (a.lastAccessed ?? 0));
  return candidates[0];
}

/**
 * Sends to every frame of the tab and resolves to the first answer (the
 * content script's frame gating makes the frame with the data answer
 * first). Throws a readable error when no frame answers.
 */
export async function askTab<T>(tab: chrome.tabs.Tab, message: ModuleMessage, timeoutMs: number, what: string): Promise<T> {
  const reply = await sendToTab<T>(tab.id!, message, { timeoutMs });
  if (reply.ok) {
    if (reply.response === undefined) throw new Error(`The page did not answer ${what}. Reload the tab and try again.`);
    return reply.response;
  }
  if (reply.error === "timeout") throw new Error(`The page did not answer ${what} in time. Reload the tab and try again.`);
  throw new Error(
    `The extension is not running in tab ${tab.id} (${reply.error}). Reload the tab, and check that the module is on in Settings → Modules.`
  );
}
