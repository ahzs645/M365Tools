/**
 * Extension-only messaging helpers shared by the side panel, module pages and
 * content scripts.
 */
import type { ModuleMessage, ShellMessage } from "../core/messages.ts";
import type { KeyValueStore } from "../core/platform.ts";

export type TabReply<T> = { ok: true; response: T } | { ok: false; error: string };

/** Sends to the background. Rejects only if the extension context is gone. */
export function sendToBackground<T = unknown>(message: ModuleMessage | ShellMessage): Promise<T> {
  return chrome.runtime.sendMessage(message) as Promise<T>;
}

/**
 * Sends to a tab's content scripts. Never rejects and never hangs: resolves to
 * `{ ok: false, error }` when the tab has no listener or does not answer in time.
 */
export function sendToTab<T = unknown>(
  tabId: number,
  message: ModuleMessage,
  options: { frameId?: number; timeoutMs?: number } = {}
): Promise<TabReply<T>> {
  const { timeoutMs = 4000, frameId } = options;
  return new Promise((resolve) => {
    let settled = false;
    const done = (result: TabReply<T>) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(result);
    };
    const timer = setTimeout(() => done({ ok: false, error: "timeout" }), timeoutMs);
    try {
      const callback = (response: T) => {
        const error = chrome.runtime.lastError;
        if (error) done({ ok: false, error: error.message || "unreachable" });
        else done({ ok: true, response });
      };
      if (frameId === undefined) chrome.tabs.sendMessage(tabId, message, callback);
      else chrome.tabs.sendMessage(tabId, message, { frameId }, callback);
    } catch (error) {
      done({ ok: false, error: error instanceof Error ? error.message : String(error) });
    }
  });
}

export async function getActiveTab(): Promise<chrome.tabs.Tab | undefined> {
  const [tab] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  return tab;
}

export function chromeStore(area: chrome.storage.StorageArea): KeyValueStore {
  return {
    async get<T>(key: string): Promise<T | undefined> {
      const stored = await area.get(key);
      return stored[key] as T | undefined;
    },
    async set(key, value) {
      await area.set({ [key]: value });
    },
    async remove(keys) {
      await area.remove(keys);
    }
  };
}

/** URL of a built extension page, e.g. `pageUrl("teams", "results")`. */
export function pageUrl(module: string, page: string, query?: Record<string, string>): string {
  const url = new URL(chrome.runtime.getURL(`src/modules/${module}/pages/${page}/index.html`));
  for (const [key, value] of Object.entries(query ?? {})) url.searchParams.set(key, value);
  return url.href;
}

/** True when `sender` is the given extension page (path relative to the extension root). */
export function isFromExtensionPage(sender: chrome.runtime.MessageSender, path: string): boolean {
  if (sender.id !== chrome.runtime.id || !sender.url) return false;
  return sender.url.split(/[?#]/)[0] === chrome.runtime.getURL(path);
}
