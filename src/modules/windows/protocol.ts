import { MAX_NATIVE_PAYLOAD } from "../../core/mcp.ts";

export const PORT = "windows-review";
export const SESSION_MS = 15 * 60_000;
export const LIFETIME = 60_000;
export const MAX_IMAGE = MAX_NATIVE_PAYLOAD - 4096;

export function eligible(tab?: chrome.tabs.Tab): tab is chrome.tabs.Tab & { id: number; url: string } {
  if (!tab?.url || tab.id === undefined || tab.id < 0 || tab.incognito || tab.pendingUrl) return false;
  try {
    const url = new URL(tab.url);
    return url.protocol === "https:" && url.origin === "https://windows.cloud.microsoft"
      && !url.username && !url.password;
  } catch {
    return false;
  }
}

export function imageResult(data: unknown) {
  if (typeof data !== "string" || data.length > MAX_IMAGE || data.length % 4 ||
      !data.startsWith("/9j/") || !/^[A-Za-z0-9+/]+={0,2}$/.test(data)) {
    throw new Error("Invalid or oversized Windows App image.");
  }
  return { content: [{ type: "image" as const, mimeType: "image/jpeg", data }] };
}
