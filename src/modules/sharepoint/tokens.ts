/**
 * SharePoint Authorization headers captured by the background (webRequest),
 * kept in memory and mirrored to chrome.storage.local (`sharePointTokens`)
 * for content scripts. Token values never leave the extension through MCP.
 */
import { SHAREPOINT_TOKENS_STORAGE_KEY, type SharePointTokenMap } from "../teams/protocol.ts";

/** { hostname: { token, capturedAt, host } } */
export const spTokens: SharePointTokenMap = {};

export function rememberToken(host: string, token: string): void {
  spTokens[host] = { token, capturedAt: Date.now(), host };
  void chrome.storage.local.set({ [SHAREPOINT_TOKENS_STORAGE_KEY]: spTokens });
}

/** Captured tokens: storage merged with memory (memory is more recent). */
export async function capturedTokens(): Promise<SharePointTokenMap> {
  const result = await chrome.storage.local.get([SHAREPOINT_TOKENS_STORAGE_KEY]);
  const stored = (result[SHAREPOINT_TOKENS_STORAGE_KEY] || {}) as SharePointTokenMap;
  return { ...stored, ...spTokens };
}

/** How long the content script treats a captured token as usable. */
export const TOKEN_FRESH_MS = 30 * 60 * 1000;
