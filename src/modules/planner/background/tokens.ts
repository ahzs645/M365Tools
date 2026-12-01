/**
 * Token storage and the To Do (Substrate) token lookup.
 */
import { formatError } from "../../../core/errors.ts";
import { sendToTab } from "../../../shared/chrome.ts";
import { plannerMessage, type PlannerTabContext } from "../protocol.ts";

export const TOKEN_KEYS = {
  GRAPH: "plannerGraphToken",
  PSS: "plannerPssToken",
  PSS_PROJECT: "plannerPssProjectId",
  TODO: "todoSubstrateToken",
  TODO_TIMESTAMP: "todoSubstrateTokenTimestamp",
  TODO_LIST: "todoListId"
} as const;

export type TokenType = keyof typeof TOKEN_KEYS;

export interface StoredToken {
  token?: string;
  capturedAt?: number;
  projectId?: string;
  [key: string]: unknown;
}

/** A Substrate token plus the X-AnchorMailbox header value that routes it. */
export interface ToDoTokenData {
  token: string | undefined;
  anchorMailbox: string | null | undefined;
}

/** Accepted wherever the original code took "a string token or { token, anchorMailbox }". */
export type TokenInput = string | ToDoTokenData | null | undefined;

function isTokenType(type: unknown): type is TokenType {
  return typeof type === "string" && Object.prototype.hasOwnProperty.call(TOKEN_KEYS, type);
}

export async function storeToken(type: unknown, token: unknown, metadata: Record<string, unknown> = {}): Promise<void> {
  if (!isTokenType(type)) return;
  const key = TOKEN_KEYS[type];

  await chrome.storage.local.set({
    [key]: {
      token,
      capturedAt: Date.now(),
      ...metadata
    }
  });
  console.log(`[Background] Stored ${type} token`);
}

export async function getToken(type: TokenType): Promise<StoredToken | undefined> {
  const key = TOKEN_KEYS[type];
  const result = await chrome.storage.local.get(key);
  return result[key] as StoredToken | undefined;
}

export async function getAllTokens(): Promise<{ graphToken: string | null; pssToken: string | null; pssProjectId: string | null }> {
  const result = await chrome.storage.local.get([TOKEN_KEYS.GRAPH, TOKEN_KEYS.PSS, TOKEN_KEYS.PSS_PROJECT]);
  const graph = result[TOKEN_KEYS.GRAPH] as StoredToken | undefined;
  const pss = result[TOKEN_KEYS.PSS] as StoredToken | undefined;
  const project = result[TOKEN_KEYS.PSS_PROJECT] as StoredToken | undefined;

  return {
    graphToken: graph?.token || null,
    pssToken: pss?.token || null,
    pssProjectId: pss?.projectId || project?.projectId || null
  };
}

// Extract user email from JWT token (for X-AnchorMailbox fallback)
export function extractEmailFromToken(token: unknown): string | null {
  try {
    if (!token || typeof token !== "string") return null;
    const parts = token.split(".");
    if (parts.length !== 3) return null;

    // Decode the payload (second part)
    const payload = JSON.parse(atob(parts[1])) as Record<string, unknown>;

    // Try common claims that contain the user's email
    const email = payload.upn || payload.unique_name || payload.preferred_username || payload.email || payload.sub; // sub sometimes contains email for user tokens

    // Validate it looks like an email
    if (typeof email === "string" && email.includes("@")) {
      console.log("[Background] Extracted email from token:", email);
      return email;
    }
    return null;
  } catch (e) {
    console.log("[Background] Could not extract email from token:", formatError(e));
    return null;
  }
}

/** Token and anchor mailbox from a string token or a token object, with the JWT email fallback. */
export function resolveTokenInput(tokenData: TokenInput): { token: string | undefined; anchorMailbox: string | null } {
  const token = typeof tokenData === "string" ? tokenData : (tokenData?.token ?? undefined);
  let anchorMailbox = typeof tokenData === "object" && tokenData ? (tokenData.anchorMailbox ?? null) : null;
  if (!anchorMailbox && token) anchorMailbox = extractEmailFromToken(token);
  return { token, anchorMailbox };
}

// Get fresh To Do token and headers from storage or active tab
export async function getFreshToDoToken(): Promise<ToDoTokenData | null> {
  // First try chrome.storage.local
  const data = await chrome.storage.local.get(["todoSubstrateToken", "todoSubstrateTokenTimestamp", "todoAnchorMailbox"]);
  if (data.todoSubstrateToken) {
    const tokenAge = Date.now() - ((data.todoSubstrateTokenTimestamp as number | undefined) || 0);
    // Use 45 minutes threshold - tokens typically expire after ~1 hour
    const MAX_TOKEN_AGE = 45 * 60 * 1000; // 45 minutes
    if (tokenAge < MAX_TOKEN_AGE) {
      console.log("[Background] Using stored To Do token (age:", Math.round(tokenAge / 1000), "seconds)");
      console.log("[Background] X-AnchorMailbox:", data.todoAnchorMailbox || "not set");
      return {
        token: data.todoSubstrateToken as string,
        anchorMailbox: (data.todoAnchorMailbox as string | undefined) || null
      };
    }
    console.log("[Background] Stored token is too old:", Math.round(tokenAge / 1000), "seconds, max age:", MAX_TOKEN_AGE / 1000);
  }

  // Fallback: Try to get token from active To Do tab
  console.log("[Background] No valid token in storage, trying active To Do tab...");
  try {
    const tabs = await chrome.tabs.query({ url: "*://to-do.office.com/*" });
    for (const tab of tabs) {
      if (tab.id === undefined) continue;
      // Tab might not have content script loaded: sendToTab resolves { ok: false } then.
      const reply = await sendToTab<PlannerTabContext>(tab.id, plannerMessage("getContext"), { timeoutMs: 10000 });
      if (reply.ok && reply.response && reply.response.token) {
        console.log("[Background] Got token from active To Do tab");
        // Store it for future use
        await chrome.storage.local.set({
          todoSubstrateToken: reply.response.token,
          todoSubstrateTokenTimestamp: Date.now()
        });
        return {
          token: reply.response.token,
          anchorMailbox: null
        };
      }
    }
  } catch (e) {
    console.log("[Background] Could not query To Do tabs:", formatError(e));
  }

  return null;
}

/**
 * Token data for a To Do request: the request's own token (with the anchor
 * mailbox from the request or storage), or a fresh one from storage / a To Do tab.
 */
export async function resolveToDoToken(token: unknown, requestAnchorMailbox?: unknown): Promise<ToDoTokenData | null> {
  if (!token || typeof token !== "string") {
    return getFreshToDoToken();
  }
  const storedData = await chrome.storage.local.get(["todoAnchorMailbox"]);
  const anchor = typeof requestAnchorMailbox === "string" && requestAnchorMailbox ? requestAnchorMailbox : storedData.todoAnchorMailbox;
  return { token, anchorMailbox: (anchor as string | undefined) ?? undefined };
}
