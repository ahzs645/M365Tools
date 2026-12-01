// Page-world (MAIN) fetch/XHR override: captures the Teams IC3 auth token and
// the current conversation ID. Port of TeamsChatExport/chatFetchOverride.js.
export {};

interface CacheEntry {
  url: string;
  timestamp: number;
  payload: unknown;
}

type HeadersLike = Headers | Record<string, string> | [string, string][] | { get?: unknown };

(() => {
  try {
    const { fetch: originalFetch } = window;
    const cacheKey = "__teamsExtractorMessageApiCache";
    const hiddenDivId = "teams-extractor-message-api-cache";
    const MAX_CACHE_ENTRIES = 50;
    const debugEnabled = (() => {
      try {
        const flag = window.localStorage?.getItem("teamsChatApiDebug");
        if (flag === "0") return false;
        if (flag === "1") return true;
      } catch {
        // ignore storage errors
      }
      return true; // enable lightweight debug by default
    })();
    let debugSeen = 0;
    const DEBUG_LIMIT = 40;

    const ensureCache = (): CacheEntry[] => {
      if (!Array.isArray(window[cacheKey])) {
        window[cacheKey] = [];
      }
      return window[cacheKey] as CacheEntry[];
    };

    // Unused in the original too (DOM serialisation was removed for performance).
    const ensureHiddenDiv = (): HTMLElement | null => {
      const existing = document.getElementById(hiddenDivId);
      if (existing) {
        return existing;
      }
      if (!document.body) {
        return null; // Body not ready yet
      }
      const div = document.createElement("div");
      div.id = hiddenDivId;
      div.style.display = "none";
      document.body.appendChild(div);
      return div;
    };
    void ensureHiddenDiv;

    const isCandidateUrl = (url: string | null | undefined): boolean => {
      const lower = (url || "").toLowerCase();
      return ["/conversations/", "/messages", "/api/chatsvc/", "chatsvc", "chatservice", "graph.microsoft.com", "users/me/conversations"].some(
        (needle) => lower.includes(needle)
      );
    };
    void isCandidateUrl;

    const pushEntry = (url: string, payload: unknown): void => {
      const cache = ensureCache();
      cache.push({
        url,
        timestamp: Date.now(),
        payload
      });

      // Trim cache to avoid unbounded growth
      if (cache.length > MAX_CACHE_ENTRIES) {
        cache.splice(0, cache.length - MAX_CACHE_ENTRIES);
      }

      // Don't serialize to DOM on every push - too expensive for large payloads
      // The content script can access window[cacheKey] directly via the bridge
    };

    const logDebug = (msg: string, ...rest: unknown[]): void => {
      if (!debugEnabled) return;
      if (debugSeen > DEBUG_LIMIT) return;
      debugSeen += 1;
      console.debug("[Teams Chat API capture]", msg, ...rest);
    };

    const capturePayload = (url: string, payload: unknown): void => {
      // Only capture if extraction is active (set by content script)
      if (!window.__teamsExtractorActive) {
        return; // Skip capture when not extracting
      }
      pushEntry(url, payload);
      logDebug("captured", url);
    };
    void capturePayload;

    console.log("[Teams Chat Extractor] Override v4 loaded");

    // Set flags so content script and diagnostics know we're running
    window.__teamsChatOverrideInjected = true;
    window.__teamsChatOverrideInjectedEarly = true;

    // Track current conversation ID from API calls
    window.__teamsCurrentConversationId = null;

    const captureConversationId = (url: unknown): void => {
      // The original called url.match() on whatever it got; a URL object (XHR
      // open accepts one) threw there and the caller swallowed it: no capture.
      if (!url || typeof url !== "string") return;
      // Look for conversation/thread ID patterns in the URL
      const match = url.match(/(?:conversations|threads)\/(19:[^/?#&]+)/);
      if (match && match[1].length > 25) {
        const convId = decodeURIComponent(match[1]);
        if (convId !== window.__teamsCurrentConversationId) {
          window.__teamsCurrentConversationId = convId;
          console.log("[Teams Chat Extractor] 📍 Captured conversation ID:", convId.substring(0, 50) + "...");
        }
      }
    };

    function isValidTeamsToken(token: string | null | undefined): boolean {
      if (!token) return false;
      if (token.toLowerCase().startsWith("skype_token ")) return true;

      try {
        const cleanToken = token.startsWith("Bearer ") ? token.substring(7) : token;
        const parts = cleanToken.split(".");
        if (parts.length !== 3) return false;

        let base64 = parts[1].replace(/-/g, "+").replace(/_/g, "/");
        const pad = base64.length % 4;
        if (pad) {
          if (pad === 1) throw new Error("InvalidLengthError");
          base64 += new Array(5 - pad).join("=");
        }

        const decoded = atob(base64);
        const lastBrace = decoded.lastIndexOf("}");
        if (lastBrace === -1) return false;

        const jsonStr = decoded.substring(0, lastBrace + 1);
        const payload = JSON.parse(jsonStr) as { aud?: unknown } | null;

        if (payload?.aud === "https://ic3.teams.office.com") return true;

        // console.debug('Invalid audience:', payload.aud);
        return false;
      } catch {
        return false;
      }
    }

    // Clear potentially bad token on startup
    try {
      const existing = window.localStorage.getItem("teamsChatAuthToken");
      if (existing && !isValidTeamsToken(existing)) {
        console.log("[Teams Chat Extractor] Clearing invalid token on startup");
        window.localStorage.removeItem("teamsChatAuthToken");
        window.__teamsAuthToken = null;
      }
    } catch {
      /* ignore */
    }

    const captureToken = (headers: HeadersLike | null | undefined, sourceUrl: string): void => {
      if (!headers) return;
      let token: unknown;
      if (typeof (headers as { get?: unknown }).get === "function") {
        const h = headers as Headers;
        token = h.get("Authorization") || h.get("authorization");
      } else if (typeof headers === "object") {
        const h = headers as Record<string, unknown>;
        token = h.Authorization || h.authorization;
      }

      if (token) {
        // Original assumed a string here; keep the same call (throws on non-strings
        // as before, which rejects the patched fetch).
        const tokenStr = token as string;
        const lower = tokenStr.toLowerCase();
        const isBearer = lower.startsWith("bearer ");
        const isSkype = lower.startsWith("skype_token ");

        if (isBearer || isSkype) {
          // Validate audience if it's a Bearer token
          if (isBearer) {
            if (!isValidTeamsToken(tokenStr.substring(7))) {
              // console.debug('[Teams Chat Extractor] Ignoring token from', sourceUrl, '(wrong audience)');
              return;
            }
          }

          console.log("[Teams Chat Extractor] 🟢 Captured valid token from", sourceUrl);

          // Prefer Bearer token. Only overwrite if new is Bearer, or if current is not Bearer.
          const current = window.__teamsAuthToken || "";
          const currentIsBearer = current.toLowerCase().startsWith("bearer ");

          if (isBearer || !currentIsBearer) {
            window.__teamsAuthToken = tokenStr;
            try {
              window.localStorage.setItem("teamsChatAuthToken", tokenStr);
            } catch {
              /* ignore */
            }
          }
        }
      }
    };

    window.fetch = async (...args: Parameters<typeof fetch>): Promise<Response> => {
      const [resource, config] = args;
      const url = typeof resource === "string" ? resource : (resource as Request | undefined)?.url || "";

      // Capture token from ALL outgoing fetches
      if (config && config.headers) {
        captureToken(config.headers, url);
      }

      // Capture conversation ID from conversation/message API calls
      captureConversationId(url);

      // Just return the response - don't clone or parse (causes lag on large chats)
      return originalFetch(...args);
    };

    // Response.json and Response.text hooks removed - they caused lag on large chats
    // Token and conversation ID capture via fetch headers is sufficient

    // Hook XMLHttpRequest as well (some Teams variants use XHR)
    if (window.XMLHttpRequest) {
      const proto = window.XMLHttpRequest.prototype;
      const originalOpen = proto.open as (this: XMLHttpRequest, ...args: unknown[]) => void;
      const originalSetRequestHeader = proto.setRequestHeader;

      proto.open = function (this: XMLHttpRequest, ...openArgs: unknown[]): void {
        try {
          this.__teamsChatApiUrl = openArgs[1] as string | URL;
          // Capture conversation ID from XHR URLs
          captureConversationId(openArgs[1]);
        } catch {
          // ignore
        }
        return originalOpen.apply(this, openArgs);
      } as typeof proto.open;

      proto.setRequestHeader = function (this: XMLHttpRequest, header: string, value: string): void {
        // Capture token from ALL XHRs
        if (header && header.toLowerCase() === "authorization") {
          if (value) {
            const lower = value.toLowerCase();
            const isBearer = lower.startsWith("bearer ");
            const isSkype = lower.startsWith("skype_token ");

            if (isBearer || isSkype) {
              // Validate audience if it's a Bearer token
              if (isBearer && !isValidTeamsToken(value.substring(7))) {
                // console.debug('[Teams Chat Extractor] Ignoring XHR token (wrong audience)');
              } else {
                console.log("[Teams Chat Extractor] 🟢 Captured valid XHR token");
                const current = window.__teamsAuthToken || "";
                const currentIsBearer = current.toLowerCase().startsWith("bearer ");

                if (isBearer || !currentIsBearer) {
                  window.__teamsAuthToken = value;
                  try {
                    window.localStorage.setItem("teamsChatAuthToken", value);
                  } catch {
                    /* ignore */
                  }
                }
              }
            }
          }
        }
        // eslint-disable-next-line prefer-rest-params
        return originalSetRequestHeader.apply(this, arguments as unknown as [string, string]);
      };

      // XHR send hook removed - response capture caused lag
      // Token capture via setRequestHeader is sufficient
    }
  } catch (err) {
    console.error("[Teams Chat Extractor] FATAL ERROR in fetch override:", err);
  }
})();
