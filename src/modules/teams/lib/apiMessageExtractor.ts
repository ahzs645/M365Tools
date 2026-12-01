/**
 * Api Message Extractor
 * Parses Teams chat API responses into the standard message shape and pages
 * through a conversation's history with the captured Teams token.
 */
import type { ChatAttachment, ChatEmbeddedImage, ChatMessage, ChatReaction } from "../protocol.ts";

const TEAMS_CLOUD_HOST = "teams.cloud.microsoft";
const MAX_MESSAGES_PER_REQUEST = 200;

type Loose = Record<string, unknown>;

/** A raw message from one of the Teams chat APIs (v1 chatsvc, v2 mt, Graph-like). */
interface RawApiMessage {
  id?: string;
  messageId?: string;
  clientmessageid?: string;
  clientMessageId?: string;
  activityId?: string;
  messagetype?: string;
  messageType?: string;
  type?: string;
  body?: { content?: unknown };
  bodyContent?: unknown;
  content?: unknown;
  message?: unknown;
  plainText?: unknown;
  imdisplayname?: string;
  imDisplayName?: string;
  displayName?: string;
  displayname?: string;
  from?: { user?: { displayName?: string; id?: string }; displayName?: string; name?: string };
  properties?: { displayName?: string; displayname?: string; files?: unknown; emotions?: unknown };
  sender?: string;
  creator?: { displayName?: string };
  createdDateTime?: string;
  originalArrivalTime?: string;
  composedTime?: string;
  sentTime?: string;
  created?: string;
  createdTime?: string;
  composetime?: string;
  originalarrivaltime?: string;
  timestamp?: string;
  attachments?: unknown;
  files?: unknown;
  emotions?: unknown;
  reactions?: unknown;
}

interface StorageSettings {
  teamsChatApiPageSize?: unknown;
  teamsChatApiMaxPages?: unknown;
  teamsChatApiStartTime?: unknown;
}

interface CacheEntry {
  timestamp: number;
  payload: unknown;
}

const isRecord = (value: unknown): value is Loose => !!value && typeof value === "object";
const str = (value: unknown): string | undefined => (typeof value === "string" ? value : undefined);
const timeOf = (iso: string): number => new Date(iso).getTime();

export class ApiMessageExtractor {
  cacheKey = "__teamsExtractorMessageApiCache";
  hiddenDivId = "teams-extractor-message-api-cache";
  conversationStartTs = 0;
  /** Called with every non-empty batch parsed from a payload (progress reporting). */
  onPayloadExtracted: ((messages: ChatMessage[]) => void) | null = null;

  readNumberSetting(
    key: string,
    { min = 1, max = 500, fallback }: { min?: number; max?: number; fallback: number },
    storageValue: unknown = null
  ): number {
    const defaultValue = Math.min(Math.max(fallback, min), max);
    try {
      // Prefer chrome.storage.local value if provided
      if (storageValue !== null && storageValue !== undefined) {
        const n = parseInt(String(storageValue), 10);
        if (!Number.isNaN(n)) {
          return Math.min(Math.max(n, min), max);
        }
      }
      // Fallback to localStorage for backward compatibility
      const raw = localStorage.getItem(key);
      if (!raw) return defaultValue;
      const n = parseInt(raw, 10);
      if (Number.isNaN(n)) return defaultValue;
      return Math.min(Math.max(n, min), max);
    } catch {
      return defaultValue;
    }
  }

  async loadStorageSettings(): Promise<StorageSettings> {
    return new Promise((resolve) => {
      if (typeof chrome !== "undefined" && chrome.storage && chrome.storage.local) {
        chrome.storage.local.get(["teamsChatApiPageSize", "teamsChatApiMaxPages", "teamsChatApiStartTime"], (result) => {
          resolve((result || {}) as StorageSettings);
        });
      } else {
        resolve({});
      }
    });
  }

  getHostAndRegion(): { host: string; legacyHost: string; region: string; chatRegion: string | null } {
    const legacyHost = "teams.microsoft.com";
    const host = window.location.hostname === TEAMS_CLOUD_HOST ? TEAMS_CLOUD_HOST : legacyHost;
    const defaults = { host, legacyHost, region: "amer", chatRegion: null };
    try {
      const hostOverride = localStorage.getItem("teamsChatHostOverride");
      const regionOverride = localStorage.getItem("teamsChatRegionOverride");
      let region: string | null | undefined = regionOverride;
      let chatRegion: string | null | undefined = regionOverride;
      // Teams can route its web API and its chat history API to different regions.
      const entries = globalThis.performance?.getEntriesByType?.("resource") || [];
      const origin = `https://${hostOverride || host}/`;
      for (let i = entries.length - 1; i >= 0 && (!region || !chatRegion); i--) {
        const url = entries[i].name || "";
        if (url.startsWith(origin)) {
          const resourcePath = url.slice(origin.length);
          region ||= resourcePath.match(/^api\/mt\/([a-z0-9-]+)\//i)?.[1];
          chatRegion ||= resourcePath.match(/^api\/chatsvc\/([a-z0-9-]+)\//i)?.[1];
        }
      }
      return {
        host: hostOverride || host,
        legacyHost: hostOverride || legacyHost,
        region: region || chatRegion || defaults.region,
        chatRegion: chatRegion || null
      };
    } catch {
      return defaults;
    }
  }

  isTeamsV2(): boolean {
    const { hostname, pathname } = window.location;
    return hostname === TEAMS_CLOUD_HOST || pathname.includes("/v2/");
  }

  isEnabled(): boolean {
    try {
      return window.localStorage?.getItem("teamsChatApiMode") === "1";
    } catch {
      return false;
    }
  }

  startConversationWindow(): void {
    this.conversationStartTs = Date.now();
  }

  readCache(): CacheEntry[] {
    const holder = window as unknown as Record<string, unknown>;
    const inMemory = holder[this.cacheKey];
    if (Array.isArray(inMemory)) {
      return inMemory as CacheEntry[];
    }
    const hidden = document.getElementById(this.hiddenDivId);
    if (hidden && hidden.textContent) {
      try {
        const parsed: unknown = JSON.parse(hidden.textContent);
        if (Array.isArray(parsed)) {
          holder[this.cacheKey] = parsed;
          return parsed as CacheEntry[];
        }
      } catch {
        // ignore parse errors
      }
    }
    return [];
  }

  extractMessagesSince(timestampMs: number): ChatMessage[] {
    const cache = this.readCache().filter((entry) => entry && entry.timestamp >= timestampMs);
    if (!cache.length) {
      return [];
    }

    const messages: ChatMessage[] = [];
    cache.forEach((entry) => {
      this.extractFromPayload(entry.payload).forEach((msg) => messages.push(msg));
    });

    return this.sortAndDedup(messages);
  }

  async fetchConversation(
    conversationId: string,
    { pageSize = 200, maxPages = 15, startTime = 1 }: { pageSize?: number; maxPages?: number; startTime?: number } = {}
  ): Promise<ChatMessage[]> {
    if (!conversationId) return [];

    // Settings from chrome.storage.local, with localStorage fallback
    const storageSettings = await this.loadStorageSettings();

    const effectivePageSize = this.readNumberSetting(
      "teamsChatApiPageSize",
      { min: 1, max: MAX_MESSAGES_PER_REQUEST, fallback: pageSize },
      storageSettings.teamsChatApiPageSize
    );
    const effectiveMaxPages = this.readNumberSetting(
      "teamsChatApiMaxPages",
      { min: 1, max: 200, fallback: maxPages },
      storageSettings.teamsChatApiMaxPages
    );
    const effectiveStartTime = this.readNumberSetting(
      "teamsChatApiStartTime",
      { min: 1, max: Number.MAX_SAFE_INTEGER, fallback: startTime },
      storageSettings.teamsChatApiStartTime
    );

    const { host, legacyHost, region, chatRegion } = this.getHostAndRegion();
    const encodedId = encodeURIComponent(conversationId);
    const isV2 = this.isTeamsV2();

    console.log(`[Teams Chat API] Detected Teams ${isV2 ? "v2" : "v1"}, region: ${region}`);

    // Build list of API endpoints to try
    const paths: string[] = [];
    const historyQuery = new URLSearchParams({
      view: "msnp24Equivalent|supportsMessageProperties",
      pageSize: String(effectivePageSize),
      startTime: String(effectiveStartTime)
    });
    if (window.location.hostname === TEAMS_CLOUD_HOST) {
      // Cloud Teams serves history on the same origin. Preserve explicit and
      // observed chat regions, and try the Canadian route when only MT is visible.
      const chatRegions = new Set(chatRegion ? [chatRegion] : [region, "ca"]);
      for (const chatServiceRegion of chatRegions) {
        paths.push(
          `https://${host}/api/chatsvc/${chatServiceRegion}/v1/users/ME/conversations/${encodedId}/messages?${historyQuery}`
        );
      }
    }

    if (isV2) {
      // Teams v2 API endpoints
      const v2Base = `https://${host}/api/mt/${region}/beta`;
      paths.push(
        `${v2Base}/users/ME/chats/${encodedId}/messages?$top=${effectivePageSize}`,
        `${v2Base}/chats/${encodedId}/messages?$top=${effectivePageSize}`,
        `${v2Base}/me/chats/${encodedId}/messages?$top=${effectivePageSize}`
      );
    }

    // Always try v1 endpoints as fallback (they might still work)
    const v1Base = `https://${legacyHost}/api/chatsvc/${chatRegion || region}/v1`;
    paths.push(
      `${v1Base}/users/ME/conversations/${encodedId}/messages?${historyQuery}`,
      `${v1Base}/threads/${encodedId}/messages?${historyQuery}`
    );

    for (const path of new Set(paths)) {
      const msgs = await this.fetchPaged(path, { maxPages: effectiveMaxPages });
      if (msgs.length > 0) {
        console.log(`[Teams Chat API] Success with endpoint, got ${msgs.length} messages`);
        return msgs;
      }
    }

    console.log("[Teams Chat API] All endpoints failed");
    return [];
  }

  async fetchPaged(initialUrl: string, { maxPages = 15 }: { maxPages?: number } = {}): Promise<ChatMessage[]> {
    const messages: ChatMessage[] = [];
    const baseUrl = new URL(initialUrl);
    const endpoint = {
      host: baseUrl.hostname,
      route: baseUrl.pathname.includes("/api/mt/") ? "v2" : "v1",
      region: baseUrl.pathname.split("/")[3],
      pageSize: Number(baseUrl.searchParams.get("pageSize") || baseUrl.searchParams.get("$top")) || undefined
    };

    console.log("[Teams Chat API] Looking for auth token...");

    let token: string | null = null;

    // === FIRST: Try context bridge (most reliable) ===
    const bridge = document.getElementById("teams-extractor-context-bridge");
    if (bridge) {
      const bridgeToken = bridge.getAttribute("data-token");
      if (bridgeToken) {
        token = bridgeToken;
        console.log("[Teams Chat API] ✅ Found token in context bridge, length:", token.length);
      }
    }

    // Try direct localStorage
    if (!token) {
      try {
        token = localStorage.getItem("teamsChatAuthToken");
        if (token) {
          console.log("[Teams Chat API] ✅ Found token in localStorage.teamsChatAuthToken");
        }
      } catch (e) {
        console.log("[Teams Chat API] localStorage access error:", e instanceof Error ? e.message : e);
      }
    }

    // Try window.__teamsAuthToken (only set in the page context; kept for parity)
    const pageToken = (window as unknown as { __teamsAuthToken?: string }).__teamsAuthToken;
    if (!token && typeof window !== "undefined" && pageToken) {
      token = pageToken;
      console.log("[Teams Chat API] ✅ Found token in window.__teamsAuthToken");
    }

    // Try MSAL storage scan
    if (!token) {
      console.log("[Teams Chat API] Scanning MSAL storage for token...");
      token = this.findTokenInStorage();
      if (token) {
        console.log("[Teams Chat API] ✅ Found token in MSAL storage");
      }
    }

    // Wait and retry if still missing
    if (!token) {
      console.log("[Teams Chat API] Token not found, waiting for capture...");
      for (let i = 0; i < 10; i++) {
        await new Promise((r) => setTimeout(r, 200));
        const bridgeRetry = document.getElementById("teams-extractor-context-bridge");
        if (bridgeRetry) {
          token = bridgeRetry.getAttribute("data-token");
          if (token) {
            console.log("[Teams Chat API] ✅ Found token in bridge after waiting");
            break;
          }
        }
        try {
          token = localStorage.getItem("teamsChatAuthToken");
        } catch {
          // ignore
        }
        if (!token) token = this.findTokenInStorage();
        if (token) {
          console.log("[Teams Chat API] ✅ Found token after waiting");
          break;
        }
      }
    }

    if (!token) {
      console.warn("[Teams Chat API] ❌ No auth token found after all attempts. API fetch will fail.");
      console.log("[Teams Chat API] Debug: Check if contextBridge.js and chatFetchOverride.js are loaded.");
      console.log(
        "[Teams Chat API] Debug: Bridge element exists:",
        !!document.getElementById("teams-extractor-context-bridge")
      );
    } else {
      console.log("[Teams Chat API] Token found, length:", token.length);
    }

    if (token) {
      // Validate token audience before using
      if (!this.isValidTeamsToken(token)) {
        console.warn("[Teams Chat API] Ignoring token for a different audience");
        token = null;
        try {
          window.localStorage.removeItem("teamsChatAuthToken");
        } catch {
          // ignore
        }

        // Try to find a valid one again from storage
        const fresh = this.findTokenInStorage();
        if (fresh && this.isValidTeamsToken(fresh)) {
          console.log("[Teams Chat API] Found valid replacement token in storage");
          token = fresh;
        }
      }
    }

    const headers: Record<string, string> = {
      Accept: "application/json",
      "x-ms-client-type": "web",
      "x-ms-request-priority": "0",
      "x-ms-migration": "True",
      behavioroverride: "redirectAs404",
      "x-ms-client-version": "1415/25110202315",
      clientinfo:
        "os=mac; osVer=10.15.7; proc=x86; lcid=en-us; deviceType=1; country=us; clientName=skypeteams; clientVer=1415/25110202315; utcOffset=-08:00; timezone=America/Vancouver"
    };
    if (token) {
      // Ensure Bearer prefix if missing (MSAL secrets are just the token)
      if (!token.toLowerCase().startsWith("bearer ") && !token.toLowerCase().startsWith("skype_token")) {
        headers["Authorization"] = `Bearer ${token}`;
      } else {
        headers["Authorization"] = token;
      }
    }

    let currentUrl = baseUrl.toString();
    const visited = new Set([currentUrl]);

    for (let i = 0; i < maxPages; i++) {
      try {
        const resp = await fetch(currentUrl, {
          credentials: "include",
          headers
        });

        if (resp.status === 401) {
          try {
            window.localStorage.removeItem("teamsChatAuthToken");
          } catch {
            // ignore
          }
        }

        const rejection = resp.ok ? undefined : await this.describeRejection(resp);
        console.info(
          "[Teams Chat API] HTTP response",
          JSON.stringify({ ...endpoint, page: i + 1, status: resp.status, rejection })
        );
        if (!resp.ok) break;
        const data: unknown = await resp.json();
        const payloadMessages = this.extractFromPayload(data);
        payloadMessages.forEach((msg) => messages.push(msg));

        // Stop if we got 0 messages (no more content)
        if (payloadMessages.length === 0) {
          console.log(`[Teams Chat API] No more messages, stopping pagination`);
          break;
        }

        // Fetch older history when the chat service supplies a backward link.
        const record = isRecord(data) ? data : {};
        const metadata = isRecord(record._metadata) ? record._metadata : {};
        const continuation =
          str(metadata.backwardLink) ||
          str(record.backwardLink) ||
          str(record.syncState) ||
          str(metadata.syncState) ||
          str(record["@odata.nextLink"]) ||
          str(record.nextLink);

        if (!continuation) {
          console.log(`[Teams Chat API] No more pages`);
          break;
        }

        const next = new URL(continuation, currentUrl);
        // Do not forward the Teams session to a different service or chat.
        if (
          next.origin !== baseUrl.origin ||
          decodeURIComponent(next.pathname) !== decodeURIComponent(baseUrl.pathname) ||
          visited.has(next.href)
        )
          break;
        currentUrl = next.href;
        visited.add(currentUrl);
      } catch (err) {
        const reason = err instanceof SyntaxError ? "Invalid JSON response" : "Request or response processing failed";
        console.warn("[Teams Chat API]", reason, JSON.stringify({ ...endpoint, page: i + 1 }));
        break;
      }
    }

    return this.sortAndDedup(messages);
  }

  async describeRejection(response: Response): Promise<string | undefined> {
    if (response.status === 401 || response.status === 403) return "authorization";
    if (response.status !== 400 || !response.headers.get("content-type")?.includes("json")) return undefined;

    const payload: unknown = await response.json().catch(() => null);
    // Map known errors to labels. Microsoft can echo conversation IDs or other
    // request values in its error text, so never write the payload to the log.
    const record = isRecord(payload) ? payload : {};
    const error = isRecord(record.error) ? record.error : {};
    const details = [error.code, error.message, record.errorCode, record.message]
      .filter((value): value is string => typeof value === "string")
      .join(" ")
      .toLowerCase();
    if (/invalid.?conversation|invalid.?thread|conversation.?not.?found|thread.?not.?found/.test(details))
      return "conversation-id";
    if (/invalid.?client|client.?version|unsupported.?version/.test(details)) return "client-version";
    if (/access.?denied|forbidden|unauthori[sz]ed|invalid.?token|authentication/.test(details)) return "authorization";
    if (/invalid.?parameter|pagesize|starttime|syncstate|query parameter/.test(details)) return "history-parameters";
    return "unclassified-bad-request";
  }

  findTokenInStorage(): string | null {
    try {
      for (let i = 0; i < localStorage.length; i++) {
        const key = localStorage.key(i);
        if (!key) continue;
        // Look for MSAL access tokens for Teams (IC3) or Skype
        if (key.includes("accesstoken") && (key.includes("ic3.teams.office.com") || key.includes("api.spaces.skype.com"))) {
          try {
            const val: unknown = JSON.parse(localStorage.getItem(key) ?? "null");
            if (isRecord(val) && typeof val.secret === "string" && val.secret) {
              console.log("[Teams Chat API] Found token in MSAL storage:", key);
              return val.secret;
            }
          } catch {
            // ignore
          }
        }
      }
    } catch (e) {
      console.error("[Teams Chat API] Error scanning storage:", e);
    }
    return null;
  }

  isValidTeamsToken(token: string | null): boolean {
    if (!token) return false;
    if (token.toLowerCase().startsWith("skype_token ")) return true;

    try {
      // Handle "Bearer " prefix if present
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
      // Robust JSON parse: find last '}' to ignore potential garbage
      const lastBrace = decoded.lastIndexOf("}");
      if (lastBrace === -1) return false;

      const payload: unknown = JSON.parse(decoded.substring(0, lastBrace + 1));
      return isRecord(payload) && payload.aud === "https://ic3.teams.office.com";
    } catch {
      return false;
    }
  }

  extractFromPayload(payload: unknown): ChatMessage[] {
    const buckets: unknown[][] = [];
    const record = isRecord(payload) ? payload : {};

    // v1 format
    if (Array.isArray(payload)) buckets.push(payload);
    if (Array.isArray(record.messages)) buckets.push(record.messages);
    if (Array.isArray(record.results)) buckets.push(record.results);

    // v2 format (OData style)
    if (Array.isArray(record.value)) buckets.push(record.value);

    // Graph API / v2 nested format
    if (Array.isArray(record.conversations)) {
      record.conversations.forEach((conv: unknown) => {
        if (!isRecord(conv)) return;
        if (Array.isArray(conv.messages)) buckets.push(conv.messages);
        if (Array.isArray(conv.chatMessages)) buckets.push(conv.chatMessages);
      });
    }

    // v2 chat messages might be directly in payload
    if (isRecord(record.body) && record.body.content && record.from) {
      // Single message object
      buckets.push([payload]);
    }

    const flattened = buckets.flat().filter(Boolean) as RawApiMessage[];
    console.log(`[Teams Chat API] Extracted ${flattened.length} raw messages from payload`);
    const result = flattened.map((msg) => this.toStandardMessage(msg)).filter((msg): msg is ChatMessage => !!msg);
    if (result.length) this.onPayloadExtracted?.(result);
    return result;
  }

  toStandardMessage(msg: RawApiMessage | null | undefined): ChatMessage | null {
    if (!msg) return null;

    const id = msg.id || msg.messageId || msg.clientmessageid || msg.clientMessageId || msg.activityId;
    const messageType = (msg.messagetype || msg.messageType || msg.type || "").toLowerCase();

    // Filter out system/event messages that aren't useful
    const skipTypes = ["event/call", "threadactivity", "rlc:", "event/", "control/"];
    if (skipTypes.some((t) => messageType.includes(t))) {
      return null;
    }

    // Check for call/meeting system messages by content pattern
    const bodyContent = msg.body?.content || msg.content || msg.message || "";
    if (this.isSystemCallMessage(bodyContent)) {
      return this.parseCallMessage(msg, bodyContent as string);
    }

    // Teams API uses lowercase property names
    const author =
      msg.imdisplayname ||
      msg.imDisplayName ||
      msg.displayName ||
      msg.displayname ||
      msg.from?.user?.displayName ||
      msg.from?.displayName ||
      msg.from?.name ||
      msg.properties?.displayName ||
      msg.properties?.displayname ||
      msg.sender ||
      msg.creator?.displayName ||
      msg.from?.user?.id ||
      "Unknown";

    const tsRaw =
      msg.createdDateTime ||
      msg.originalArrivalTime ||
      msg.composedTime ||
      msg.sentTime ||
      msg.created ||
      msg.createdTime ||
      msg.composetime ||
      msg.originalarrivaltime ||
      msg.timestamp;

    const isoTimestamp = this.parseIso(tsRaw);
    const timestamp = isoTimestamp ? new Date(isoTimestamp).toLocaleString() : tsRaw || "";

    const body = msg.body?.content ?? msg.bodyContent ?? msg.content ?? msg.message ?? msg.plainText ?? "";

    const bodyStr = typeof body === "string" ? body : JSON.stringify(body);
    const text = this.stripHtml(bodyStr);

    const embeddedImages = this.extractEmbeddedImages(bodyStr);
    const attachments = this.extractAttachments(msg);
    const reactions = this.extractReactions(msg);

    // Derive type from already-defined messageType
    const derivedType = messageType.includes("system") ? "system" : null;

    if (!text && attachments.length === 0 && embeddedImages.length === 0) {
      return null;
    }

    return {
      id,
      author,
      timestamp,
      isoTimestamp,
      message: text,
      content: text,
      attachments,
      embeddedImages,
      reactions,
      type: derivedType
    };
  }

  parseIso(value: string | undefined | null): string | null {
    if (!value) return null;
    const parsed = Date.parse(value);
    if (Number.isNaN(parsed)) return null;
    return new Date(parsed).toISOString();
  }

  stripHtml(value: string): string {
    if (!value) return "";
    const div = document.createElement("div");
    div.innerHTML = value;
    return div.textContent?.trim() || "";
  }

  extractAttachments(msg: RawApiMessage): ChatAttachment[] {
    const out: ChatAttachment[] = [];

    if (Array.isArray(msg.attachments)) {
      msg.attachments.forEach((att: unknown) => {
        const a = isRecord(att) ? att : {};
        out.push({
          type: str(a.contentType) || str(a.attachmentType) || "attachment",
          href: str(a.contentUrl) || str(a.contentUri) || str(a.url),
          name: str(a.name) || str(a.originalName) || str(a.displayName) || str(a.text) || str(a.title) || ""
        });
      });
    }

    // Some Teams payloads include serialized files in properties.files as JSON string
    const files = msg.properties?.files || msg.files;
    if (typeof files === "string") {
      try {
        const parsed: unknown = JSON.parse(files);
        if (Array.isArray(parsed)) {
          parsed.forEach((file: unknown) => {
            const f = isRecord(file) ? file : {};
            out.push({
              type: str(f.type) || str(f.fileType) || "file",
              href: str(f.objectUrl) || str(f.fileUrl) || str(f.url),
              name: str(f.title) || str(f.fileName) || str(f.name) || ""
            });
          });
        }
      } catch {
        // ignore parsing error
      }
    }

    return out;
  }

  extractEmbeddedImages(htmlBody: string): ChatEmbeddedImage[] {
    const images: ChatEmbeddedImage[] = [];
    if (!htmlBody || typeof htmlBody !== "string") return images;

    // Parse HTML to find img tags
    const div = document.createElement("div");
    div.innerHTML = htmlBody;

    div.querySelectorAll("img").forEach((img) => {
      const src = img.getAttribute("src") || img.getAttribute("data-src");
      if (src) {
        images.push({
          src,
          alt: img.getAttribute("alt") || "",
          title: img.getAttribute("title") || "",
          itemtype: img.getAttribute("itemtype") || "",
          isEmoji: src.includes("emoji") || src.includes("sticker") || img.classList.contains("emoji")
        });
      }
    });

    // Also check for image URLs in the text (sometimes memes are just URLs)
    const urlRegex = /(https?:\/\/[^\s<>"]+\.(?:png|jpg|jpeg|gif|webp))/gi;
    const matches = htmlBody.match(urlRegex) || [];
    matches.forEach((url) => {
      if (!images.some((img) => img.src === url)) {
        images.push({ src: url, alt: "", title: "", isEmoji: false });
      }
    });

    return images;
  }

  extractReactions(msg: RawApiMessage): ChatReaction[] {
    const reactions: ChatReaction[] = [];

    // Teams stores reactions in properties.emotions or properties.reactions
    const emotions = msg.properties?.emotions || msg.emotions || msg.reactions;

    if (emotions) {
      // Emotions can be a JSON string or object
      let emotionsData: unknown = emotions;
      if (typeof emotions === "string") {
        try {
          emotionsData = JSON.parse(emotions);
        } catch {
          return reactions;
        }
      }

      const userName = (u: unknown): string => {
        if (typeof u === "string") return u;
        if (!isRecord(u)) return "";
        return str(u.displayName) || str(u.name) || str(u.mri) || "";
      };

      // Format: { "like": [{"user": "name", ...}], "heart": [...] }
      // Or: [{ "key": "like", "users": [...] }]
      if (Array.isArray(emotionsData)) {
        emotionsData.forEach((reaction: unknown) => {
          const r = isRecord(reaction) ? reaction : {};
          const key = str(r.key) || str(r.type) || str(r.emoji) || "";
          const users = r.users || r.user || [];
          const userList: unknown[] = Array.isArray(users) ? users : [users];
          reactions.push({
            emoji: this.mapReactionKey(key),
            key,
            count: userList.length,
            users: userList.map(userName).filter(Boolean)
          });
        });
      } else if (isRecord(emotionsData)) {
        Object.entries(emotionsData).forEach(([key, users]) => {
          const userList: unknown[] = Array.isArray(users) ? users : [users];
          reactions.push({
            emoji: this.mapReactionKey(key),
            key,
            count: userList.length,
            users: userList.map(userName).filter(Boolean)
          });
        });
      }
    }

    return reactions;
  }

  mapReactionKey(key: string | undefined): string {
    const emojiMap: Record<string, string> = {
      like: "👍",
      heart: "❤️",
      laugh: "😂",
      surprised: "😮",
      sad: "😢",
      angry: "😠",
      thumbsup: "👍",
      thumbsdown: "👎",
      clap: "👏",
      fire: "🔥",
      celebrate: "🎉",
      thinking: "🤔"
    };
    return (key ? emojiMap[key.toLowerCase()] : undefined) || key || "👍";
  }

  isSystemCallMessage(content: unknown): boolean {
    if (!content || typeof content !== "string") return false;
    // Detect call/meeting system messages by common patterns
    const patterns = [
      /8:orgid:[a-f0-9-]+/i, // User ID pattern
      /callStarted|callEnded/i,
      /flightproxy\.teams\.microsoft\.com/i,
      /RecurringException/i,
      /040000008200E00074C5B7101A82E008/i // Calendar event ID pattern
    ];
    return patterns.some((p) => p.test(content));
  }

  parseCallMessage(msg: RawApiMessage, content: string): ChatMessage {
    const tsRaw = msg.createdDateTime || msg.originalArrivalTime || msg.composetime || msg.timestamp;
    const isoTimestamp = this.parseIso(tsRaw);
    const timestamp = isoTimestamp ? new Date(isoTimestamp).toLocaleString() : tsRaw || "";

    // Look for text between brackets like [Meeting Name]
    const bracketMatch = content.match(/\[([^\]]+)\]/);
    const meetingTitle = bracketMatch ? bracketMatch[1] : null;

    // Determine if it's a call start or end
    let callAction: "started" | "ended" | null = null;
    if (/callStarted/i.test(content)) {
      callAction = "started";
    } else if (/callEnded/i.test(content)) {
      callAction = "ended";
    }

    // Extract participant names from the raw data
    const participants: string[] = [];
    for (const match of content.matchAll(/8:orgid:[a-f0-9-]+([A-Z][a-z]+ [A-Z][a-z]+)/g)) {
      if (match[1] && !participants.includes(match[1])) {
        participants.push(match[1]);
      }
    }

    let readableMessage =
      callAction === "started" ? "📞 Call started" : callAction === "ended" ? "📞 Call ended" : "📅 Meeting event";
    if (meetingTitle) readableMessage += `: ${meetingTitle}`;
    if (participants.length > 0) readableMessage += ` (${participants.join(", ")})`;

    return {
      id: msg.id || msg.messageId,
      author: "System",
      timestamp,
      isoTimestamp,
      message: readableMessage,
      content: readableMessage,
      type: "system",
      attachments: [],
      embeddedImages: [],
      reactions: []
    };
  }

  sortAndDedup(messages: ChatMessage[]): ChatMessage[] {
    const seen = new Map<string, ChatMessage>();
    messages.forEach((msg) => {
      if (!msg) return;
      const key = msg.id ? `id:${msg.id}` : `${msg.isoTimestamp || msg.timestamp}::${msg.author}::${msg.message}`;
      if (!seen.has(key)) {
        seen.set(key, msg);
      }
    });

    return Array.from(seen.values()).sort((a, b) => {
      if (a.isoTimestamp && b.isoTimestamp) {
        return timeOf(a.isoTimestamp) - timeOf(b.isoTimestamp);
      }
      if (a.isoTimestamp && !b.isoTimestamp) return -1;
      if (!a.isoTimestamp && b.isoTimestamp) return 1;
      return (a.timestamp || "").localeCompare(b.timestamp || "");
    });
  }
}
