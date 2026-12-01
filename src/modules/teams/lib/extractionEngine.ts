/**
 * Extraction Engine
 * Extracts the open chat through the Teams API, falling back to the chat pane.
 */
import type { ChatAttachment, ChatEmbeddedImage, ChatExtraction, ChatMessage } from "../protocol.ts";
import { ApiMessageExtractor } from "./apiMessageExtractor.ts";

export interface BridgeData {
  token: string | null;
  conversationId: string | null;
  activeChatName: string | null;
}

/** Optional progress hooks; the content script sets them for one run. */
export interface ExtractionHooks {
  /** Before the chat pane is scrolled (DOM fallback). */
  beforeScroll?(): Promise<void> | void;
  /** Before avatars are embedded, with the prepared messages. */
  beforeEmbedAvatars?(messages: ChatMessage[]): void;
}

const timeOf = (iso: string): number => new Date(iso).getTime();

export class ExtractionEngine {
  apiMessageExtractor = new ApiMessageExtractor();
  embedAvatarsEnabled = true;
  hooks: ExtractionHooks = {};

  /** Fetches an avatar image and converts it to base64. */
  async fetchAvatarAsBase64(url: string): Promise<string | null> {
    if (!url || url.startsWith("data:")) {
      return url;
    }

    try {
      const response = await fetch(url, { credentials: "include" });
      if (!response.ok) {
        return null;
      }

      const bytes = new Uint8Array(await response.arrayBuffer());
      let binary = "";
      for (let i = 0; i < bytes.length; i++) {
        binary += String.fromCharCode(bytes[i]);
      }
      const base64 = btoa(binary);
      const contentType = response.headers.get("content-type") || "image/png";
      return `data:${contentType};base64,${base64}`;
    } catch {
      return null;
    }
  }

  /** Embeds avatars as base64 data URIs in messages. */
  async embedAvatars(messages: ChatMessage[]): Promise<ChatMessage[]> {
    this.hooks.beforeEmbedAvatars?.(messages);
    if (!this.embedAvatarsEnabled) {
      return messages;
    }

    const urlSet = new Set<string>();
    for (const msg of messages) {
      if (msg.avatar && !msg.avatar.startsWith("data:")) {
        urlSet.add(msg.avatar);
      }
    }

    if (urlSet.size === 0) {
      return messages;
    }

    console.log(`Fetching ${urlSet.size} unique avatar(s)...`);

    const cache = new Map<string, string | null>();
    for (const url of urlSet) {
      cache.set(url, await this.fetchAvatarAsBase64(url));
    }

    return messages.map((msg) => {
      if (!msg.avatar || msg.avatar.startsWith("data:")) {
        return msg;
      }
      const base64Avatar = cache.get(msg.avatar);
      return {
        ...msg,
        avatarUrl: msg.avatar,
        avatar: base64Avatar || null
      };
    });
  }

  delay(ms: number): Promise<void> {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  /** Simple extraction of the currently active chat. */
  async extractActiveChat(): Promise<ChatExtraction | null> {
    console.log("Extracting active chat...");

    await this.updateBridge();
    await this.delay(300);

    const bridgeData = this.readFromBridge();
    const { token, conversationId } = bridgeData;
    let activeChatName =
      document.querySelector('[id^="chat-header-"] h2')?.textContent?.trim() || bridgeData.activeChatName;

    if (!activeChatName) {
      const selected = document.querySelector('[aria-selected="true"]');
      if (selected) {
        const text = selected.textContent?.split("\n")[0]?.trim();
        if (text && text.length < 50) {
          activeChatName = text;
        }
      }
      if (!activeChatName) {
        activeChatName = `Chat_${new Date().toISOString().slice(0, 10)}`;
      }
    }

    console.log(`Active chat: ${activeChatName}`);

    let messages: ChatMessage[] = [];

    // Try API extraction first when the active chat context is available.
    if (conversationId && token) {
      console.log("Trying API extraction...");
      messages = await this.apiMessageExtractor.fetchConversation(conversationId);
    } else {
      console.info("[Teams Chat API] Skipped API export", { hasChatId: !!conversationId, hasAuth: !!token });
    }

    // Use the chat pane when the API is unavailable or returns no messages.
    if (messages.length === 0) {
      console.info("[Teams Chat Extractor] Using chat pane fallback");

      messages = await this.scrollToLoadMessages();

      if (messages.length > 0) {
        console.log(`Extracted ${messages.length} messages via DOM`);
      }
    }

    if (messages.length === 0) {
      console.error("No messages found via API or DOM.");
      return null;
    }

    const preparedMessages = this.prepareMessages(this.mergeMessages(messages));
    console.log(`Prepared ${preparedMessages.length} messages`);

    console.log("Embedding avatars...");
    const messagesWithAvatars = await this.embedAvatars(preparedMessages);

    return { [activeChatName]: messagesWithAvatars };
  }

  /** Collect each visible window before Teams recycles its message rows. */
  async scrollToLoadMessages(): Promise<ChatMessage[]> {
    await this.hooks.beforeScroll?.();
    const messageList =
      document.querySelector<HTMLElement>('[data-tid="message-pane-list-viewport"]') ||
      document.querySelector<HTMLElement>('[data-tid="message-pane-list-container"]') ||
      document.querySelector<HTMLElement>('[role="main"] [data-virtualized]') ||
      document.querySelector<HTMLElement>("#message-list");
    if (!messageList) return this.extractMessagesFromDOM();

    const chatHeader = document.querySelector('[id^="chat-header-"]');
    const chatId = chatHeader?.id;
    const messages = new Map<string, ChatMessage>();
    const distanceFromBottom = messageList.scrollHeight - messageList.clientHeight - messageList.scrollTop;
    const collect = () => {
      if (!messageList.isConnected || (chatHeader && (!chatHeader.isConnected || chatHeader.id !== chatId))) {
        throw new Error("The open chat changed during extraction. Open the chat and try again.");
      }
      for (const message of this.extractMessagesFromDOM(messageList)) {
        const key = message.id || `${message.timestamp}::${message.author}::${message.message}`;
        if (!messages.has(key)) messages.set(key, message);
      }
    };

    try {
      collect();
      if (distanceFromBottom > 1) {
        messageList.scrollTop = messageList.scrollHeight;
        await this.delay(100);
        collect();
      }
      let historyLoads = 0;
      for (let step = 0; step < 200 && historyLoads < 10; step++) {
        const scrollStep = Math.max(1, Math.floor(messageList.clientHeight * 0.8));
        const target = Math.max(0, messageList.scrollTop - scrollStep);
        const heightBeforeScroll = messageList.scrollHeight;
        messageList.scrollTop = target;
        await this.delay(100);
        collect();
        if (target > 0) continue;

        // Reaching the top can trigger an asynchronous history request.
        historyLoads++;
        const countAtTop = messages.size;
        for (
          let attempt = 0;
          attempt < 6 &&
          messageList.scrollTop <= 0 &&
          messageList.scrollHeight === heightBeforeScroll &&
          messages.size === countAtTop;
          attempt++
        ) {
          await this.delay(250);
          collect();
        }
        if (messageList.scrollTop > 0) continue;
        if (messageList.scrollHeight === heightBeforeScroll && messages.size === countAtTop) break;

        // Some layouts stay pinned at the top when older rows arrive.
        // Move a short distance so the next pass can reach the top again.
        messageList.scrollTop = Math.min(40, scrollStep);
        await this.delay(100);
        collect();
      }
    } finally {
      if (messageList.isConnected && (!chatHeader || (chatHeader.isConnected && chatHeader.id === chatId))) {
        messageList.scrollTop = messageList.scrollHeight - messageList.clientHeight - distanceFromBottom;
      }
    }
    return messages.size ? Array.from(messages.values()) : this.extractMessagesFromDOM();
  }

  /** Extract messages directly from DOM (Teams v2 fallback). */
  extractMessagesFromDOM(root: ParentNode = document): ChatMessage[] {
    const messages: ChatMessage[] = [];

    root.querySelectorAll('[data-tid="chat-pane-message"]').forEach((msg) => {
      try {
        const mid = msg.getAttribute("data-mid");

        // Try multiple methods to find author
        let author = "Unknown";
        const authorEl =
          document.getElementById("author-" + mid) ||
          msg.querySelector('[id*="author"]') ||
          msg.querySelector('[data-tid*="author"]') ||
          msg.querySelector('[class*="author"]') ||
          msg.querySelector('[class*="sender"]');
        if (authorEl) {
          author = authorEl.textContent?.trim() || "Unknown";
        }

        // Try multiple methods to find timestamp
        let timestamp = "";
        const timestampEl =
          document.getElementById("timestamp-" + mid) ||
          msg.querySelector('[id*="timestamp"]') ||
          msg.querySelector("time") ||
          msg.querySelector('[data-tid*="time"]') ||
          msg.querySelector('[class*="timestamp"]');
        if (timestampEl) {
          timestamp = timestampEl.getAttribute("datetime") || timestampEl.textContent?.trim() || "";
        }
        const isoTimestamp =
          this.parseTimestamp(timestampEl?.getAttribute("datetime")) ||
          (mid && /^\d{13}$/.test(mid) ? new Date(Number(mid)).toISOString() : this.parseTimestamp(timestamp));

        // Try multiple methods to find content
        let content = "";
        const contentEl =
          document.getElementById("content-" + mid) ||
          msg.querySelector('[id*="content"]') ||
          msg.querySelector('[data-tid*="message-text"]') ||
          msg.querySelector('[class*="message-body"]') ||
          msg.querySelector('[class*="text-content"]') ||
          msg.querySelector('div[dir="auto"]');
        if (contentEl) {
          content = contentEl.textContent?.trim() || "";
        }

        // Extract attachments
        const attachments: ChatAttachment[] = [];
        msg.querySelectorAll('[id*="attachment"], [data-tid*="attachment"], [class*="attachment"]').forEach((att) => {
          const link = att.querySelector("a");
          attachments.push({
            type: "attachment",
            name: att.textContent?.trim() || "Attachment",
            href: link?.href || ""
          });
        });

        // Extract images
        const embeddedImages: ChatEmbeddedImage[] = [];
        msg.querySelectorAll<HTMLImageElement>('img:not([class*="emoji"]):not([class*="avatar"])').forEach((img) => {
          if (img.src && !img.src.includes("emoji") && !img.src.includes("avatar")) {
            embeddedImages.push({ src: img.src, alt: img.alt || "", isEmoji: false });
          }
        });

        // Only add if there's content
        if (content || attachments.length > 0 || embeddedImages.length > 0) {
          messages.push({
            id: mid || null,
            author,
            timestamp,
            isoTimestamp,
            message: content,
            content,
            attachments,
            embeddedImages,
            reactions: [],
            type: null
          });
        }
      } catch (err) {
        console.warn("Error extracting message:", err);
      }
    });

    return messages;
  }

  /** Parse various timestamp formats to ISO. */
  parseTimestamp(timestamp: string | null | undefined): string | null {
    if (!timestamp) return null;

    try {
      // Try direct parse first
      const date = new Date(timestamp);
      if (!isNaN(date.getTime())) {
        return date.toISOString();
      }

      // Handle "12/8 3:41 PM" format
      const match = timestamp.match(/(\d{1,2})\/(\d{1,2})\s+(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
      if (match) {
        const month = parseInt(match[1]) - 1;
        const day = parseInt(match[2]);
        let hours = parseInt(match[3]);
        const minutes = parseInt(match[4]);
        const ampm = match[5];

        if (ampm?.toUpperCase() === "PM" && hours < 12) hours += 12;
        if (ampm?.toUpperCase() === "AM" && hours === 12) hours = 0;

        const now = new Date();
        return new Date(now.getFullYear(), month, day, hours, minutes).toISOString();
      }
    } catch {
      // Ignore parse errors
    }

    return null;
  }

  /** Merge messages and remove duplicates. */
  mergeMessages(messages: ChatMessage[]): ChatMessage[] {
    const seen = new Map<string, ChatMessage>();

    for (const msg of messages) {
      if (!msg) continue;
      const key = msg.id || `${msg.isoTimestamp || msg.timestamp}::${msg.author}::${msg.message?.substring(0, 50)}`;
      if (!seen.has(key)) {
        seen.set(key, msg);
      }
    }

    return Array.from(seen.values());
  }

  /** Prepare and sort messages for display. */
  prepareMessages(messages: ChatMessage[]): ChatMessage[] {
    return messages
      .filter((msg) => msg && (msg.message || msg.content || msg.attachments?.length))
      .sort((a, b) => {
        if (a.isoTimestamp && b.isoTimestamp) {
          return timeOf(a.isoTimestamp) - timeOf(b.isoTimestamp);
        }
        return (a.timestamp || "").localeCompare(b.timestamp || "");
      });
  }

  /** Reads data from the context bridge element. */
  readFromBridge(): BridgeData {
    const bridge = document.getElementById("teams-extractor-context-bridge");
    if (!bridge) {
      return { token: null, conversationId: null, activeChatName: null };
    }

    const token = bridge.getAttribute("data-token") || null;
    const conversationId = bridge.getAttribute("data-conversation-id") || null;
    const activeChatName = bridge.getAttribute("data-active-chat-name") || null;
    const timestamp = bridge.getAttribute("data-timestamp");

    console.log("[Bridge] Read:", {
      hasToken: !!token,
      tokenLength: token?.length || 0,
      activeChatName: activeChatName || "null",
      conversationId: conversationId ? conversationId.substring(0, 40) + "..." : "null",
      age: timestamp ? `${Date.now() - parseInt(timestamp)}ms ago` : "unknown"
    });

    return { token, conversationId, activeChatName };
  }

  /** Triggers the bridge to update. */
  async updateBridge(): Promise<void> {
    document.dispatchEvent(new CustomEvent("teams-extractor-update-bridge"));
    await new Promise((r) => setTimeout(r, 100));
  }
}
