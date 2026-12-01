/**
 * Chat viewer exports (JSON, CSV, TXT, standalone HTML) and JSON upload
 * parsing. Ported from Teams Chat Exporter's results.js.
 */
import { createViewerCore, type ChatMessage, type Conversations, type ViewerCore } from "./viewerCore.ts";

export interface ConversationMeta {
  name?: string;
  source?: string;
  savedAt?: string;
  fileName?: string;
  originalExtractedAt?: string;
}

export type MetaMap = Record<string, ConversationMeta>;

export const Core = createViewerCore();
const { escapeHtml, parseConversationName, pluralize } = Core;

// "10/8/2026, 11:28:21 AM" -> "10/8/2026, 11:28 AM" for compact sidebar/header labels.
export const shortTime = (text: unknown) => String(text || "").replace(/(\d{1,2}:\d{2}):\d{2}/, "$1");

/** Human-readable info about a stored conversation key. */
export const describeConversation = (key: string, meta: MetaMap | null | undefined) => {
  const info: ConversationMeta = meta && meta[key] ? meta[key] : {};
  const parsed = parseConversationName(key);
  const title = info.name || parsed.cleanName;
  let subtitle = "";
  let subtitleTitle = "";
  if (info.source === "upload") {
    const from = info.fileName ? `from ${info.fileName}` : "from file";
    const when = info.originalExtractedAt ? ` · extracted ${shortTime(info.originalExtractedAt)}` : "";
    subtitle = `Imported ${from}${when}`;
    subtitleTitle = `Imported ${parsed.extractionTime || ""} ${from}${when}`.replace(/\s+/g, " ").trim();
  } else if (parsed.extractionTime) {
    subtitle = `Extracted ${shortTime(parsed.extractionTime)}`;
    subtitleTitle = `Extracted ${parsed.extractionTime}`;
  }
  return { title, subtitle, subtitleTitle: subtitleTitle || subtitle, savedAt: info.savedAt || null };
};

export const timestampSlug = () => new Date().toISOString().replace(/[:.]/g, "-").slice(0, -5);

/**
 * Generates the JSON export: { meta, conversations }. The upload handler accepts this shape and
 * the plain { name: messages } shape.
 */
export const generateEnhancedJSONExport = (conversations: Conversations, metaMap: MetaMap = {}) => {
  const conversationInfo: MetaMap = {};
  Object.keys(conversations).forEach((key) => {
    const { title } = describeConversation(key, metaMap);
    conversationInfo[key] = { ...(metaMap[key] || {}), name: title };
  });
  return JSON.stringify(
    {
      meta: {
        exportedAt: new Date().toISOString(),
        exporter: "Teams Chat Exporter",
        version: "2",
        conversationCount: Object.keys(conversations).length,
        messageCount: Object.values(conversations).reduce((n, msgs) => n + Core.countMessages(msgs), 0),
        conversationInfo
      },
      conversations
    },
    null,
    2
  );
};

/** Generates CSV export of conversations (one row per message). */
export const generateCSVExport = (conversations: Conversations) => {
  const headers = ["conversation", "id", "author", "timestamp", "text", "edited", "reactions_json", "attachments_json", "images_json", "reply_to_json"];
  const rows = [headers.join(",")];

  Object.entries(conversations).forEach(([name, messages]) => {
    messages.forEach((msg) => {
      if (msg.type === "divider" || msg.type === "system") return;
      const row = [
        name,
        msg.id || "",
        msg.author || "",
        msg.isoTimestamp || msg.timestamp || "",
        (msg.message || msg.content || "").replace(/\n/g, "\\n").replace(/\r/g, ""),
        msg.edited ? "true" : "false",
        JSON.stringify(msg.reactions || []),
        JSON.stringify(msg.attachments || []),
        JSON.stringify(msg.embeddedImages || []),
        JSON.stringify(msg.replyTo || null)
      ].map((field) => `"${String(field).replace(/"/g, '""')}"`);
      rows.push(row.join(","));
    });
  });

  return rows.join("\n");
};

/** Generates TXT export of conversations. */
export const generateTXTExport = (conversations: Conversations) => {
  const lines: string[] = [];

  Object.entries(conversations).forEach(([name, messages]) => {
    const { cleanName, extractionTime } = parseConversationName(name);
    lines.push("=".repeat(50));
    lines.push(cleanName);
    if (extractionTime) lines.push(`Extracted ${extractionTime}`);
    lines.push("=".repeat(50));
    lines.push("");

    messages.forEach((msg) => {
      if (msg.type === "divider") {
        lines.push("");
        lines.push(`--- ${msg.message || msg.content || ""} ---`);
        lines.push("");
        return;
      }
      if (msg.type === "system") {
        lines.push(`[SYSTEM] ${msg.message || msg.content || ""}`);
        return;
      }

      const ts = msg.isoTimestamp || msg.timestamp || "";
      const author = msg.author || "Unknown";
      const text = msg.message || msg.content || "";
      const editedMarker = msg.edited ? " (edited)" : "";

      lines.push(`[${ts}] ${author}${editedMarker}:`);
      lines.push(text);

      if (Array.isArray(msg.attachments) && msg.attachments.length > 0) {
        msg.attachments.forEach((att) => {
          if (!att) return;
          const label = att.label || att.name || att.text || "Attachment";
          lines.push(`  Attachment: ${label}${att.href ? ` <${att.href}>` : ""}`);
        });
      }

      if (msg.embeddedImages && msg.embeddedImages.length > 0) {
        const nonEmoji = msg.embeddedImages.filter((img) => img && !img.isEmoji);
        if (nonEmoji.length > 0) {
          lines.push(`  Images: ${pluralize(nonEmoji.length, "image")}`);
          nonEmoji.forEach((img) => lines.push(`    - ${img?.src}`));
        }
      }

      if (msg.reactions && msg.reactions.length > 0) {
        lines.push(`  Reactions: ${msg.reactions.map((r) => `${r?.emoji} ${r?.count}`).join(" ")}`);
      }

      if (msg.replyTo) {
        const replyText = (msg.replyTo.text || "").substring(0, 50);
        lines.push(`  -> Replying to ${msg.replyTo.author}: "${replyText}..."`);
      }

      lines.push("");
    });

    lines.push("");
    lines.push("");
  });

  return lines.join("\n");
};

interface ExportEntry {
  title: string;
  subtitle: string;
  listSubtitle: string;
}

interface ExportInfo {
  order: string[];
  entries: Record<string, ExportEntry>;
}

/**
 * Script for the exported HTML page. Serialised with Function#toString, so self-contained:
 * it receives the shared core, the conversations, and display info as arguments.
 */
function runExportedPage(Core: ViewerCore, conversations: Conversations, info: ExportInfo) {
  const chatList = document.getElementById("chat-list") as HTMLElement;
  const messageList = document.getElementById("message-list") as HTMLElement;
  const title = document.getElementById("chat-title") as HTMLElement;
  const metaLine = document.getElementById("chat-meta") as HTMLElement;
  const avatar = document.getElementById("chat-avatar") as HTMLElement;
  const userSelect = document.getElementById("current-user-select") as HTMLSelectElement;
  const participantsList = document.getElementById("participants-list") as HTMLElement;
  const STORE_KEY = "teams-chat-export-viewing-as";

  let viewingAs: Record<string, string> = {};
  try {
    viewingAs = JSON.parse(localStorage.getItem(STORE_KEY) || "{}") || {};
  } catch {
    viewingAs = {};
  }
  const saveViewingAs = () => {
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify(viewingAs));
    } catch {
      /* file:// may block storage */
    }
  };

  let currentKey: string | null = null;

  const show = (key: string) => {
    currentKey = key;
    const entry = info.entries[key];
    const messages = conversations[key] || [];
    const participants = Core.getParticipants(messages);
    const authorIndex = Core.buildAuthorIndex(participants);
    const names = participants.map((p) => p.name);
    let me: string | null = viewingAs[entry.title] ?? null;
    if (!me || !names.includes(me)) me = names.includes(viewingAs.__last) ? viewingAs.__last : null;

    title.textContent = entry.title;
    title.title = entry.title;
    Core.fillAvatar(avatar, entry.title);
    metaLine.textContent = [Core.pluralize(Core.countMessages(messages), "message"), entry.subtitle].filter(Boolean).join(" · ");

    userSelect.replaceChildren(new Option("Nobody (read only)", ""));
    names.forEach((n) => userSelect.appendChild(new Option(n, n, false, n === me)));
    userSelect.value = me || "";

    Core.renderParticipants(participantsList, participants, { currentUser: me, authorIndex });
    Core.renderMessages(messageList, messages, { currentUser: me, authorIndex });
    messageList.scrollTop = messageList.scrollHeight;

    chatList.querySelectorAll<HTMLElement>(".chat-list-item-main").forEach((b) => {
      const active = b.dataset.key === key;
      b.closest(".chat-list-item")?.classList.toggle("active", active);
      if (active) b.setAttribute("aria-current", "true");
      else b.removeAttribute("aria-current");
    });
  };

  userSelect.addEventListener("change", () => {
    if (currentKey === null) return;
    const entry = info.entries[currentKey];
    if (userSelect.value) {
      viewingAs[entry.title] = userSelect.value;
      viewingAs.__last = userSelect.value;
    } else {
      delete viewingAs[entry.title];
    }
    saveViewingAs();
    show(currentKey);
  });

  info.order.forEach((key) => {
    const entry = info.entries[key];
    const { item, button } = Core.buildChatListItem({
      key,
      title: entry.title,
      subtitle: entry.listSubtitle,
      subtitleTitle: entry.subtitle
    });
    button.addEventListener("click", () => show(key));
    chatList.appendChild(item);
  });

  chatList.addEventListener("keydown", (event) => {
    const buttons = Array.from(chatList.querySelectorAll<HTMLElement>(".chat-list-item-main"));
    const index = buttons.indexOf(document.activeElement as HTMLElement);
    if (index === -1) return;
    const next = ({ ArrowDown: index + 1, ArrowUp: index - 1, Home: 0, End: buttons.length - 1 } as Record<string, number>)[event.key];
    if (next === undefined) return;
    event.preventDefault();
    const target = buttons[Math.max(0, Math.min(buttons.length - 1, next))];
    if (target) target.focus();
  });

  if (info.order.length) show(info.order[0]);
}

/**
 * Collects the viewer's stylesheets (tokens.css + style.css, bundled by Vite)
 * as text for the exported page. They are same-origin, so cssRules is readable.
 */
const loadViewerCss = () => {
  const parts: string[] = [];
  for (const sheet of Array.from(document.styleSheets)) {
    try {
      parts.push(Array.from(sheet.cssRules).map((rule) => rule.cssText).join("\n"));
    } catch {
      // Cross-origin sheet (none expected): skip.
    }
  }
  return parts.join("\n").replace(/<\/style/gi, "<\\/style");
};

const sha256Base64 = async (text: string) => {
  if (!(window.crypto && crypto.subtle)) return null;
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
  let binary = "";
  new Uint8Array(digest).forEach((b) => {
    binary += String.fromCharCode(b);
  });
  return btoa(binary);
};

// JSON that is safe to place inside <script>…</script>.
const scriptSafeJson = (value: unknown) =>
  JSON.stringify(value).replace(/</g, "\\u003c").replace(/\u2028/g, "\\u2028").replace(/\u2029/g, "\\u2029");

/**
 * Generates a standalone HTML page that looks like the viewer. All dynamic text is set with
 * textContent at runtime, and a CSP with a script hash blocks anything that is not our script.
 */
export const generateHTMLExport = async (conversations: Conversations, metaMap: MetaMap = {}, order = Object.keys(conversations)) => {
  const css = loadViewerCss();
  const entries: Record<string, ExportEntry> = {};
  order.forEach((key) => {
    const { title, subtitle } = describeConversation(key, metaMap);
    const when = shortTime((metaMap[key] && metaMap[key].originalExtractedAt) || parseConversationName(key).extractionTime || "");
    const listSubtitle = [pluralize(Core.countMessages(conversations[key]), "message"), when].filter(Boolean).join(" · ");
    entries[key] = { title, subtitle, listSubtitle };
  });
  const exportedAt = new Date().toLocaleString();
  const pageTitle = order.length === 1 ? `${entries[order[0]].title} — Teams chat export` : `Teams chat export — ${exportedAt}`;

  const script = `
const conversations = ${scriptSafeJson(conversations)};
const info = ${scriptSafeJson({ order, entries })};
const Core = (${createViewerCore.toString()})();
(${runExportedPage.toString()})(Core, conversations, info);
`;
  const hash = await sha256Base64(script);
  const scriptSrc = hash ? `'sha256-${hash}'` : "'unsafe-inline'";
  const csp = `default-src 'none'; img-src http: https: data: blob:; style-src 'unsafe-inline'; script-src ${scriptSrc}; base-uri 'none'; form-action 'none'`;

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${csp}">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(pageTitle)}</title>
<style>
${css}
</style>
</head>
<body class="viewer is-export">
<div id="main-content">
  <nav id="sidebar" aria-labelledby="sidebar-heading">
    <h2 id="sidebar-heading">Conversations <span class="count-badge">${order.length}</span></h2>
    <ul id="chat-list" aria-labelledby="sidebar-heading"></ul>
    <p class="sidebar-hint">Exported ${escapeHtml(exportedAt)} with Teams Chat Exporter</p>
  </nav>
  <main id="chat-area">
    <header id="chat-header">
      <div class="chat-header-row">
        <span id="chat-avatar" class="avatar avatar-md" aria-hidden="true"></span>
        <div class="chat-heading">
          <h1 id="chat-title" class="chat-title"></h1>
          <span id="chat-meta" class="chat-meta"></span>
        </div>
        <div class="you-control">
          <label for="current-user-select">Viewing as:</label>
          <select id="current-user-select"></select>
        </div>
      </div>
      <div class="chat-header-row participants-row">
        <span id="participants-label" class="participants-label">Participants</span>
        <ul id="participants-list" class="participants-list" aria-labelledby="participants-label"></ul>
      </div>
    </header>
    <div id="message-list" role="region" aria-label="Messages" tabindex="0"></div>
  </main>
</div>
<noscript><p class="message-list-note">This export needs JavaScript to display messages.</p></noscript>
<script>${script}</script>
</body>
</html>`;
};

/** Helper to download a file. */
export const downloadFile = (content: string, filename: string, mimeType: string) => {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
};

export interface UploadEntry {
  name: string;
  messages: ChatMessage[];
  originalExtractedAt: string | null;
}

/**
 * Normalises an uploaded JSON file into [{ name, messages, originalExtractedAt }].
 * Accepts { meta, conversations } (our enhanced export), { name: messages }, or a bare messages array.
 */
export const normalizeUpload = (parsed: unknown, fileName: string): UploadEntry[] => {
  let conversations: unknown = parsed;
  let infoMap: MetaMap = {};
  if (Array.isArray(parsed)) {
    conversations = { [fileName.replace(/\.json$/i, "") || "Imported chat"]: parsed };
  } else if (parsed && typeof parsed === "object") {
    const shaped = parsed as { conversations?: unknown; meta?: { conversationInfo?: MetaMap } };
    if (shaped.conversations && typeof shaped.conversations === "object" && !Array.isArray(shaped.conversations)) {
      conversations = shaped.conversations;
      infoMap = (shaped.meta && shaped.meta.conversationInfo) || {};
    }
  }
  if (!conversations || typeof conversations !== "object") return [];

  return Object.entries(conversations as Record<string, unknown>)
    .filter((entry): entry is [string, unknown[]] => Array.isArray(entry[1]))
    .map(([rawName, messages]) => {
      const info = infoMap[rawName] || {};
      const stripped = Core.stripPrefixes(rawName);
      const name = (typeof info.name === "string" && info.name.trim()) || stripped.cleanName || "Untitled chat";
      return {
        name,
        messages: messages.filter((m): m is ChatMessage => !!m && typeof m === "object"),
        originalExtractedAt: stripped.extractionTime || (info.savedAt ? new Date(info.savedAt).toLocaleString() : null)
      };
    });
};
