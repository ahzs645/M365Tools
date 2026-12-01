/**
 * Rendering helpers shared by the chat viewer and the exported HTML page.
 *
 * `createViewerCore` is serialised with Function#toString into HTML exports,
 * so it must stay self-contained: no imports, no references to anything
 * outside its own body (types are fine; they are erased).
 */

export interface ChatAttachment {
  label?: string;
  name?: string;
  text?: string;
  title?: string;
  href?: string;
  url?: string;
  type?: string;
  size?: string;
}

export interface ChatImage {
  src?: string;
  alt?: string;
  title?: string;
  isEmoji?: boolean;
}

export interface ChatReaction {
  emoji?: string;
  count?: number | string;
  users?: string[];
}

export interface ChatMessage {
  id?: string;
  type?: string;
  author?: string;
  message?: string;
  content?: string;
  timestamp?: string;
  isoTimestamp?: string;
  edited?: boolean;
  attachments?: Array<ChatAttachment | null>;
  embeddedImages?: Array<ChatImage | null>;
  reactions?: Array<ChatReaction | null>;
  replyTo?: { author?: string; text?: string } | null;
}

export type Conversations = Record<string, ChatMessage[]>;

export interface Participant {
  name: string;
  count: number;
}

export interface RenderOptions {
  currentUser?: string | null;
  searchTerm?: string;
  authorIndex?: Map<string, number>;
}

export function createViewerCore() {
  const HUE_COUNT = 8;

  const escapeHtml = (value: unknown): string =>
    String(value == null ? "" : value).replace(
      /[&<>"']/g,
      (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;" })[c] as string
    );

  // A saved key looks like "[10/8/2026, 11:28:21 AM] Chat name". Only bracket groups that contain a
  // digit count as our timestamp prefix, so a real chat called "[EXT] Vendor" keeps its name.
  const PREFIX_RE = /^\[([^\]]*\d[^\]]*)\]\s*([\s\S]+)$/;
  const parseConversationName = (fullName: unknown) => {
    const text = String(fullName == null ? "" : fullName);
    const match = text.match(PREFIX_RE);
    if (match) {
      return { cleanName: match[2], extractionTime: match[1] as string | null, isTimestamped: true };
    }
    return { cleanName: text, extractionTime: null as string | null, isTimestamped: false };
  };

  // Removes every leading timestamp prefix ("[time] [time] Name" -> "Name") for re-uploaded exports.
  const stripPrefixes = (fullName: unknown) => {
    let current = parseConversationName(fullName);
    let firstTime = current.extractionTime;
    while (current.isTimestamped) {
      const next = parseConversationName(current.cleanName);
      if (!next.isTimestamped) break;
      firstTime = firstTime || next.extractionTime;
      current = next;
    }
    return { cleanName: current.cleanName, extractionTime: firstTime };
  };

  const hashString = (text: unknown) => {
    let hash = 5381;
    const value = String(text || "");
    for (let i = 0; i < value.length; i += 1) {
      hash = ((hash << 5) + hash + value.charCodeAt(i)) | 0;
    }
    return Math.abs(hash);
  };

  const hueFor = (name: unknown) => hashString(name) % HUE_COUNT;

  const initialsFor = (name: unknown) => {
    const words = String(name || "")
      .replace(/[^\p{L}\p{N}\s]/gu, " ")
      .split(/\s+/)
      .filter(Boolean);
    if (words.length === 0) return "?";
    return words
      .slice(0, 2)
      .map((word) => Array.from(word)[0])
      .join("")
      .toUpperCase();
  };

  const pluralize = (count: number, singular: string, plural?: string) =>
    `${count} ${count === 1 ? singular : plural || `${singular}s`}`;

  const isRealMessage = (msg: ChatMessage | null | undefined): msg is ChatMessage =>
    !!msg && msg.type !== "divider" && msg.type !== "system";

  const messageText = (msg: ChatMessage | null | undefined) => String((msg && (msg.message || msg.content)) || "").trim();

  const getParticipants = (messages: ChatMessage[] | null | undefined): Participant[] => {
    const counts = new Map<string, number>();
    (messages || []).forEach((msg) => {
      if (isRealMessage(msg) && msg.author && msg.author !== "Unknown") {
        counts.set(msg.author, (counts.get(msg.author) || 0) + 1);
      }
    });
    return Array.from(counts.entries())
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
      .map(([name, count]) => ({ name, count }));
  };

  const countMessages = (messages: ChatMessage[] | null | undefined) => (messages || []).filter(isRealMessage).length;

  // Only let through link/image URLs that cannot run script.
  const safeUrl = (url: unknown, { image = false } = {}): string | null => {
    if (!url) return null;
    try {
      const parsed = new URL(String(url), document.baseURI);
      const allowed = image ? ["http:", "https:", "data:", "blob:"] : ["http:", "https:", "mailto:"];
      if (!allowed.includes(parsed.protocol)) return null;
      if (parsed.protocol === "data:" && !/^data:image\//i.test(String(url))) return null;
      return parsed.href;
    } catch {
      return null;
    }
  };

  const el = <K extends keyof HTMLElementTagNameMap>(tag: K, className?: string | null, text?: string | null) => {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text != null) node.textContent = text;
    return node;
  };

  const fillAvatar = (node: HTMLElement, name: unknown) => {
    node.textContent = initialsFor(name);
    node.dataset.hue = String(hueFor(name));
  };

  // Appends text to parent, wrapping case-insensitive matches of term in <mark>.
  const appendHighlighted = (parent: Node, text: unknown, term: string) => {
    const value = String(text || "");
    if (!term) {
      parent.appendChild(document.createTextNode(value));
      return;
    }
    const lower = value.toLowerCase();
    const needle = term.toLowerCase();
    let index = 0;
    let hit = lower.indexOf(needle, index);
    while (hit !== -1) {
      if (hit > index) parent.appendChild(document.createTextNode(value.slice(index, hit)));
      parent.appendChild(el("mark", null, value.slice(hit, hit + needle.length)));
      index = hit + needle.length;
      hit = lower.indexOf(needle, index);
    }
    if (index < value.length) parent.appendChild(document.createTextNode(value.slice(index)));
  };

  // Full-size preview in an in-page dialog. Opening images in a new tab is avoided on purpose:
  // browsers block data: navigations, and a blob: copy of an SVG would run its scripts in our origin.
  const openImage = (src: string, alt: string) => {
    let dialog = document.getElementById("image-lightbox") as HTMLDialogElement | null;
    if (!dialog) {
      const created = el("dialog", "lightbox");
      created.id = "image-lightbox";
      created.setAttribute("aria-label", "Image preview");
      const close = el("button", "btn lightbox-close", "Close");
      close.type = "button";
      close.addEventListener("click", () => created.close());
      created.append(close, el("img", "lightbox-img"));
      created.addEventListener("click", (event) => {
        if (event.target === created) created.close();
      });
      document.body.appendChild(created);
      dialog = created;
    }
    const img = dialog.querySelector("img");
    if (img) {
      img.src = src;
      img.alt = alt || "";
    }
    dialog.showModal();
  };

  const buildAttachments = (attachments: ChatAttachment[], term: string) => {
    const list = el("ul", "message-attachments");
    list.setAttribute("aria-label", "Attachments");
    attachments.forEach((att) => {
      if (!att) return;
      const item = el("li", "attachment-item");
      const label = att.label || att.name || att.text || att.title || "Attachment";
      const href = safeUrl(att.href || att.url);
      const icon = el("span", "attachment-icon");
      icon.setAttribute("aria-hidden", "true");
      icon.textContent = "📎";
      item.appendChild(icon);
      if (href) {
        const link = el("a");
        link.href = href;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        appendHighlighted(link, label, term);
        item.appendChild(link);
      } else {
        const span = el("span", "attachment-name");
        appendHighlighted(span, label, term);
        item.appendChild(span);
      }
      const extra = [att.type && String(att.type).length <= 24 ? att.type : null, att.size].filter(Boolean).join(" · ");
      if (extra) item.appendChild(el("span", "attachment-meta", extra));
      list.appendChild(item);
    });
    return list;
  };

  const buildImages = (images: ChatImage[]) => {
    const wrap = el("div", "message-images");
    images.forEach((img, index) => {
      if (!img || img.isEmoji) return;
      const src = safeUrl(img.src, { image: true });
      if (!src) return;
      const label = img.alt || img.title || `Image ${index + 1}`;
      const figure = el("div", "message-image");
      const open = el("button", "message-image-open");
      open.type = "button";
      open.setAttribute("aria-label", `Open ${label} full size`);
      const imgEl = el("img");
      imgEl.src = src;
      imgEl.alt = label;
      imgEl.loading = "lazy";
      open.appendChild(imgEl);
      open.addEventListener("click", () => openImage(src, label));
      const download = el("a", "message-image-download", "Download");
      download.href = src;
      download.download = img.alt || "image";
      download.target = "_blank";
      download.rel = "noopener noreferrer";
      download.setAttribute("aria-label", `Download ${label}`);
      figure.append(open, download);
      wrap.appendChild(figure);
    });
    return wrap.children.length ? wrap : null;
  };

  const buildReactions = (reactions: Array<ChatReaction | null>) => {
    const wrap = el("ul", "message-reactions");
    wrap.setAttribute("aria-label", "Reactions");
    reactions.forEach((r) => {
      if (!r) return;
      const count = Number(r.count) || 1;
      const chip = el("li", "reaction-chip", `${r.emoji || ""} ${count}`);
      const users = Array.isArray(r.users) ? r.users.join(", ") : "";
      chip.title = users;
      chip.setAttribute("aria-label", `${r.emoji || ""} ${pluralize(count, "reaction")}${users ? `: ${users}` : ""}`);
      wrap.appendChild(chip);
    });
    return wrap;
  };

  const matchesSearch = (msg: ChatMessage, term: string) => {
    const needle = term.toLowerCase();
    if (String(msg.author || "").toLowerCase().includes(needle)) return true;
    if (messageText(msg).toLowerCase().includes(needle)) return true;
    return (
      Array.isArray(msg.attachments) &&
      msg.attachments.some((att) => att && String(att.label || att.name || att.text || "").toLowerCase().includes(needle))
    );
  };

  /**
   * Renders a conversation into container.
   * Returns { matches } (number of messages matching searchTerm, or total when not searching).
   */
  const renderMessages = (container: HTMLElement, messages: ChatMessage[] | null | undefined, options: RenderOptions = {}) => {
    const { currentUser = null, authorIndex = new Map<string, number>() } = options;
    const term = String(options.searchTerm || "").trim();
    container.replaceChildren();

    const all = Array.isArray(messages) ? messages.filter((m) => m && typeof m === "object") : [];
    if (countMessages(all) === 0 && all.length === 0) {
      container.appendChild(el("p", "message-list-note", "No messages in this conversation."));
      return { matches: 0 };
    }

    const visible = term ? all.filter((msg) => isRealMessage(msg) && matchesSearch(msg, term)) : all;
    if (term && visible.length === 0) {
      container.appendChild(el("p", "message-list-note", `No messages match “${term}” in this chat.`));
      return { matches: 0 };
    }

    const TIME_THRESHOLD_MS = 3 * 60 * 1000;
    let lastAuthor: string | null | undefined = null;
    let lastTimestamp: number | null = null;
    const fragment = document.createDocumentFragment();

    visible.forEach((msg) => {
      if (msg.type === "divider") {
        fragment.appendChild(el("div", "message-divider", messageText(msg)));
        lastAuthor = null;
        lastTimestamp = null;
        return;
      }

      const attachments = Array.isArray(msg.attachments) ? (msg.attachments.filter(Boolean) as ChatAttachment[]) : [];
      const images = Array.isArray(msg.embeddedImages) ? (msg.embeddedImages.filter((i) => i && !i.isEmoji) as ChatImage[]) : [];
      const body = messageText(msg);
      if (!body && attachments.length === 0 && images.length === 0) return;

      const date = msg.isoTimestamp ? new Date(msg.isoTimestamp) : msg.timestamp ? new Date(msg.timestamp) : null;
      const millis = date && !Number.isNaN(date.getTime()) ? date.getTime() : null;
      const isSystem = msg.type === "system";
      const isSent = !isSystem && !!currentUser && msg.author === currentUser;

      const row = el("div", `message-container ${isSystem ? "system" : isSent ? "sent" : "received"}`);

      if (!isSystem) {
        const startsGroup =
          msg.author !== lastAuthor || (lastTimestamp !== null && millis !== null && millis - lastTimestamp > TIME_THRESHOLD_MS);
        if (startsGroup || term) {
          const details = el("div", "message-details");
          const author = el("span", "message-author");
          appendHighlighted(author, msg.author || "Unknown", term);
          details.appendChild(author);
          if (msg.timestamp) {
            const time = el("time", "message-time", msg.timestamp);
            if (msg.isoTimestamp) time.dateTime = msg.isoTimestamp;
            details.appendChild(time);
          }
          if (msg.edited) details.appendChild(el("span", "message-edited", "Edited"));
          row.appendChild(details);
        } else {
          row.classList.add("consecutive-message");
        }
      }

      const bubble = el("div", "message-bubble");
      if (isSent) bubble.classList.add("sent-message");
      const index = msg.author === undefined ? undefined : authorIndex.get(msg.author);
      if (!isSystem && !isSent && index !== undefined) {
        bubble.dataset.authorIndex = String(index % HUE_COUNT);
      }

      if (msg.replyTo && msg.replyTo.text) {
        const reply = el("blockquote", "reply-preview");
        reply.appendChild(el("div", "reply-author", msg.replyTo.author || "Unknown"));
        const replyText = String(msg.replyTo.text);
        reply.appendChild(el("div", "reply-text", replyText.length > 100 ? `${replyText.slice(0, 100)}…` : replyText));
        bubble.appendChild(reply);
      }

      if (body) {
        const text = el("div", "message-text");
        appendHighlighted(text, body, term);
        bubble.appendChild(text);
      }
      if (attachments.length) bubble.appendChild(buildAttachments(attachments, term));
      if (images.length) {
        const imagesEl = buildImages(images);
        if (imagesEl) bubble.appendChild(imagesEl);
      }
      if (Array.isArray(msg.reactions) && msg.reactions.length) bubble.appendChild(buildReactions(msg.reactions));

      row.appendChild(bubble);
      fragment.appendChild(row);

      lastAuthor = isSystem ? null : msg.author;
      if (millis !== null) lastTimestamp = millis;
    });

    container.appendChild(fragment);
    return { matches: term ? visible.length : countMessages(all) };
  };

  const renderParticipants = (
    list: HTMLElement,
    participants: Participant[],
    { currentUser = null, authorIndex = new Map<string, number>() }: RenderOptions = {}
  ) => {
    list.replaceChildren();
    participants.forEach((p) => {
      const chip = el("li", "participant-chip");
      const index = authorIndex.get(p.name);
      if (index !== undefined) chip.dataset.authorIndex = String(index % HUE_COUNT);
      if (currentUser === p.name) chip.classList.add("is-you");
      const avatar = el("span", "avatar avatar-xs");
      avatar.setAttribute("aria-hidden", "true");
      avatar.textContent = initialsFor(p.name);
      if (index !== undefined) avatar.dataset.hue = String(index % HUE_COUNT);
      const name = el("span", "participant-name", p.name);
      const count = el("span", "participant-count", String(p.count));
      count.setAttribute("aria-label", pluralize(p.count, "message"));
      chip.append(avatar, name, count);
      if (currentUser === p.name) chip.appendChild(el("span", "participant-you", "(you)"));
      list.appendChild(chip);
    });
  };

  const buildAuthorIndex = (participants: Participant[]) => new Map(participants.map((p, i) => [p.name, i]));

  /** Builds a sidebar entry; returns { item, button }. */
  const buildChatListItem = ({ key, title, subtitle, subtitleTitle }: { key: string; title: string; subtitle?: string; subtitleTitle?: string }) => {
    const item = el("li", "chat-list-item");
    const button = el("button", "chat-list-item-main");
    button.type = "button";
    button.title = title;
    button.dataset.key = key;
    const avatar = el("span", "avatar avatar-sm");
    avatar.setAttribute("aria-hidden", "true");
    fillAvatar(avatar, title);
    const content = el("span", "chat-list-item-content");
    content.appendChild(el("span", "chat-list-item-title", title));
    if (subtitle) {
      const sub = el("span", "chat-list-item-subtitle", subtitle);
      if (subtitleTitle) sub.title = subtitleTitle;
      content.appendChild(sub);
    }
    button.append(avatar, content);
    item.appendChild(button);
    return { item, button };
  };

  return {
    HUE_COUNT,
    escapeHtml,
    parseConversationName,
    stripPrefixes,
    hashString,
    hueFor,
    initialsFor,
    pluralize,
    isRealMessage,
    getParticipants,
    countMessages,
    safeUrl,
    fillAvatar,
    renderMessages,
    renderParticipants,
    buildAuthorIndex,
    buildChatListItem
  };
}

export type ViewerCore = ReturnType<typeof createViewerCore>;
