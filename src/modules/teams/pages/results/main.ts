/*
 * Chat viewer (port of Teams Chat Exporter's results.html/results.js).
 *
 * Storage contract (chrome.storage.local), unchanged:
 *   savedExtractions      { "[<saved time>] <chat name>": Message[] }   (key format kept for older exports)
 *   savedExtractionsMeta  { <same key>: { name, source: 'extract'|'upload', savedAt, fileName?, originalExtractedAt? } }
 *   teamsChatData         last extraction only; read as a fallback when savedExtractions is empty
 *   viewerSelf            { byConversation: { <chat name>: <author> }, last: <author> }
 *
 * The background opens this page with ?select=<key> after storing an extraction, so the
 * viewer only ever reads conversations from storage and never adds entries of its own.
 */
import "../shared/tokens.css";
import "./style.css";

import { followShellTheme } from "../shared/theme.ts";
import {
  Core,
  describeConversation,
  downloadFile,
  generateCSVExport,
  generateEnhancedJSONExport,
  generateHTMLExport,
  generateTXTExport,
  normalizeUpload,
  timestampSlug,
  type MetaMap,
  type UploadEntry
} from "./exports.ts";
import type { Conversations } from "./viewerCore.ts";

const { pluralize } = Core;

const STORAGE_KEYS = {
  data: "savedExtractions",
  meta: "savedExtractionsMeta",
  legacy: "teamsChatData",
  self: "viewerSelf"
} as const;

interface SelfPrefs {
  byConversation: Record<string, string>;
  last: string | null;
}

followShellTheme();

function $<T extends HTMLElement = HTMLElement>(id: string): T {
  const found = document.getElementById(id);
  if (!found) throw new Error(`Viewer element #${id} is missing.`);
  return found as T;
}

const chatList = $("chat-list");
const chatCount = $("chat-count");
const chatHeader = $("chat-header");
const chatTitle = $("chat-title");
const chatMeta = $("chat-meta");
const chatAvatar = $("chat-avatar");
const messageList = $("message-list");
const emptyState = $("empty-state");
const sidebarHint = $("sidebar-hint");
const fileUpload = $<HTMLInputElement>("file-upload");
const searchInput = $<HTMLInputElement>("global-search-input");
const searchCount = $("search-count");
const searchClear = $("search-clear");
const userSelect = $<HTMLSelectElement>("current-user-select");
const participantsList = $("participants-list");
const exportButton = $<HTMLButtonElement>("export-menu-button");
const clearDataButton = $<HTMLButtonElement>("clear-data-button");
const toastRegion = $("toast-region");
const confirmDialogEl = $<HTMLDialogElement>("confirm-dialog");

let allConversations: Conversations = {};
let metaMap: MetaMap = {};
let selfPrefs: SelfPrefs = { byConversation: {}, last: null };
let currentKey: string | null = null;
let currentUser: string | null = null;
let usingLegacyData = false;

// ---------- Toasts ----------
const showToast = (text: string, tone: "info" | "success" | "error" = "info") => {
  const toast = document.createElement("div");
  toast.className = `toast toast-${tone}`;
  toast.textContent = text;
  toastRegion.appendChild(toast);
  setTimeout(
    () => {
      toast.classList.add("toast-leaving");
      setTimeout(() => toast.remove(), 250);
    },
    tone === "error" ? 7000 : 4000
  );
};

// ---------- Confirm dialog ----------
const confirmDialog = ({ title, body, confirmLabel }: { title: string; body: string; confirmLabel: string }) =>
  new Promise<boolean>((resolve) => {
    $("confirm-title").textContent = title;
    $("confirm-body").textContent = body;
    $("confirm-ok").textContent = confirmLabel;
    const previousFocus = document.activeElement as HTMLElement | null;
    const onClose = () => {
      confirmDialogEl.removeEventListener("close", onClose);
      if (previousFocus && document.contains(previousFocus)) previousFocus.focus();
      resolve(confirmDialogEl.returnValue === "confirm");
    };
    confirmDialogEl.returnValue = "cancel";
    confirmDialogEl.addEventListener("close", onClose);
    confirmDialogEl.showModal();
  });

// ---------- Menus (menu button pattern) ----------
const setupMenu = (button: HTMLElement, menu: HTMLElement) => {
  const items = () => Array.from(menu.querySelectorAll<HTMLElement>('[role="menuitem"]:not([disabled])'));
  const close = (returnFocus: boolean) => {
    if (menu.hidden) return;
    menu.hidden = true;
    button.setAttribute("aria-expanded", "false");
    if (returnFocus) button.focus();
  };
  const open = (focusLast: boolean) => {
    document.querySelectorAll(".menu-list:not([hidden])").forEach((m) => {
      if (m !== menu) m.dispatchEvent(new CustomEvent("menu-close"));
    });
    menu.hidden = false;
    button.setAttribute("aria-expanded", "true");
    const list = items();
    const target = focusLast ? list[list.length - 1] : list[0];
    if (target) target.focus();
  };
  menu.addEventListener("menu-close", () => close(false));
  button.addEventListener("click", () => (menu.hidden ? open(false) : close(false)));
  button.addEventListener("keydown", (event) => {
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      open(event.key === "ArrowUp");
    }
  });
  menu.addEventListener("keydown", (event) => {
    const list = items();
    const index = list.indexOf(document.activeElement as HTMLElement);
    const move = (i: number) => {
      event.preventDefault();
      list[(i + list.length) % list.length].focus();
    };
    switch (event.key) {
      case "ArrowDown":
        move(index + 1);
        break;
      case "ArrowUp":
        move(index - 1);
        break;
      case "Home":
        move(0);
        break;
      case "End":
        move(list.length - 1);
        break;
      case "Escape":
        event.preventDefault();
        close(true);
        break;
      case "Tab":
        close(false);
        break;
      default:
        break;
    }
  });
  menu.addEventListener("click", (event) => {
    if ((event.target as Element | null)?.closest('[role="menuitem"]')) close(true);
  });
  document.addEventListener("pointerdown", (event) => {
    const target = event.target as Node | null;
    if (!menu.hidden && !menu.contains(target) && !button.contains(target)) close(false);
  });
};
setupMenu(exportButton, $("export-menu"));
setupMenu($("more-menu-button"), $("more-menu"));

// ---------- Storage helpers ----------
const storageGet = async (keys: string[]): Promise<Record<string, unknown>> => (await chrome.storage.local.get(keys)) || {};
const storageSet = (values: Record<string, unknown>) => chrome.storage.local.set(values);
const storageRemove = (keys: string[]) => chrome.storage.local.remove(keys);

// Read-modify-write so a stale viewer tab never drops entries another tab just saved.
const mutateConversations = async <T>(mutator: (data: Conversations, meta: MetaMap) => T): Promise<T> => {
  const result = await storageGet([STORAGE_KEYS.data, STORAGE_KEYS.meta]);
  // When only the legacy teamsChatData was shown, promote it into savedExtractions first.
  const data: Conversations = { ...(usingLegacyData ? allConversations : {}), ...((result[STORAGE_KEYS.data] as Conversations) || {}) };
  const meta: MetaMap = { ...((result[STORAGE_KEYS.meta] as MetaMap) || {}) };
  const outcome = mutator(data, meta);
  await storageSet({ [STORAGE_KEYS.data]: data, [STORAGE_KEYS.meta]: meta });
  allConversations = data;
  metaMap = meta;
  usingLegacyData = false;
  return outcome;
};

const orderedKeys = () => Object.keys(allConversations).reverse(); // newest saved first

// ---------- Sidebar ----------
const setRovingItem = (button: HTMLElement | null) => {
  chatList.querySelectorAll<HTMLElement>(".chat-list-item-main, .chat-list-item-delete-button").forEach((b) => {
    b.tabIndex = -1;
  });
  if (!button) return;
  button.tabIndex = 0;
  const del = button.parentElement?.querySelector<HTMLElement>(".chat-list-item-delete-button");
  if (del) del.tabIndex = 0;
};

const findItemButton = (key: string) =>
  Array.from(chatList.querySelectorAll<HTMLElement>(".chat-list-item-main")).find((b) => b.dataset.key === key) || null;

const DELETE_ICON =
  '<svg fill="currentColor" aria-hidden="true" width="16" height="16" viewBox="0 0 20 20"><path d="M8.5 4h3a1.5 1.5 0 0 0-3 0Zm-1 0a2.5 2.5 0 0 1 5 0h5a.5.5 0 0 1 0 1h-1.05l-1.2 10.34A3 3 0 0 1 12.27 18H7.73a3 3 0 0 1-2.98-2.66L3.55 5H2.5a.5.5 0 0 1 0-1h5ZM5.74 15.23A2 2 0 0 0 7.73 17h4.54a2 2 0 0 0 1.99-1.77L15.44 5H4.56l1.18 10.23ZM8.5 7.5c.28 0 .5.22.5.5v6a.5.5 0 0 1-1 0V8c0-.28.22-.5.5-.5Zm3.5.5a.5.5 0 0 0-1 0v6a.5.5 0 0 0 1 0V8Z"/></svg>';

const renderChatList = () => {
  chatList.replaceChildren();
  const keys = orderedKeys();
  chatCount.textContent = keys.length ? String(keys.length) : "";
  keys.forEach((key) => {
    const { title, subtitle, subtitleTitle } = describeConversation(key, metaMap);
    const { item, button } = Core.buildChatListItem({ key, title, subtitle, subtitleTitle });
    button.addEventListener("click", () => selectConversation(key));
    button.addEventListener("focus", () => setRovingItem(button));

    const del = document.createElement("button");
    del.type = "button";
    del.className = "chat-list-item-delete-button icon-button";
    del.setAttribute("aria-label", `Delete ${title}`);
    del.title = "Delete conversation";
    del.innerHTML = DELETE_ICON; // static markup
    del.addEventListener("click", () => void requestDelete(key));
    item.appendChild(del);
    chatList.appendChild(item);
  });
  const activeButton = currentKey ? findItemButton(currentKey) : null;
  setRovingItem(activeButton || chatList.querySelector<HTMLElement>(".chat-list-item-main"));
  markActive();
};

const markActive = () => {
  chatList.querySelectorAll<HTMLElement>(".chat-list-item-main").forEach((b) => {
    const active = b.dataset.key === currentKey;
    b.parentElement?.classList.toggle("active", active);
    if (active) b.setAttribute("aria-current", "true");
    else b.removeAttribute("aria-current");
  });
};

chatList.addEventListener("keydown", (event) => {
  const target = event.target as HTMLElement;
  const buttons = Array.from(chatList.querySelectorAll<HTMLElement>(".chat-list-item-main"));
  const onMain = target.classList.contains("chat-list-item-main");
  const main = target.closest(".chat-list-item")?.querySelector<HTMLElement>(".chat-list-item-main");
  const index = main ? buttons.indexOf(main) : -1;
  if (index === -1) return;
  const targetIndex = ({ ArrowDown: index + 1, ArrowUp: index - 1, Home: 0, End: buttons.length - 1 } as Record<string, number>)[event.key];
  if (targetIndex !== undefined) {
    event.preventDefault();
    const next = buttons[Math.max(0, Math.min(buttons.length - 1, targetIndex))];
    if (next) next.focus();
    return;
  }
  if (onMain && (event.key === "Delete" || event.key === "Backspace")) {
    event.preventDefault();
    const key = buttons[index].dataset.key;
    if (key) void requestDelete(key);
  }
});

const requestDelete = async (key: string) => {
  const { title } = describeConversation(key, metaMap);
  const ok = await confirmDialog({
    title: `Delete “${title}”?`,
    body: "This removes the saved copy from the viewer. It does not affect the chat in Teams.",
    confirmLabel: "Delete"
  });
  if (!ok) return;
  const keysBefore = orderedKeys();
  const position = keysBefore.indexOf(key);
  await mutateConversations((data, meta) => {
    delete data[key];
    delete meta[key];
  });
  const keysAfter = orderedKeys();
  if (currentKey === key) {
    currentKey = keysAfter[Math.min(position, keysAfter.length - 1)] || null;
  }
  refresh();
  const next = currentKey ? findItemButton(currentKey) : null;
  if (next) next.focus();
  showToast(`Deleted “${title}”.`);
};

// ---------- Header & messages ----------
const selfFor = (title: string, participants: Array<{ name: string }>) => {
  const names = participants.map((p) => p.name);
  const stored = selfPrefs.byConversation[title];
  if (stored && names.includes(stored)) return stored;
  if (selfPrefs.last && names.includes(selfPrefs.last)) return selfPrefs.last;
  return null;
};

const renderCurrent = ({ keepScroll = false } = {}) => {
  if (!currentKey || !allConversations[currentKey]) return;
  const messages = allConversations[currentKey];
  const { title, subtitle } = describeConversation(currentKey, metaMap);
  const participants = Core.getParticipants(messages);
  const authorIndex = Core.buildAuthorIndex(participants);
  currentUser = selfFor(title, participants);

  chatTitle.textContent = title;
  chatTitle.title = title;
  Core.fillAvatar(chatAvatar, title);
  chatMeta.textContent = [pluralize(Core.countMessages(messages), "message"), subtitle].filter(Boolean).join(" · ");

  userSelect.replaceChildren(new Option("Not set", ""));
  participants.forEach((p) => userSelect.appendChild(new Option(p.name, p.name, false, p.name === currentUser)));
  userSelect.value = currentUser || "";
  Core.renderParticipants(participantsList, participants, { currentUser, authorIndex });

  const term = searchInput.value.trim();
  const previousScroll = messageList.scrollTop;
  const { matches } = Core.renderMessages(messageList, messages, { currentUser, searchTerm: term, authorIndex });
  searchCount.textContent = term ? (matches ? pluralize(matches, "match", "matches") : "No matches") : "";
  searchClear.hidden = !searchInput.value;
  if (keepScroll) messageList.scrollTop = previousScroll;
  else messageList.scrollTop = term ? 0 : messageList.scrollHeight;
};

const selectConversation = (key: string) => {
  if (!allConversations[key]) return;
  currentKey = key;
  markActive();
  renderCurrent();
};

const refresh = () => {
  const keys = orderedKeys();
  const empty = keys.length === 0;
  if (currentKey && !allConversations[currentKey]) currentKey = null;
  if (!currentKey && !empty) currentKey = keys[0];

  renderChatList();
  emptyState.hidden = !empty;
  chatHeader.hidden = empty;
  messageList.hidden = empty;
  sidebarHint.hidden = keys.length < 2;
  exportButton.disabled = empty;
  clearDataButton.disabled = empty;
  searchInput.disabled = empty;
  if (empty) {
    messageList.replaceChildren();
    searchCount.textContent = "";
    chatList.appendChild(Object.assign(document.createElement("li"), { className: "chat-list-empty", textContent: "Nothing saved yet." }));
  } else {
    renderCurrent();
  }
};

userSelect.addEventListener("change", () => {
  if (!currentKey) return;
  const { title } = describeConversation(currentKey, metaMap);
  const value = userSelect.value || null;
  const byConversation = { ...selfPrefs.byConversation };
  if (value) byConversation[title] = value;
  else delete byConversation[title];
  selfPrefs = { byConversation, last: value || selfPrefs.last };
  // Clearing the choice for this chat should not immediately re-apply the global fallback.
  if (!value) selfPrefs.last = null;
  void storageSet({ [STORAGE_KEYS.self]: selfPrefs });
  renderCurrent({ keepScroll: true });
});

// ---------- Search ----------
searchInput.addEventListener("input", () => renderCurrent());
searchInput.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && searchInput.value) {
    event.preventDefault();
    searchInput.value = "";
    renderCurrent();
  }
});
searchClear.addEventListener("click", () => {
  searchInput.value = "";
  renderCurrent();
  searchInput.focus();
});

// ---------- Upload ----------
const openFilePicker = () => fileUpload.click();
$("upload-button").addEventListener("click", openFilePicker);
$("empty-upload-button").addEventListener("click", openFilePicker);

fileUpload.addEventListener("change", () => {
  const file = fileUpload.files && fileUpload.files[0];
  fileUpload.value = "";
  if (!file) return;
  const reader = new FileReader();
  reader.onerror = () => showToast(`Couldn’t read ${file.name}.`, "error");
  reader.onload = async () => {
    let entries: UploadEntry[];
    try {
      entries = normalizeUpload(JSON.parse(String(reader.result)), file.name);
    } catch (error) {
      console.error("Error parsing JSON:", error);
      showToast(`${file.name} isn’t valid JSON.`, "error");
      return;
    }
    if (!entries.length) {
      showToast(`${file.name} doesn’t contain any chats this viewer understands.`, "error");
      return;
    }
    const now = new Date();
    const stamp = now.toLocaleString();
    const newKeys = await mutateConversations((data, meta) => {
      const keys: string[] = [];
      entries.forEach((entry) => {
        let key = `[${stamp}] ${entry.name}`;
        for (let n = 2; key in data; n += 1) key = `[${stamp} #${n}] ${entry.name}`;
        data[key] = entry.messages;
        meta[key] = {
          name: entry.name,
          source: "upload",
          fileName: file.name,
          savedAt: now.toISOString(),
          ...(entry.originalExtractedAt ? { originalExtractedAt: entry.originalExtractedAt } : {})
        };
        keys.push(key);
      });
      return keys;
    });
    searchInput.value = "";
    currentKey = newKeys[0];
    refresh();
    showToast(`Imported ${pluralize(newKeys.length, "chat")} from ${file.name}.`, "success");
  };
  reader.readAsText(file);
});

// ---------- Export ----------
const exportAll = async (format: string) => {
  const keys = orderedKeys();
  if (!keys.length) {
    showToast("Nothing to export yet. Extract a chat or upload a JSON export first.", "error");
    return;
  }
  const ordered: Conversations = {};
  keys.forEach((k) => {
    ordered[k] = allConversations[k];
  });
  const slug = timestampSlug();
  try {
    if (format === "json") {
      downloadFile(generateEnhancedJSONExport(ordered, metaMap), `teams-chat-export-${slug}.json`, "application/json");
    } else if (format === "csv") {
      downloadFile(generateCSVExport(ordered), `teams-chat-export-${slug}.csv`, "text/csv");
    } else if (format === "txt") {
      downloadFile(generateTXTExport(ordered), `teams-chat-export-${slug}.txt`, "text/plain");
    } else if (format === "html") {
      downloadFile(await generateHTMLExport(ordered, metaMap, keys), `teams-chat-export-${slug}.html`, "text/html");
    }
    showToast(`Exported ${pluralize(keys.length, "chat")} as ${format.toUpperCase()}.`, "success");
  } catch (error) {
    console.error("Export failed:", error);
    showToast(`Export failed: ${error instanceof Error ? error.message : String(error)}`, "error");
  }
};
$("export-menu").addEventListener("click", (event) => {
  const item = (event.target as Element | null)?.closest<HTMLElement>("[data-export]");
  if (item?.dataset.export) void exportAll(item.dataset.export);
});

// ---------- Clear all ----------
clearDataButton.addEventListener("click", async () => {
  const count = Object.keys(allConversations).length;
  const ok = await confirmDialog({
    title: "Clear all data?",
    body: `This permanently removes ${pluralize(count, "saved chat")} and your “You” choices from this browser. Export first if you want to keep a copy.`,
    confirmLabel: "Clear all data"
  });
  if (!ok) return;
  await storageRemove([STORAGE_KEYS.data, STORAGE_KEYS.meta, STORAGE_KEYS.legacy, STORAGE_KEYS.self]);
  allConversations = {};
  metaMap = {};
  selfPrefs = { byConversation: {}, last: null };
  currentKey = null;
  searchInput.value = "";
  refresh();
  showToast("All saved chats were cleared.");
});

// ---------- Loading ----------
const load = async () => {
  const result = await storageGet([STORAGE_KEYS.data, STORAGE_KEYS.meta, STORAGE_KEYS.legacy, STORAGE_KEYS.self]);
  const saved = (result[STORAGE_KEYS.data] as Conversations) || {};
  const legacy = (result[STORAGE_KEYS.legacy] as Conversations) || {};
  usingLegacyData = Object.keys(saved).length === 0 && Object.keys(legacy).length > 0;
  allConversations = usingLegacyData ? legacy : saved;
  metaMap = (result[STORAGE_KEYS.meta] as MetaMap) || {};
  const self = (result[STORAGE_KEYS.self] as Partial<SelfPrefs>) || {};
  selfPrefs = { byConversation: self.byConversation || {}, last: self.last || null };
};

chrome.storage.onChanged.addListener((changes, area) => {
  if (area !== "local" || !(changes[STORAGE_KEYS.data] || changes[STORAGE_KEYS.meta])) return;
  const nextData = changes[STORAGE_KEYS.data] ? ((changes[STORAGE_KEYS.data].newValue as Conversations) || {}) : allConversations;
  if (changes[STORAGE_KEYS.meta]) metaMap = (changes[STORAGE_KEYS.meta].newValue as MetaMap) || {};
  const before = Object.keys(allConversations).join("\n");
  allConversations = nextData;
  usingLegacyData = false;
  if (Object.keys(allConversations).join("\n") !== before) refresh();
});

const params = new URLSearchParams(location.search);
void load().then(() => {
  const requested = params.get("select");
  if (requested && allConversations[requested]) currentKey = requested;
  refresh();
});
