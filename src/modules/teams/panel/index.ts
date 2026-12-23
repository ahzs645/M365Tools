/**
 * Teams side-panel tools, ported from the Teams Chat Exporter toolbar popup:
 * Chat export (with Advanced settings), Chat viewer and My meetings.
 *
 * Tab messages (module "teams"): getState (polled while Chat export is
 * shown), extractActiveChat. Progress arrives as `extractionProgress`
 * broadcasts from the content script.
 */
import "./panel.css";

import { mountLiveTeams } from "./live.ts";
import { MODULES } from "../../../core/modules.ts";
import type { PanelContext, PanelModule } from "../../../sidepanel/types.ts";
import { teamsMessage, type ExtractionProgress } from "../protocol.ts";
import {
  RegionRenderer,
  ackFailed,
  classifyUrl,
  element,
  isDisabled,
  pollWhileShown,
  reconnectTab,
  setBusy,
  setDisabled,
  setStatus,
  shouldReconnect,
  unreachableMessage,
  type Site
} from "./tabSupport.ts";

const TOOL_EXPORT = "teams-chat-export";
const TOOL_VIEWER = "teams-chat-viewer";
const TOOL_MEETINGS = "teams-meetings";

const ICONS = {
  chat: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M20 12.5a7.5 7.5 0 0 1-11.2 6.5L4 20l1.1-4.3A7.5 7.5 0 1 1 20 12.5z"/><path d="M12.5 9v6"/><path d="m9.75 12.25 2.75 2.75 2.75-2.75"/></svg>`,
  viewer: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16"/><path d="M12.5 9h5"/><path d="M12.5 12.5h5"/><path d="M12.5 16h3"/></svg>`,
  meetings: `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="3.5" y="5" width="17" height="15" rx="2"/><path d="M3.5 10h17"/><path d="M8 3v4"/><path d="M16 3v4"/><path d="M8 14h3"/><path d="M8 17h6"/></svg>`
};

// Storage keys kept from Teams Chat Exporter.
const PAGE_SIZE_KEY = "teamsChatApiPageSize";
const MAX_PAGES_KEY = "teamsChatApiMaxPages";
const SAVED_KEY = "savedExtractions";
const SAVED_META_KEY = "savedExtractionsMeta";
const LEGACY_KEY = "teamsChatData";

const NO_CHAT = /^no chat (open|selected)$/i;

interface ChatModel {
  site: Site;
  reachable: boolean;
  chatName: string | null;
}

let context: PanelContext;

// ---------------------------------------------------------------------------
// Chat export
// ---------------------------------------------------------------------------

export let extractChatFromLauncher: (tabId: number) => Promise<void>;

function mountChatExport(): void {
  const el = {
    card: element("teams-page-card"),
    pageLabel: element("teams-page-label"),
    pageBadge: element("teams-page-badge"),
    chatCard: element("teams-chat-card"),
    extract: element<HTMLButtonElement>("teams-extract-button"),
    extractHint: element("teams-extract-hint"),
    progress: element("teams-progress"),
    progressBar: element<HTMLProgressElement>("teams-progress-bar"),
    progressText: element("teams-progress-text"),
    status: element("teams-chat-status"),
    moduleNote: element("teams-chat-module-note")
  };

  const regions = new RegionRenderer();
  let currentTab: chrome.tabs.Tab | undefined;
  let model: ChatModel = { site: "loading", reachable: false, chatName: null };
  let extracting = false;
  let extractTabId: number | null = null;
  let watchdog: number | undefined;

  const render = (force = false) => {
    const m = model;
    let tone = "neutral";
    let label: string;
    let badge = "";
    if (m.site === "loading") label = "Checking page…";
    else if (m.site === "other") label = "Not a Teams page";
    else if (!m.reachable) {
      tone = "warning";
      label = "Reload the page to connect";
      badge = "Not connected";
    } else if (m.site === "teams" && m.chatName) {
      tone = "success";
      label = `Teams chat: ${m.chatName}`;
      badge = "Chat open";
    } else if (m.site === "teams") label = "Teams: no chat open";
    else label = "No chat on this page";

    regions.render("chip", null, { tone, label, badge }, (v) => {
      el.pageLabel.textContent = v.label;
      el.pageLabel.title = v.label;
      el.pageBadge.dataset.tone = v.tone;
      el.pageBadge.textContent = v.badge;
      el.pageBadge.hidden = !v.badge;
    });

    let hint = "";
    if (m.site === "loading") hint = "";
    else if (m.site !== "teams") hint = "Open a chat in Microsoft Teams on the web to export it.";
    else if (!m.reachable) hint = "Check the extension’s site access for this Teams tab, then reload the page.";
    else if (!m.chatName) hint = "Open a chat or channel in Teams first.";

    regions.render(
      "chat",
      el.chatCard,
      { enabled: m.site === "teams" && m.reachable && !!m.chatName, busy: extracting, hint },
      (v) => {
        el.extract.textContent = v.busy ? "Extracting…" : "Extract this chat";
        setDisabled(el.extract, !v.enabled || v.busy);
        setBusy(el.extract, v.busy);
        el.extractHint.textContent = v.hint;
        el.extractHint.hidden = !v.hint;
      },
      force
    );

    // Transcripts and recordings live in the SharePoint & Stream module.
    const sharepointOn = context.settings().modules.sharepoint;
    const note =
      m.site === "stream"
        ? sharepointOn
          ? "For this page's transcript or recording, use the Transcript and Recording tools."
          : `Transcript and recording tools need the ${MODULES.sharepoint.label} module. ${MODULES.sharepoint.label} is turned off in Settings → Modules.`
        : "";
    regions.render("note", null, { note }, (v) => {
      el.moduleNote.textContent = v.note;
      el.moduleNote.hidden = !v.note;
    });
  };

  const readState = (tabId: number) => context.sendToTab<{ currentChat?: unknown }>(tabId, teamsMessage("getState"), { timeoutMs: 3000 });

  const poll = async (reason: "open" | "tick" | "tab") => {
    const tab = await context.activeTab();
    if (reason !== "tick" && tab?.id !== currentTab?.id) {
      model = { site: "loading", reachable: false, chatName: null };
      render();
    }
    currentTab = tab;
    const { site, isTeamsCloud } = classifyUrl(tab?.url);
    const next: ChatModel = { site, reachable: false, chatName: null };
    if (tab?.id !== undefined && site !== "other") {
      let state = await readState(tab.id);
      if (!state.ok && shouldReconnect(tab.id, isTeamsCloud)) {
        await reconnectTab(tab.id);
        state = await readState(tab.id);
      }
      next.reachable = state.ok;
      const name = state.ok && typeof state.response?.currentChat === "string" ? state.response.currentChat.trim() : "";
      if (site === "teams" && name && !NO_CHAT.test(name)) next.chatName = name;
    }
    model = next;
    render();
  };

  const poller = pollWhileShown(context, [TOOL_EXPORT], poll);

  const finishExtraction = () => {
    extracting = false;
    extractTabId = null;
    window.clearTimeout(watchdog);
    el.progressBar.value = 1;
    el.progressBar.max = 1;
    render(true);
  };

  // No progress for a minute: stop showing the button as busy. The page keeps
  // its own toast, so nothing is lost.
  const armWatchdog = () => {
    window.clearTimeout(watchdog);
    watchdog = window.setTimeout(() => {
      if (!extracting) return;
      finishExtraction();
      el.progress.hidden = true;
      setStatus(el.status, "No progress from the page for a while. Check the Teams tab for the extraction status.", "warning");
    }, 60_000);
  };

  chrome.runtime.onMessage.addListener((message: unknown, sender) => {
    const progress = message as ({ module?: unknown; action?: unknown } & Partial<ExtractionProgress>) | null;
    if (!progress || progress.module !== "teams" || progress.action !== "extractionProgress") return false;
    if (extractTabId !== null && sender.tab?.id !== extractTabId) return false;
    const count = typeof progress.count === "number" ? progress.count : 0;
    const text = typeof progress.message === "string" ? progress.message : "";
    el.progress.hidden = false;
    switch (progress.status) {
      case "done":
        finishExtraction();
        el.progressText.textContent = `Opened ${count.toLocaleString()} messages in the viewer.`;
        setStatus(el.status, "Chat extracted. The viewer opened in a new tab.", "success");
        break;
      case "empty":
        finishExtraction();
        el.progressText.textContent = "No messages found";
        setStatus(el.status, "No messages found. Open a chat and let it load, then try again.", "warning");
        break;
      case "error":
        finishExtraction();
        el.progressText.textContent = text || "Extraction failed.";
        setStatus(el.status, text || "Extraction failed.", "error");
        break;
      default:
        el.progressBar.removeAttribute("value");
        el.progressText.textContent = count > 0 ? `${count.toLocaleString()} messages · ${text}` : text || "Extracting messages…";
        if (extracting) armWatchdog();
        break;
    }
    return false;
  });

  extractChatFromLauncher = async (tabId) => {
    if (extracting) return;
    extracting = true;
    extractTabId = tabId;
    render(true);
    setStatus(el.status, "Extracting messages…");
    el.progress.hidden = false;
    el.progressBar.removeAttribute("value");
    el.progressText.textContent = "Looking for messages…";

    const reply = await context.sendToTab(tabId, teamsMessage("extractActiveChat"), { timeoutMs: 8000 });
    if (ackFailed(reply)) {
      finishExtraction();
      el.progress.hidden = true;
      setStatus(el.status, unreachableMessage(reply), "error");
      return;
    }
    setStatus(el.status, "Extracting messages… Progress is shown here and on the page, and the viewer opens when it finishes.", "success");
    armWatchdog();
  };
  el.extract.addEventListener("click", () => {
    if (!isDisabled(el.extract) && currentTab?.id !== undefined) void extractChatFromLauncher(currentTab.id);
  });

  mountAdvancedSettings();

  exportTool.onOpen = () => {
    if (!extracting) {
      setStatus(el.status, "");
      el.progress.hidden = true;
    }
    regions.reset();
    render(true);
    poller.start();
  };
  exportTool.onClose = () => poller.stop();
  context.onSettingsChanged(() => render(true));
}

function mountAdvancedSettings(): void {
  const maxMode = element<HTMLInputElement>("teams-max-mode");
  const pageSize = element<HTMLInputElement>("teams-page-size");
  const maxPages = element<HTMLInputElement>("teams-max-pages");
  const readout = element("teams-max-messages");

  const DEFAULTS = { pageSize: 200, maxPages: 15 };
  const FULL = { pageSize: Number(pageSize.max), maxPages: Number(maxPages.max) };

  const readInputs = () => ({
    pageSize: Math.max(1, Math.min(FULL.pageSize, parseInt(pageSize.value, 10) || DEFAULTS.pageSize)),
    maxPages: Math.max(1, Math.min(FULL.maxPages, parseInt(maxPages.value, 10) || DEFAULTS.maxPages))
  });

  const updateReadout = () => {
    const values = readInputs();
    readout.textContent = `Up to ${(values.pageSize * values.maxPages).toLocaleString()} messages`;
    maxMode.checked = values.pageSize === FULL.pageSize && values.maxPages === FULL.maxPages;
  };

  const load = async () => {
    const stored = await chrome.storage.local.get([PAGE_SIZE_KEY, MAX_PAGES_KEY]);
    pageSize.value = String(stored[PAGE_SIZE_KEY] || DEFAULTS.pageSize);
    maxPages.value = String(stored[MAX_PAGES_KEY] || DEFAULTS.maxPages);
    const values = readInputs();
    pageSize.value = String(values.pageSize);
    maxPages.value = String(values.maxPages);
    updateReadout();
  };

  const save = () => {
    const values = readInputs();
    pageSize.value = String(values.pageSize);
    maxPages.value = String(values.maxPages);
    void chrome.storage.local.set({ [PAGE_SIZE_KEY]: values.pageSize, [MAX_PAGES_KEY]: values.maxPages });
    updateReadout();
  };

  maxMode.addEventListener("change", () => {
    const preset = maxMode.checked ? FULL : DEFAULTS;
    pageSize.value = String(preset.pageSize);
    maxPages.value = String(preset.maxPages);
    save();
  });
  pageSize.addEventListener("change", save);
  maxPages.addEventListener("change", save);
  pageSize.addEventListener("input", updateReadout);
  maxPages.addEventListener("input", updateReadout);

  void load();
}

// ---------------------------------------------------------------------------
// Chat viewer
// ---------------------------------------------------------------------------

const PREFIX_RE = /^\[([^\]]*\d[^\]]*)\]\s*([\s\S]+)$/;

function mountViewer(): void {
  const list = element("teams-recent-list");
  const empty = element("teams-recent-empty");

  const renderRecent = async () => {
    const stored = await chrome.storage.local.get([SAVED_KEY, SAVED_META_KEY, LEGACY_KEY]);
    const saved = (stored[SAVED_KEY] ?? {}) as Record<string, unknown>;
    const legacy = (stored[LEGACY_KEY] ?? {}) as Record<string, unknown>;
    const meta = (stored[SAVED_META_KEY] ?? {}) as Record<string, { name?: string } | undefined>;
    const useLegacy = Object.keys(saved).length === 0;
    const keys = Object.keys(useLegacy ? legacy : saved).reverse().slice(0, 8);
    list.replaceChildren(
      ...keys.map((key) => {
        const match = key.match(PREFIX_RE);
        const title = meta[key]?.name || (match ? match[2] : key);
        const item = document.createElement("li");
        const button = document.createElement("button");
        button.type = "button";
        button.className = "teams-recent__item";
        const name = document.createElement("strong");
        name.textContent = title;
        button.append(name);
        if (match) {
          const when = document.createElement("small");
          when.textContent = `Saved ${match[1]}`;
          button.append(when);
        }
        button.title = `Open ${title} in the viewer`;
        // Legacy-only entries are not in savedExtractions, so ?select would not find them.
        button.addEventListener("click", () => void context.openPage("teams", "results", useLegacy ? {} : { select: key }));
        item.append(button);
        return item;
      })
    );
    empty.hidden = keys.length > 0;
  };

  element("teams-open-viewer").addEventListener("click", () => void context.openPage("teams", "results"));

  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== "local" || context.currentTool() !== TOOL_VIEWER) return;
    if (changes[SAVED_KEY] || changes[SAVED_META_KEY] || changes[LEGACY_KEY]) void renderRecent();
  });
  viewerTool.onOpen = () => void renderRecent();
}

// ---------------------------------------------------------------------------
// My meetings
// ---------------------------------------------------------------------------

function mountMeetings(): void {
  const hint = element("teams-meetings-hint");

  const update = async () => {
    const tab = await context.activeTab();
    element<HTMLButtonElement>("teams-open-meetings").disabled = classifyUrl(tab?.url).site !== "teams";
    hint.textContent =
      classifyUrl(tab?.url).site === "teams"
        ? "Uses the Teams tab that is open now to read your Calendar and Meeting Chats."
        : "Switch to the Teams web app tab first. My meetings reads your Calendar and Meeting Chats from it.";
  };

  element("teams-open-meetings").addEventListener("click", async () => {
    const tab = await context.activeTab();
    if (tab?.id !== undefined && classifyUrl(tab.url).site === "teams") {
      await context.openPage("teams", "meetings", { tab: String(tab.id) });
    }
  });

  context.onActiveTabChanged(() => {
    if (context.currentTool() === TOOL_MEETINGS) void update();
  });
  meetingsTool.onOpen = () => void update();
}

// ---------------------------------------------------------------------------

const exportTool: PanelModule["tools"][number] = {
  id: TOOL_EXPORT,
  title: "Chat export",
  subtitle: "Extract the open Teams chat or channel and open it in the viewer.",
  icon: ICONS.chat,
  searchTerms: "export extract chat channel messages json csv txt html history"
};

const viewerTool: PanelModule["tools"][number] = {
  id: TOOL_VIEWER,
  title: "Chat viewer",
  subtitle: "See, search and export chats you've extracted.",
  icon: ICONS.viewer,
  searchTerms: "viewer results saved chats export json csv txt html"
};

const meetingsTool: PanelModule["tools"][number] = {
  id: TOOL_MEETINGS,
  title: "My meetings",
  subtitle: "Find one-off and recurring meetings in Teams and open their recaps.",
  icon: ICONS.meetings,
  searchTerms: "meetings calendar recap recurring series transcripts"
};

const liveTool: PanelModule["tools"][number] = {
  id: "teams-live",
  title: "Search & browse Teams",
  subtitle: "Find messages, chats, channels, people, meetings and transcripts.",
  icon: ICONS.chat,
  searchTerms: "search unread chat channel people meeting transcripts directory"
};

const orgTool: PanelModule["tools"][number] = {
  id: "teams-org-explorer",
  title: "Org explorer",
  subtitle: "Browse positions, departments, and people from a Microsoft Entra export.",
  icon: ICONS.viewer,
  searchTerms: "organization directory people positions roles job titles department entra azure",
  page: "org"
};

export const teamsPanel: PanelModule = {
  module: "teams",
  tools: [liveTool, orgTool, exportTool, viewerTool, meetingsTool],
  mount(panelContext) {
    context = panelContext;
    const live = mountLiveTeams(context);
    liveTool.onOpen = live.open;
    liveTool.onBack = live.back;
    liveTool.onClose = live.close;
    mountChatExport();
    mountViewer();
    mountMeetings();
  }
};
