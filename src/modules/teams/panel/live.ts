import type { Result } from "../../../core/messages.ts";
import type { PanelContext } from "../../../sidepanel/types.ts";
import { teamsMessage } from "../protocol.ts";
import { element } from "./tabSupport.ts";

const sources = {
  messages: { tool: "teams_search_messages", placeholder: "Find a message", required: true },
  chats: { tool: "teams_list_chats", placeholder: "Filter by chat or person", required: false },
  directory: { tool: "teams_list_teams", placeholder: "Filter by team or channel", required: false },
  people: { tool: "teams_find_people", placeholder: "Enter a name or email", required: true },
  meetings: { tool: "teams_list_meetings", placeholder: "Filter by meeting or organizer", required: false },
  transcripts: { tool: "teams_search_transcripts", placeholder: "Find words spoken in meetings", required: true }
};

type Source = keyof typeof sources;
type Row = {
  id?: string; title?: string | null; name?: string | null; conversationId?: string | null;
  topic?: string; channel?: string; text?: string; line?: string; before?: string;
  from?: string | { name: string | null } | null; time?: string | null;
  lastMessage?: { preview: string; time?: string | null } | null; unread?: boolean;
  email?: string | null; jobTitle?: string; department?: string; office?: string;
  channels?: { id: string; name: string | null }[]; files?: { name: string | null; url: string | null }[];
  replies?: Row[]; attendees?: string[]; start?: string | null; end?: string | null;
  recording?: string | null; transcript?: boolean; callId?: string; meeting?: string | null; hasTranscript?: boolean;
};
type Page = { items?: Row[]; messages?: Row[]; nextOffset?: number | null; nextCursor?: string | null; partial?: boolean; namesUnavailable?: boolean };
type Tab = { tabId: number; title?: string; services: string[] };
type Request = { tool: string; input: Record<string, unknown> };

const node = <K extends keyof HTMLElementTagNameMap>(tag: K, content: string, className?: string) => {
  const el = document.createElement(tag);
  el.textContent = content;
  if (className) el.className = className;
  return el;
};

function formatTime(value?: string | null) {
  if (!value) return "";
  const date = new Date(value);
  return Number.isNaN(+date) ? "" : new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" }).format(date);
}

function httpsLink(value: string | null | undefined, label: string) {
  if (!value) return null;
  try {
    const url = new URL(value);
    if (url.protocol !== "https:" || url.username || url.password) return null;
    const link = node("a", label);
    link.href = url.href;
    link.target = "_blank";
    link.rel = "noreferrer noopener";
    return link;
  } catch {
    return null;
  }
}

export function mountLiveTeams(context: PanelContext) {
  const form = element<HTMLFormElement>("teams-live-form");
  const tab = element<HTMLSelectElement>("teams-live-tab");
  const source = element<HTMLSelectElement>("teams-live-source");
  const query = element<HTMLInputElement>("teams-live-query");
  const unread = element<HTMLInputElement>("teams-live-unread");
  const unreadField = element("teams-live-unread-field");
  const search = element<HTMLButtonElement>("teams-live-search");
  const status = element("teams-live-status");
  const results = element("teams-live-results");
  const list = element("teams-live-list");
  const back = element<HTMLButtonElement>("teams-live-results-back");
  const more = element<HTMLButtonElement>("teams-live-more");
  let generation = 0;
  let current: Request | undefined;
  let continuation: { cursor: string } | { offset: number } | undefined;
  let previous: { request: Request; continuation?: typeof continuation; nodes: ChildNode[]; statusText: string } | undefined;

  async function call<T>(request: Request): Promise<T> {
    const reply = await context.sendToBackground<Result<T>>(teamsMessage("liveBrowse", request));
    if (!reply?.ok) throw new Error(reply?.error ?? "The Teams browser did not respond.");
    return reply.data;
  }

  function updateForm() {
    const kind = source.value as Source;
    query.placeholder = sources[kind].placeholder;
    query.required = sources[kind].required;
    unreadField.hidden = kind !== "chats";
    search.textContent = sources[kind].required ? "Search" : "Browse";
  }

  function browseDetail(tool: string, input: Record<string, unknown>) {
    if (!current) return;
    previous = {
      request: current, continuation, nodes: [...list.childNodes], statusText: status.textContent ?? ""
    };
    back.hidden = false;
    void run({ tool, input: { tabId: current.input.tabId, ...input } });
  }

  function renderRow(row: Row, tool: string) {
    const item = node("li", "", "utility-card");
    const sender = typeof row.from === "string" ? row.from : row.from?.name;
    const label = row.title ?? row.name ?? row.topic ?? row.channel ?? row.meeting ?? sender ??
      (row.callId ? formatTime(row.start) || "Meeting occurrence" : row.id ?? "Teams result");
    item.append(node("h3", label, "utility-card__title"));
    const meta = [row.unread ? "Unread" : "", row.email, row.jobTitle, row.department, row.office,
      formatTime(row.time ?? row.lastMessage?.time ?? (row.callId ? null : row.start))].filter(Boolean).join(" · ");
    if (meta) item.append(node("p", meta, "teams-live-meta"));
    if (row.before) item.append(node("p", row.before, "teams-live-meta"));
    const description = row.line ?? row.text ?? row.lastMessage?.preview;
    if (description) item.append(node("p", description, "utility-card__body"));
    if (row.attendees?.length) item.append(node("p", "Attendees: " + row.attendees.join(", "), "teams-live-meta"));
    if (row.transcript || row.hasTranscript) item.append(node("p", "Transcript available", "teams-live-meta"));
    const recording = httpsLink(row.recording, "Open recording");
    if (recording) item.append(recording);
    for (const file of row.files ?? []) {
      const link = httpsLink(file.url, file.name || "Shared file");
      if (link) item.append(link);
    }
    const conversation = row.conversationId ?? (tool === "teams_list_chats" ? row.id : undefined);
    if (conversation) {
      const button = node("button", "Read conversation", "button button--subtle");
      button.type = "button";
      button.addEventListener("click", () => browseDetail("teams_read_messages", { conversation }));
      item.append(button);
    }
    if (tool === "teams_list_meetings" && row.id) {
      const button = node("button", "View occurrences", "button button--subtle");
      button.type = "button";
      button.addEventListener("click", () => browseDetail("teams_get_meeting", { meeting: row.id }));
      item.append(button);
    }
    if (row.channels?.length) {
      const channels = node("ul", "");
      for (const channel of row.channels) {
        const li = node("li", "");
        const button = node("button", channel.name ?? "Channel", "button button--subtle");
        button.type = "button";
        button.addEventListener("click", () => browseDetail("teams_read_messages", { conversation: channel.id }));
        li.append(button);
        channels.append(li);
      }
      item.append(channels);
    }
    if (row.replies?.length) {
      const replies = node("ul", "");
      replies.append(...row.replies.map(reply => renderRow(reply, "teams_reply")));
      item.append(replies);
    }
    return item;
  }

  async function run(request: Request, append = false) {
    const sequence = ++generation;
    current = request;
    const next = append ? continuation : undefined;
    if (!append) {
      list.replaceChildren();
      continuation = undefined;
    }
    more.hidden = true;
    results.setAttribute("aria-busy", "true");
    search.disabled = true;
    more.disabled = true;
    status.textContent = append ? "Loading more…" : "Reading Teams…";
    try {
      const data = await call<Page>({ ...request, input: { ...request.input, ...next } });
      if (sequence !== generation) return;
      const items = data.items ?? data.messages ?? [];
      list.append(...items.map(row => renderRow(row, request.tool)));
      continuation = data.nextCursor ? { cursor: data.nextCursor }
        : data.nextOffset != null ? { offset: data.nextOffset } : undefined;
      more.hidden = !continuation;
      const count = list.childElementCount;
      status.textContent = count ? `${count} ${count === 1 ? "result" : "results"}` : "No matches.";
      if (data.partial) status.textContent += " Some meeting history or transcripts could not be searched.";
      if (data.namesUnavailable) status.textContent += " Some names may be unavailable.";
    } catch (error) {
      if (sequence !== generation) return;
      status.textContent = error instanceof Error ? error.message : String(error);
      more.hidden = !next;
    } finally {
      if (sequence === generation) {
        results.setAttribute("aria-busy", "false");
        search.disabled = !tab.value;
        more.disabled = false;
      }
    }
  }

  async function refreshTabs() {
    if (current || previous) return;
    const sequence = ++generation;
    search.disabled = true;
    try {
      const [active, data] = await Promise.all([
        context.activeTab(), call<{ tabs: Tab[] }>({ tool: "teams_connection_status", input: {} })
      ]);
      if (sequence !== generation) return;
      if (!data.tabs.length) {
        tab.replaceChildren(new Option("Open Microsoft Teams in Chrome", ""));
        status.textContent = "Open a signed-in Teams tab to search.";
        return;
      }
      const selected = tab.value || String(active?.id ?? "");
      tab.replaceChildren(...data.tabs.map(item => new Option(item.title || "Microsoft Teams", String(item.tabId))));
      if ([...tab.options].some(option => option.value === selected)) tab.value = selected;
      status.textContent = data.tabs.find(item => String(item.tabId) === tab.value)?.services.length
        ? "" : "Use or reload the selected Teams tab to connect.";
      search.disabled = false;
    } catch (error) {
      if (sequence === generation) status.textContent = error instanceof Error ? error.message : String(error);
    }
  }

  function closeDetail() {
    if (!previous) return false;
    generation++;
    current = previous.request;
    continuation = previous.continuation;
    list.replaceChildren(...previous.nodes);
    status.textContent = previous.statusText;
    previous = undefined;
    back.hidden = true;
    more.hidden = !continuation;
    more.disabled = false;
    search.disabled = false;
    results.setAttribute("aria-busy", "false");
    return true;
  }

  form.addEventListener("submit", event => {
    event.preventDefault();
    if (!tab.value) return;
    const kind = source.value as Source;
    previous = undefined;
    back.hidden = true;
    const input: Record<string, unknown> = { tabId: Number(tab.value) };
    if (query.value.trim()) input.query = query.value.trim();
    if (kind === "chats") input.unreadOnly = unread.checked;
    void run({ tool: sources[kind].tool, input });
  });
  source.addEventListener("change", updateForm);
  back.addEventListener("click", closeDetail);
  more.addEventListener("click", () => { if (current && continuation) void run(current, true); });
  updateForm();

  return {
    open: () => void refreshTabs(),
    back: closeDetail,
    close() {
      generation++;
      current = undefined;
      previous = undefined;
      continuation = undefined;
      back.hidden = true;
      more.hidden = true;
      results.setAttribute("aria-busy", "false");
      list.replaceChildren();
      status.textContent = "";
    }
  };
}
