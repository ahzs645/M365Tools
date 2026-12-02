/*
 * My meetings (port of Teams Chat Exporter's meetings.html/meetings.js).
 *
 * Talks to the Teams tab given by ?tab=<id>:
 *   module "teams":      meetings:calendar, meetings:listCalendar, meetings:moveCalendar,
 *                        meetings:reconnectCalendar, meetings:openCalendarEntry,
 *                        meetings:listChats, meetings:stopChatScan, meetings:openChatEntry,
 *                        meetings:recapDetails
 *   module "sharepoint": getRecapOccurrences, startBatchTranscript (series transcripts)
 * and listens for meetings:chatProgress / meetings:seriesResult broadcasts from that tab.
 */
import "../shared/tokens.css";
import "./meetings.css";

import { MODULES } from "../../../../core/modules.ts";
import { SETTINGS_STORAGE_KEY, loadSettings, mergeSettings } from "../../../../core/featureFlags.ts";
import type { ModuleMessage } from "../../../../core/messages.ts";
import { chromeStore } from "../../../../shared/chrome.ts";
import { followShellTheme } from "../shared/theme.ts";
import { sharepointMessage, teamsMessage } from "../../protocol.ts";

type MeetingSource = "calendar" | "chat";
type MeetingType = "one-off" | "series" | "unknown";

interface MeetingItem {
  id: string;
  source: MeetingSource;
  type: MeetingType;
  title: string;
  when?: string;
  organizer?: string;
  /** yyyy-mm-dd, Calendar entries only. */
  date?: string;
  /** Calendar view the entry was found in. */
  view?: string;
}

interface CalendarSnapshot {
  view: string;
  items: MeetingItem[];
  hasPrevious?: boolean;
  previousEnd?: string;
}

interface ChatList {
  items: MeetingItem[];
  moreAvailable?: boolean;
}

interface OccurrenceResult {
  label: string;
  retrieved?: boolean;
  speakers?: string[];
}

interface RecapDetails {
  series?: boolean;
  aiSummary?: boolean;
  recording?: boolean;
  transcript?: boolean;
  occurrence?: string;
  speakerCount?: number;
  speakers?: string[];
}

interface MeetingDetails extends RecapDetails {
  checked?: boolean;
  message?: string;
  exported?: OccurrenceResult[];
  occurrences?: string[];
  recurring?: boolean;
  inventoryError?: string;
}

interface Scan {
  id: string;
  earliest: string;
  views: number;
  cancelled: boolean;
  readingChats?: boolean;
}

type MeetingsVerb =
  | "calendar"
  | "listCalendar"
  | "moveCalendar"
  | "reconnectCalendar"
  | "openCalendarEntry"
  | "listChats"
  | "stopChatScan"
  | "openChatEntry"
  | "recapDetails";

class NoReplyError extends Error {
  readonly noReply = true;
}

followShellTheme();

function $<T extends HTMLElement = HTMLElement>(id: string): T {
  const found = document.getElementById(id);
  if (!found) throw new Error(`My meetings element #${id} is missing.`);
  return found as T;
}

const status = $("status");
const search = $<HTMLInputElement>("query");
const source = $<HTMLSelectElement>("source");
const type = $<HTMLSelectElement>("type");
const history = $<HTMLSelectElement>("history");
const oldest = $<HTMLInputElement>("oldest");
const dateField = $("dateField");
const progress = $("scanProgress");
const progressLabel = $("scanLabel");
const progressDetails = $("scanDetails");
const bar = $<HTMLProgressElement>("scanBar");
const stop = $<HTMLButtonElement>("stopScan");
const list = $("meetings");
const refresh = $<HTMLButtonElement>("refresh");
const inspect = $<HTMLButtonElement>("inspectMeetings");
const tabParam = new URL(location.href).searchParams.get("tab");
const tabId = /^\d+$/.test(tabParam || "") ? Number(tabParam) : null;
const names: Record<MeetingSource, string> = { calendar: "Calendar", chat: "Meeting Chats" };
const groups: Record<MeetingType, string> = { "one-off": "One-off meetings", series: "Recurring meetings", unknown: "Meeting chats to check" };
const detailsByMeeting = new Map<string, MeetingDetails>();
const activeExports = new Map<string, string>();
const keyFor = (item: MeetingItem) => `${item.source}|${item.id}`;
let items: MeetingItem[] = [];
let calendarViews: string[] = [];
let busy = false;
let activeScan: Scan | undefined;

// Series transcripts (occurrence list + batch panel) belong to the SharePoint & Stream module.
let sharepointEnabled = true;
void loadSettings(chromeStore(chrome.storage.local)).then((settings) => {
  sharepointEnabled = settings.modules.sharepoint;
});
chrome.storage.onChanged.addListener((changes, area) => {
  if (area === "local" && changes[SETTINGS_STORAGE_KEY]) {
    sharepointEnabled = mergeSettings(changes[SETTINGS_STORAGE_KEY].newValue).modules.sharepoint;
  }
});
const SHAREPOINT_OFF = `Series transcripts need the ${MODULES.sharepoint.label} module. ${MODULES.sharepoint.label} is turned off in Settings → Modules. Turn it on, reload the Teams tab, then try again.`;

const errorMessage = (error: unknown) => (error instanceof Error ? error.message : String(error));

async function send<T>(message: ModuleMessage, options?: { frameId?: number }, retryMs = 0): Promise<T> {
  if (tabId === null) throw new NoReplyError("Teams did not answer. Reload the Teams tab and reopen My meetings.");
  const deadline = Date.now() + retryMs;
  let response: T | null = null;
  do {
    // No timeout on purpose: chat scans can take minutes. A missing listener rejects at once.
    response = ((await (options ? chrome.tabs.sendMessage(tabId, message, options) : chrome.tabs.sendMessage(tabId, message)).catch(
      () => null
    )) ?? null) as T | null;
    if (response || Date.now() >= deadline) break;
    await new Promise((resolve) => setTimeout(resolve, 200));
  } while (Date.now() < deadline);
  if (!response) throw new NoReplyError("Teams did not answer. Reload the Teams tab and reopen My meetings.");
  return response;
}

async function request<T>(verb: MeetingsVerb, data: Record<string, unknown> = {}, topFrame = true, retryMs = 0): Promise<T> {
  const reply = await send<{ ok?: boolean; error?: string; result: T }>(
    teamsMessage(`meetings:${verb}`, data),
    topFrame ? { frameId: 0 } : undefined,
    retryMs
  );
  if (!reply.ok) throw new Error(reply.error || "The Teams tab needs the updated extension. Reload the page and try again.");
  return reply.result;
}

async function run(work: () => Promise<void>): Promise<void> {
  if (busy || tabId === null) return;
  busy = true;
  refresh.disabled = inspect.disabled = true;
  history.disabled = oldest.disabled = true;
  list.querySelectorAll("button").forEach((button) => {
    button.disabled = true;
  });
  try {
    await work();
  } catch (error) {
    status.textContent = errorMessage(error);
  } finally {
    busy = false;
    refresh.disabled = false;
    inspect.disabled = matchingMeetings().length === 0;
    history.disabled = oldest.disabled = false;
    list.querySelectorAll("button").forEach((button) => {
      button.disabled = false;
    });
  }
}

function duration(label: string | undefined): string {
  const times = [...(label || "").matchAll(/(\d{1,2}):(\d{2})\s*([AP]M)?/gi)];
  if (times.length !== 2) return "";
  const [start, end] = times.map(
    ([, hour, minute, meridiem]) =>
      (meridiem ? (Number(hour) % 12) + (/PM/i.test(meridiem) ? 12 : 0) : Number(hour)) * 60 + Number(minute)
  );
  const minutes = (end - start + 1440) % 1440;
  return minutes >= 60 ? `${Math.floor(minutes / 60)} hr ${minutes % 60} min` : `${minutes} min`;
}

function renderDetails(item: MeetingItem, details: MeetingDetails): HTMLElement | null {
  const panel = document.createElement("details");
  panel.className = "meeting-details";
  const heading = document.createElement("summary");
  heading.textContent =
    details.message ||
    [
      details.checked ? "Meeting details" : "",
      details.occurrences?.length ? `${details.occurrences.length} calls in Teams` : "",
      details.exported
        ? `${details.exported.filter((entry) => entry.retrieved).length} transcripts retrieved`
        : details.series
          ? "Transcript count pending"
          : ""
    ]
      .filter(Boolean)
      .join(" · ");
  panel.append(heading);
  const lines = [
    item.organizer ? `Organizer: ${item.organizer}` : "",
    item.when && duration(item.when) ? `Scheduled duration ${duration(item.when)}` : "",
    details.occurrence ? `Selected call: ${details.occurrence}${duration(details.occurrence) ? ` (${duration(details.occurrence)})` : ""}` : "",
    details.speakerCount ? `${details.speakerCount} speakers in the selected call` : "",
    details.speakers?.length ? `Speaker names shown by Teams: ${details.speakers.join(", ")}` : "",
    details.aiSummary ? "AI summary tab available" : "",
    details.recording ? "Recording available in Teams" : "",
    details.transcript ? "Transcript tab available" : "",
    details.inventoryError || ""
  ].filter(Boolean);
  const occurrences: OccurrenceResult[] = details.exported || details.occurrences?.map((label) => ({ label })) || [];
  for (const entry of occurrences) {
    const outcome =
      entry.retrieved === true ? "Transcript retrieved" : entry.retrieved === false ? "Transcript could not be retrieved" : "Transcript not checked";
    lines.push(
      [entry.label, duration(entry.label), outcome, entry.speakers?.length ? `Speakers: ${entry.speakers.join(", ")}` : ""]
        .filter(Boolean)
        .join(" · ")
    );
  }
  const body = document.createElement("ul");
  for (const line of lines) {
    const entry = document.createElement("li");
    entry.textContent = line;
    body.append(entry);
  }
  if (lines.length) panel.append(body);
  if (lines.length) return panel;
  if (!heading.textContent) return null;
  const summary = document.createElement("p");
  summary.className = "meta meeting-details";
  summary.textContent = heading.textContent;
  return summary;
}

function renderMeeting(item: MeetingItem): HTMLElement {
  const row = document.createElement("li");
  row.className = "meeting";
  const title = document.createElement("h3");
  title.textContent = item.title;
  const meta = document.createElement("p");
  meta.className = "meta";
  meta.textContent = [names[item.source], item.when].filter(Boolean).join(" · ");
  const info = document.createElement("div");
  info.append(title, meta);
  const actions = document.createElement("div");
  actions.className = "actions";
  const commands: Array<[string, "open" | "inspect" | "export"]> = [
    ["Open recap", "open"],
    ["Check details", "inspect"]
  ];
  if (item.type === "series") commands.push(["Series transcripts", "export"]);
  if (item.type === "unknown") commands.push(["Check series", "export"]);
  for (const [caption, action] of commands) {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = caption;
    button.setAttribute("aria-label", [caption, "for", item.title, item.when].filter(Boolean).join(" "));
    button.disabled = busy;
    button.addEventListener("click", () => void run(() => openMeeting(item, action)));
    actions.append(button);
  }
  row.append(info, actions);
  const data = detailsByMeeting.get(keyFor(item));
  if (data) {
    const details = renderDetails(item, data);
    if (details) row.append(details);
  }
  return row;
}

function matchingMeetings(): MeetingItem[] {
  const terms = search.value.trim().toLocaleLowerCase().split(/\s+/);
  return items.filter((item) => {
    const text = [item.title, item.when].join(" ").toLocaleLowerCase();
    return (
      (source.value === "all" || item.source === source.value) &&
      (type.value === "all" || item.type === type.value) &&
      terms.every((term) => text.includes(term))
    );
  });
}

function render(): void {
  const matches = matchingMeetings();
  inspect.disabled = busy || matches.length === 0;
  const nodes: HTMLElement[] = [];
  for (const [key, name] of Object.entries(groups) as Array<[MeetingType, string]>) {
    const rows = matches.filter((item) => item.type === key);
    if (!rows.length) continue;
    const group = document.createElement("section");
    group.className = "meeting-group";
    const heading = document.createElement("h2");
    heading.textContent = name;
    const results = document.createElement("ul");
    results.append(...rows.map(renderMeeting));
    group.append(heading, results);
    nodes.push(group);
  }
  if (!matches.length && items.length) {
    const empty = document.createElement("p");
    empty.textContent = "No meetings match these filters.";
    nodes.push(empty);
  }
  list.replaceChildren(...nodes);
}

const moveCalendar = (direction: "previous" | "next", from: string) =>
  request<CalendarSnapshot>("moveCalendar", { direction, from }, false);

async function connectCalendar(): Promise<CalendarSnapshot> {
  await request("calendar", {}, true, 2000);
  try {
    return await request<CalendarSnapshot>("listCalendar", {}, false, 7000);
  } catch (error) {
    if (!(error instanceof NoReplyError)) throw error;
  }
  await request("reconnectCalendar");
  try {
    return await request<CalendarSnapshot>("listCalendar", {}, false, 15000);
  } catch (error) {
    if (!(error instanceof NoReplyError)) throw error;
    throw new Error("The Outlook Calendar frame did not connect after retrying. Open Calendar on the Teams tab and refresh meetings.");
  }
}

async function navigateToCalendarEntry(item: MeetingItem): Promise<void> {
  let snapshot = await connectCalendar();
  if (snapshot.items.some(({ id }) => id === item.id)) return;
  const currentIndex = calendarViews.indexOf(snapshot.view);
  const wantedIndex = calendarViews.indexOf(item.view ?? "");
  if (currentIndex < 0 || wantedIndex < 0) {
    throw new Error("Calendar moved outside the scanned range. Open the date in Teams or refresh My meetings.");
  }
  const direction = wantedIndex > currentIndex ? "previous" : "next";
  const step = wantedIndex > currentIndex ? 1 : -1;
  const steps = Math.abs(wantedIndex - currentIndex);
  for (let index = currentIndex; index !== wantedIndex; index += step) {
    if (steps > 1) status.textContent = `Opening ${item.title}. Moving through Calendar view ${Math.abs(index - currentIndex) + 1} of ${steps}…`;
    snapshot = await moveCalendar(direction, snapshot.view);
    if (snapshot.view !== calendarViews[index + step]) {
      throw new Error("Calendar navigation changed. Refresh My meetings to find this occurrence again.");
    }
  }
}

async function readMeeting(item: MeetingItem): Promise<MeetingDetails> {
  let navigation: { opened?: boolean };
  if (item.source === "calendar") {
    await navigateToCalendarEntry(item);
    navigation = await request("openCalendarEntry", { id: item.id }, false);
  } else {
    navigation = await request("openChatEntry", { id: item.id });
  }
  if (!navigation.opened) {
    const failure: MeetingDetails = { message: "Teams opened the meeting without a Recap action." };
    detailsByMeeting.set(keyFor(item), failure);
    return failure;
  }
  const recap = await request<RecapDetails | null>("recapDetails");
  if (!recap) throw new Error("Teams opened the meeting. The recap did not finish loading.");
  const previous = detailsByMeeting.get(keyFor(item));
  const details: MeetingDetails = { ...recap, checked: true, exported: previous?.exported };
  if (recap.series) {
    if (!sharepointEnabled) {
      details.inventoryError = `Listing this series' calls needs the ${MODULES.sharepoint.label} module, which is turned off in Settings → Modules.`;
    } else {
      try {
        const inventory = await send<{ error?: string; occurrences?: string[] }>(sharepointMessage("getRecapOccurrences"), { frameId: 0 });
        if (inventory.error) throw new Error(inventory.error);
        details.occurrences = inventory.occurrences;
        const dates = new Set((details.occurrences || []).flatMap((label) => label.match(/\b[A-Za-z]+ \d{1,2}, \d{4}\b/g) || []));
        if (item.source === "chat" && dates.size > 1) {
          details.recurring = true;
          item.type = "series";
        }
      } catch (error) {
        details.inventoryError = errorMessage(error);
      }
    }
  }
  detailsByMeeting.set(keyFor(item), details);
  return details;
}

async function openMeeting(item: MeetingItem, action: "open" | "inspect" | "export"): Promise<void> {
  if (action === "export" && !sharepointEnabled) {
    status.textContent = SHAREPOINT_OFF;
    return;
  }
  status.textContent = `${action === "inspect" ? "Checking" : "Opening"} ${item.title} in Teams…`;
  if (action !== "inspect" && tabId !== null) await chrome.tabs.update(tabId, { active: true });
  const details = await readMeeting(item);
  render();
  if (details.message) {
    status.textContent = details.message;
    return;
  }
  if (action === "export") {
    if (!details.series) {
      status.textContent = "Teams did not offer a meeting occurrence picker for this recap.";
      return;
    }
    const libraryScanId = crypto.randomUUID();
    const panel = await send<{ status?: string; error?: string }>(sharepointMessage("startBatchTranscript", { libraryScanId }), { frameId: 0 });
    if (panel.status !== "panel_opened") throw new Error(panel.error || "Teams Chat Exporter could not open the batch panel.");
    activeExports.set(libraryScanId, keyFor(item));
    status.textContent = "Batch panel opened in Teams. Select Start, then choose ZIP or separate files.";
    return;
  }
  if (action === "inspect") {
    status.textContent = `Details checked for ${item.title}.`;
    return;
  }
  const artifacts = [details.aiSummary ? "AI summary tab" : "", details.transcript ? "Transcript tab" : "", details.series ? "Meeting occurrence picker" : ""].filter(
    Boolean
  );
  status.textContent = artifacts.length ? `Opened in Teams. ${artifacts.join(" · ")}` : "Opened in Teams. No artifact tabs were detected.";
}

async function inspectMeetings(): Promise<void> {
  const matches = matchingMeetings();
  const scan: Scan = { id: "", earliest: "", views: 0, cancelled: false };
  activeScan = scan;
  progress.hidden = bar.hidden = stop.hidden = false;
  stop.disabled = false;
  status.textContent = "Checking listed meetings…";
  let processed = 0;
  let available = 0;
  for (const item of matches) {
    if (scan.cancelled) break;
    showProgress("Checking meeting details", `${processed} of ${matches.length} checked · ${item.title}`, processed, matches.length);
    try {
      const details = await readMeeting(item);
      if (details.checked) available++;
    } catch (error) {
      const previous = detailsByMeeting.get(keyFor(item));
      detailsByMeeting.set(keyFor(item), { ...previous, message: errorMessage(error) });
    }
    processed++;
    render();
  }
  activeScan = undefined;
  stop.hidden = true;
  bar.hidden = scan.cancelled;
  showProgress(scan.cancelled ? "Details check stopped" : "Details check finished", "", processed, matches.length);
  status.textContent = `Checked ${processed} of ${matches.length} results · ${available} recaps with details`;
}

function showProgress(label: string, details: string, value?: number | null, max?: number): void {
  progressLabel.textContent = label;
  progressDetails.textContent = details;
  bar.max = max !== undefined && max > 0 ? max : 1;
  if (typeof value === "number" && Number.isFinite(value)) bar.value = value;
  else bar.removeAttribute("value");
}

function showCalendarProgress(scan: Scan, snapshot: CalendarSnapshot, firstEnd: string | undefined): void {
  const views = calendarViews.length;
  const found = items.length;
  if (!scan.earliest) {
    showProgress("Scanning Calendar", `${views} of ${scan.views} views checked · ${found} events found`, views, scan.views);
    return;
  }
  const first = Date.parse(firstEnd ?? "");
  const last = Date.parse(snapshot.previousEnd ?? "");
  const limit = Date.parse(scan.earliest);
  const span = first - limit;
  const ratio = Number.isFinite(last) && Number.isFinite(span) ? (span > 0 ? Math.min(1, Math.max(0, (first - last) / span)) : 1) : null;
  const next = snapshot.previousEnd ? ` · Next older view ends ${snapshot.previousEnd}` : "";
  showProgress("Scanning Calendar", `Calendar views checked: ${views} · ${found} events found${next}`, ratio, 1);
}

async function scanCalendar(scan: Scan, warnings: string[]): Promise<void> {
  if (scan.cancelled) return;
  let snapshot = await connectCalendar();
  const anchor = snapshot.view;
  const firstEnd = snapshot.previousEnd;
  const seenViews = new Set<string>();
  const seenEvents = new Set<string>();
  while (!seenViews.has(snapshot.view)) {
    seenViews.add(snapshot.view);
    calendarViews.push(snapshot.view);
    for (const event of snapshot.items) {
      if (seenEvents.has(event.id) || (scan.earliest && event.date && event.date < scan.earliest)) continue;
      seenEvents.add(event.id);
      items.push({ ...event, view: snapshot.view });
    }
    if (!scan.cancelled) showCalendarProgress(scan, snapshot, firstEnd);
    if (calendarViews.length === 1 || calendarViews.length % 5 === 0) render();
    if (scan.cancelled || !snapshot.hasPrevious || calendarViews.length >= scan.views) break;
    if (scan.earliest) {
      if (!snapshot.previousEnd) {
        warnings.push("Teams did not show a date for the older Calendar view. Switch to Work week or Week and refresh to search farther.");
        break;
      }
      if (snapshot.previousEnd < scan.earliest) break;
    }
    try {
      snapshot = await moveCalendar("previous", snapshot.view);
    } catch (error) {
      warnings.push(`Calendar stopped early. ${errorMessage(error)}`);
      break;
    }
  }
  if (scan.earliest || scan.cancelled) return;

  try {
    for (let shifts = 0; snapshot.view !== anchor && shifts < scan.views - 1 && !scan.cancelled; shifts++) {
      showProgress(
        "Returning Calendar to its starting view",
        `${shifts} of ${calendarViews.length - 1} views · ${items.length} events found`,
        shifts,
        calendarViews.length - 1
      );
      snapshot = await moveCalendar("next", snapshot.view);
    }
    if (!scan.cancelled && snapshot.view !== anchor) warnings.push("Teams Calendar stayed on the last scanned date.");
  } catch (error) {
    warnings.push(`Teams Calendar could not return to the starting date. ${errorMessage(error)}`);
  }
}

async function refreshMeetings(): Promise<void> {
  const deep = history.value === "deep";
  const scan: Scan = {
    id: crypto.randomUUID(),
    earliest: deep ? oldest.value : "",
    views: deep ? Infinity : Number(history.value),
    cancelled: false
  };
  activeScan = scan;
  items = [];
  calendarViews = [];
  render();
  progress.hidden = false;
  bar.hidden = false;
  stop.hidden = false;
  stop.disabled = false;
  showProgress("Opening Teams Calendar", "");
  status.textContent = "Meeting scan in progress…";

  const warnings: string[] = [];
  let chatCount = 0;
  try {
    await scanCalendar(scan, warnings);
  } catch (error) {
    if (!scan.cancelled) warnings.push(`Calendar: ${errorMessage(error)}`);
  }
  if (!scan.cancelled) {
    scan.readingChats = true;
    showProgress("Scanning Meeting Chats", `${items.length} Calendar events found`);
    try {
      const chats = await request<ChatList>("listChats", { scanId: scan.id, deep });
      chatCount = chats.items.length;
      for (const item of chats.items) {
        const details = detailsByMeeting.get(keyFor(item));
        items.push(details?.recurring ? { ...item, type: "series" } : item);
      }
      if (!scan.cancelled && chats.moreAvailable) {
        warnings.push(
          deep ? "Teams still shows older chats, but its list stopped advancing." : "More chats may be available. Use Back to a date for a deeper scan."
        );
      }
    } catch (error) {
      if (!scan.cancelled) warnings.push(`Meeting Chats: ${errorMessage(error)}`);
    }
  }

  activeScan = undefined;
  stop.hidden = true;
  bar.hidden = scan.cancelled;
  showProgress(scan.cancelled ? "Scan stopped" : warnings.length ? "Scan finished with gaps" : "Scan finished", "", 1, 1);
  render();
  status.textContent = [
    `${items.length} meeting entries found.`,
    `Calendar views scanned: ${calendarViews.length} · Meeting chats found: ${chatCount}`,
    ...warnings
  ].join("\n");
}

interface Broadcast {
  module?: unknown;
  action?: unknown;
  libraryScanId?: unknown;
  occurrences?: unknown;
  scanId?: unknown;
  pages?: unknown;
  count?: unknown;
}

chrome.runtime.onMessage.addListener((raw: unknown, sender) => {
  const message = (raw ?? {}) as Broadcast;
  // seriesResult is sent by the batch transcript panel; accept either tag.
  if (
    message.action === "meetings:seriesResult" &&
    (message.module === "teams" || message.module === "sharepoint") &&
    sender.tab?.id === tabId
  ) {
    const key = activeExports.get(String(message.libraryScanId));
    const details = key ? detailsByMeeting.get(key) : undefined;
    if (details && Array.isArray(message.occurrences)) {
      details.exported = message.occurrences as OccurrenceResult[];
      render();
    }
    return false;
  }
  if (
    !activeScan ||
    message.module !== "teams" ||
    message.action !== "meetings:chatProgress" ||
    sender.tab?.id !== tabId ||
    activeScan.id !== message.scanId ||
    activeScan.cancelled
  ) {
    return false;
  }
  showProgress("Scanning Meeting Chats", `Chat lists checked: ${message.pages} · ${message.count} meeting chats found`);
  return false;
});

function stopActiveScan(): void {
  if (!activeScan || activeScan.cancelled) return;
  activeScan.cancelled = true;
  stop.disabled = true;
  progressLabel.textContent = "Stopping after the current step";
  if (activeScan.readingChats) request("stopChatScan", { scanId: activeScan.id }).catch(() => {});
}

stop.addEventListener("click", stopActiveScan);
window.addEventListener("pagehide", stopActiveScan);

const localNow = new Date();
localNow.setFullYear(localNow.getFullYear() - 1);
oldest.value = [localNow.getFullYear(), String(localNow.getMonth() + 1).padStart(2, "0"), String(localNow.getDate()).padStart(2, "0")].join("-");
history.addEventListener("change", () => {
  dateField.hidden = history.value !== "deep";
});

search.addEventListener("input", render);
source.addEventListener("change", render);
type.addEventListener("change", render);
inspect.addEventListener("click", () => void run(inspectMeetings));
refresh.addEventListener("click", () => {
  if (history.value !== "deep" || oldest.reportValidity()) void run(refreshMeetings);
});
if (tabId === null) {
  status.textContent = "Open the Teams web app and choose My meetings from the M365 Tools side panel on that tab.";
  refresh.disabled = true;
} else {
  void run(refreshMeetings);
}
