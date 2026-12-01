/**
 * My meetings: reads Teams' Meeting chats rail and the Outlook calendar frame
 * that Teams hosts, and opens a meeting's recap.
 *
 * Runs as `teams/content/meetings.js` in the Teams top frame and in the
 * Outlook calendar frame (`https://outlook.office.com/hosted/calendar/*`).
 * Answers `{ module: "teams", action: "meetings:*" }` from the extension with
 * `{ ok: true, result }` or `{ ok: false, error }`.
 */
import { teamsMessage } from "../protocol.ts";

export interface MeetingChatItem {
  id: string;
  title: string;
  source: "chat";
  type: "unknown";
}

export interface CalendarItem {
  id: string;
  title: string;
  when: string;
  date: string | null;
  organizer?: string;
  source: "calendar";
  type: "series" | "one-off";
}

export interface CalendarSnapshot {
  view: string;
  previousEnd: string | null;
  hasPrevious: boolean;
  items: CalendarItem[];
}

export interface MeetingChatsResult {
  items: MeetingChatItem[];
  moreAvailable: boolean;
}

export interface RecapDetails {
  series: boolean;
  occurrence: string | undefined;
  speakers: string[];
  speakerCount: number | null;
  recording: boolean;
  transcript: boolean;
  aiSummary: boolean;
}

interface ChatRow {
  id: string;
  title: string;
  source: "chat";
  row: HTMLElement;
}

interface CalendarRow extends CalendarItem {
  row: HTMLElement;
}

interface CalendarNavigation {
  previous: HTMLButtonElement;
  next: HTMLButtonElement;
  view: string;
}

export interface MeetingDiscoveryOptions {
  /** Checked on every message; the listener stays silent while it returns false. */
  isEnabled(): boolean;
}

export function installMeetingDiscovery(options: MeetingDiscoveryOptions): void {
  const calendarFrame = location.hostname === "outlook.office.com";
  const picker =
    '[data-testid="intelligent-recap-instance-select-dropdown"], [data-testid="intelligent-recap-call-select-dropdown"]';
  const chatRail = '[data-testid="simple-collab-dnd-rail"]';
  const maxChatPages = 15;
  const chatRows = '[data-testid="list-item"][role="treeitem"][data-item-type="chat"]';
  const meetingFilter = '[data-testid="simple-collab-left-rail-sticky-filter-toggle-button-MEETINGS"]';
  const calendarEvents = '[role="button"][aria-label][aria-description]';
  const recapTab = '[id="com.microsoft.chattabs.recap"]';
  const artifactTabs = {
    aiSummary: '[role="tab"][data-tid="AINotes"]',
    transcript: '[role="tab"][data-tid="Transcript"]'
  };
  const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));
  const visible = (node: Element | null | undefined): node is HTMLElement =>
    !!node && node.getClientRects().length > 0 && !node.closest('[aria-hidden="true"], [hidden]');
  const all = <T extends HTMLElement = HTMLElement>(selector: string): T[] =>
    [...document.querySelectorAll<T>(selector)].filter(visible);
  const find = <T extends HTMLElement = HTMLElement>(selector: string): T | undefined => all<T>(selector)[0];
  const label = (node: HTMLElement | null | undefined): string =>
    node?.getAttribute("aria-label")?.trim() || node?.innerText?.trim() || "";

  async function waitFor<T>(check: () => T, timeout = 6000): Promise<T | null> {
    const end = Date.now() + timeout;
    do {
      const result = check();
      if (result) return result;
      await sleep(150);
    } while (Date.now() < end);
    return null;
  }

  async function openApp(name: string): Promise<void> {
    const button = find(`button[aria-label="${name}"]`);
    if (!button) throw new Error(`Teams did not show the ${name} app. Sign in and open Teams first.`);
    if (button.getAttribute("aria-pressed") !== "true" && button.getAttribute("aria-checked") !== "true") button.click();
  }

  function currentChats(): ChatRow[] {
    const items = new Map<string, ChatRow>();
    for (const row of all(chatRows)) {
      if (!row.querySelector('[data-testid="meeting-chat-icon"]')) continue;
      // The rail's key can include a folder and account prefix before its thread ID.
      const id = row.getAttribute("data-fui-tree-item-value")?.split("|").at(-1);
      const references = (row.getAttribute("aria-labelledby") || "").split(/\s+/);
      const title = references
        .map((ref) => document.getElementById(ref))
        .find((part) => part?.tagName === "SPAN" && row.contains(part))
        ?.textContent?.trim();
      if (id && title && !items.has(id)) items.set(id, { id, title, source: "chat", row });
    }
    return [...items.values()];
  }

  function chatContinuation(): { row: HTMLElement; name: string } | null {
    for (const row of all(`${chatRail} [role="treeitem"][aria-labelledby]:not([data-item-type])`)) {
      const name = (row.getAttribute("aria-labelledby") || "")
        .split(/\s+/)
        .map((id) => document.getElementById(id)?.textContent?.trim())
        .filter(Boolean)
        .join(" ");
      if (/^See more \d+ Badged chats$/i.test(name)) return { row, name };
    }
    return null;
  }

  async function withMeetingChats<T>(read: () => Promise<T>, keepFilter = false): Promise<T> {
    await openApp("Chat");
    const filter = await waitFor(() => find(meetingFilter));
    if (!filter) throw new Error("Teams did not show its Meeting chats filter.");
    const wasFiltered = filter.getAttribute("aria-pressed") === "true";
    if (!wasFiltered) filter.click();
    try {
      await waitFor(
        () => filter.getAttribute("aria-pressed") === "true" && (currentChats().length || find(chatRail)),
        4000
      );
      return await read();
    } finally {
      if (!keepFilter && !wasFiltered && filter.getAttribute("aria-pressed") === "true") filter.click();
    }
  }

  interface WalkOptions {
    targetId?: string;
    deep?: boolean;
    signal?: AbortSignal;
    report?: (pages: number, count: number) => void;
  }
  type WalkResult = { item: ChatRow } | ({ item?: undefined } & MeetingChatsResult);

  async function walkMeetingChats({ targetId, deep = false, signal, report }: WalkOptions = {}): Promise<WalkResult> {
    const items = new Map<string, ChatRow>();
    const pagesSeen = new Set<string>();
    for (let page = 0; ; page++) {
      const visibleChats = currentChats();
      for (const chat of visibleChats) items.set(chat.id, chat);
      const target = visibleChats.find((chat) => chat.id === targetId);
      if (target) return { item: target };
      report?.(page + 1, items.size);
      const more = chatContinuation();
      if (!more || signal?.aborted || (!deep && page === maxChatPages)) break;
      const pageIdentity = JSON.stringify([more.name, visibleChats.map(({ id }) => id).sort()]);
      if (pagesSeen.has(pageIdentity)) break;
      pagesSeen.add(pageIdentity);
      more.row.click();
      const advanced = await waitFor(() => {
        const next = chatContinuation();
        return (
          signal?.aborted || !next || next.name !== more.name || currentChats().some((chat) => !items.has(chat.id))
        );
      }, 2800);
      if (!advanced) break;
    }
    return {
      items: [...items.values()].map(({ row: _row, ...chat }) => ({ ...chat, type: "unknown" as const })),
      moreAvailable: !!chatContinuation()
    };
  }

  let chatScan: { id: unknown; controller: AbortController } | undefined;
  async function listChats(scanId: unknown, deep: boolean): Promise<WalkResult> {
    if (chatScan) throw new Error("A Meeting Chats scan is already running in this tab.");
    const controller = new AbortController();
    chatScan = { id: scanId, controller };
    const report = (pages: number, count: number) => {
      chrome.runtime.sendMessage(teamsMessage("meetings:chatProgress", { scanId, pages, count })).catch(() => {});
    };
    try {
      return await withMeetingChats(() => walkMeetingChats({ deep, signal: controller.signal, report }));
    } finally {
      chatScan = undefined;
    }
  }

  function stopChatScan(scanId: unknown): void {
    if (chatScan && chatScan.id === scanId) chatScan.controller.abort();
  }

  function endDate(value: string, yearHint?: string | null): string | null {
    const normalized = value.replace(/\s+/g, " ").trim().replace(/\.$/, "");
    const day = normalized.match(/([A-Za-z]+) (\d{1,2})(?: *[-–—] *(\d{1,2}))?, (\d{4})$/);
    if (day) {
      const time = Date.parse(`${day[1]} ${day[3] || day[2]}, ${day[4]} UTC`);
      return Number.isFinite(time) ? new Date(time).toISOString().slice(0, 10) : null;
    }
    const month = normalized.match(/month ([A-Za-z]+)(?: (\d{4}))?$/i);
    if (!month || (!month[2] && !yearHint)) return null;
    const year = Number(month[2] || yearHint!.slice(0, 4));
    const time = Date.parse(`${month[1]} 1, ${year} UTC`);
    if (!Number.isFinite(time)) return null;
    const monthIndex = new Date(time).getUTCMonth();
    const previousYear = !month[2] && monthIndex >= Number(yearHint!.slice(5, 7)) ? year - 1 : year;
    return new Date(Date.UTC(previousYear, monthIndex + 1, 0)).toISOString().slice(0, 10);
  }

  const calendarAnnouncement = (): string =>
    [...document.querySelectorAll('[aria-live="polite"]')]
      .map((node) => node.textContent?.trim() ?? "")
      .find((text) => /^Loaded \d+ events? in/i.test(text)) || "";
  const canMove = (button: HTMLButtonElement) => !button.disabled && button.getAttribute("aria-disabled") !== "true";

  function currentCalendar(): CalendarRow[] {
    const items = new Map<string, CalendarRow>();
    for (const row of all(calendarEvents)) {
      const id = row.getAttribute("aria-label") || "";
      const match = id.match(
        /^(.*?), ((?:\d{1,2}:\d{2}(?:\s*[AP]M)? to \d{1,2}:\d{2}(?:\s*[AP]M)?), \w+, \w+ \d{1,2}, \d{4})(?:,|$)/i
      );
      if (!match || /^Cancel(?:l)?ed:/i.test(match[1])) continue;
      const details = id.slice(match[0].length).trim();
      const type = /\brecurring event\b/i.test(details) ? "series" : "one-off";
      const organizer = details.match(
        /(?:^|, )By (.+?)(?=, (?:Free|Tentative|Busy|Out of office|Working elsewhere|Recurring event|Exception to recurring event)(?:,|$)|$)/i
      )?.[1];
      items.set(id, {
        id,
        title: match[1],
        when: match[2],
        date: endDate(match[2]),
        organizer,
        source: "calendar",
        type,
        row
      });
    }
    return [...items.values()];
  }

  function calendarNavigation(): CalendarNavigation | null {
    const controls = all<HTMLButtonElement>("button[aria-label]");
    const button = (direction: string) =>
      controls.findLast(
        (node) => label(node).match(/^Go to (previous|next) (day|week|month)\b/i)?.[1]?.toLowerCase() === direction
      );
    const previous = button("previous");
    const next = button("next");
    if (!previous || !next) return null;
    return { previous, next, view: JSON.stringify([label(previous), label(next)]) };
  }

  function calendarSnapshot(navigation: CalendarNavigation): CalendarSnapshot {
    return {
      view: navigation.view,
      previousEnd: endDate(label(navigation.previous), endDate(calendarAnnouncement())),
      hasPrevious: canMove(navigation.previous),
      items: currentCalendar().map(({ row: _row, ...item }) => item)
    };
  }

  async function listCalendar(): Promise<CalendarSnapshot> {
    const navigation = await waitFor(calendarNavigation);
    if (!navigation) throw new Error("The Outlook calendar inside Teams did not finish loading.");
    return calendarSnapshot(navigation);
  }

  async function moveCalendar(direction: unknown, from: unknown): Promise<CalendarSnapshot> {
    const navigation = calendarNavigation();
    if (!navigation || navigation.view !== from) {
      throw new Error("The calendar view changed during the search. Refresh My meetings to continue.");
    }
    const button = direction === "previous" ? navigation.previous : navigation.next;
    if (!canMove(button)) {
      throw new Error("Teams has no further Calendar view in that direction.");
    }
    const priorAnnouncement = calendarAnnouncement();
    const previousIds = currentCalendar()
      .map(({ id }) => id)
      .join("\n");
    button.click();
    const moved = await waitFor(() => {
      const current = calendarNavigation();
      return current && current.view !== from && current;
    });
    if (!moved) throw new Error("Teams did not advance the Calendar view.");
    if (priorAnnouncement) {
      await waitFor(() => {
        const nextAnnouncement = calendarAnnouncement();
        return nextAnnouncement && nextAnnouncement !== priorAnnouncement;
      }, 2200);
    } else if (previousIds) {
      await waitFor(
        () =>
          currentCalendar()
            .map(({ id }) => id)
            .join("\n") !== previousIds,
        1400
      );
    }
    await sleep(200);
    return calendarSnapshot(moved);
  }

  async function openCalendarEntry(id: unknown): Promise<{ opened: boolean }> {
    const matches = all(calendarEvents).filter((row) => row.getAttribute("aria-label") === id);
    if (matches.length !== 1)
      throw new Error(
        "This exact event is unavailable or ambiguous in the current calendar view. Return to its date and refresh My meetings."
      );
    matches[0].click();
    const recap = await waitFor(
      () =>
        all<HTMLButtonElement>("button").find(
          (button) => /^Recap$/i.test(label(button)) && !button.disabled && button.getAttribute("aria-disabled") !== "true"
        ),
      2800
    );
    if (!recap) return { opened: false };
    recap.click();
    return { opened: true };
  }

  const selectedChat = (id: string): HTMLElement | null => {
    const header = document.getElementById(`chat-header-${id}`);
    return visible(header) ? header : null;
  };

  async function openChatEntry(id: unknown): Promise<{ opened: boolean }> {
    const chatId = String(id);
    return withMeetingChats(async () => {
      if (!selectedChat(chatId)) {
        const { item } = await walkMeetingChats({ targetId: chatId, deep: true });
        if (!item)
          throw new Error(
            "Teams did not expose that chat on this pass. Open the meeting chat in Teams and refresh My meetings."
          );
        item.row.click();
      }
      const header = await waitFor(() => selectedChat(chatId));
      if (!header) throw new Error("Teams did not confirm that it opened the selected meeting chat.");
      const tab = await waitFor(() => find(recapTab), 2500);
      if (!tab) return { opened: false };
      if (tab.getAttribute("aria-selected") !== "true") tab.click();
      return { opened: true };
    }, true);
  }

  async function reconnectCalendar(): Promise<void> {
    await openApp("Calendar");
    const frame = await waitFor(
      () =>
        all<HTMLIFrameElement>('iframe[title="Calendar"]').find((node) => {
          const url = new URL(node.src, location.href);
          return url.origin === "https://outlook.office.com" && url.pathname.startsWith("/hosted/calendar/");
        }),
      5000
    );
    if (!frame) throw new Error("The Teams Calendar frame is unavailable. Open Calendar in Teams and try again.");
    // Teams caches this frame across app switches and extension updates.
    frame.src = frame.src;
  }

  async function readSpeakers(): Promise<{ speakers: string[]; speakerCount: number | null }> {
    const names = () => [
      ...new Set(
        all('[role="toolbar"][aria-label]')
          .map((toolbar) => label(toolbar).match(/^(.+) speaks$/i)?.[1])
          .filter((name): name is string => !!name)
      )
    ];
    const showAll = all("button").find((button) => /^Show all \d+ speakers$/i.test(label(button)));
    if (!showAll) {
      const speakers = names();
      return { speakers, speakerCount: speakers.length || null };
    }
    const speakerCount = Number(label(showAll).match(/\d+/)![0]);
    const controls = showAll.parentElement;
    showAll.click();
    try {
      await waitFor(() => names().length >= speakerCount, 1500);
      return { speakers: names(), speakerCount };
    } finally {
      const collapse = [showAll, ...(controls?.querySelectorAll<HTMLElement>("button") || [])].find(
        (button) => visible(button) && /^Show less$/i.test(label(button))
      );
      collapse?.click();
    }
  }

  async function recapDetails(): Promise<RecapDetails | null> {
    const recap = await waitFor(
      () =>
        find(picker) ||
        find("#intelligent-recap-focus-container") ||
        find('[aria-label="Audio recap"]') ||
        find(artifactTabs.transcript) ||
        find(artifactTabs.aiSummary)
    );
    if (!recap) return null;
    const hasTab = (selector: string, name: string) =>
      !!find(selector) || all('[role="tab"]').some((tab) => label(tab) === name);
    await waitFor(
      () => hasTab(artifactTabs.aiSummary, "AI summary") || hasTab(artifactTabs.transcript, "Transcript"),
      2200
    );
    const dropdown = find(picker);
    const { speakers, speakerCount } = await readSpeakers();
    return {
      series: !!dropdown,
      occurrence: dropdown?.getAttribute("aria-valuetext") || dropdown?.innerText.trim(),
      speakers,
      speakerCount,
      recording: !!find("video") || all("button").some((button) => /^Watch in browser$/i.test(label(button))),
      transcript: hasTab(artifactTabs.transcript, "Transcript"),
      aiSummary: hasTab(artifactTabs.aiSummary, "AI summary")
    };
  }

  chrome.runtime.onMessage.addListener((message: unknown, sender, sendResponse) => {
    if (sender.id !== chrome.runtime.id || !message || typeof message !== "object") return false;
    const request = message as { module?: unknown; action?: unknown; [key: string]: unknown };
    if (request.module !== "teams" || typeof request.action !== "string") return false;
    if (!options.isEnabled()) return false;
    const actions: Record<string, () => unknown> = calendarFrame
      ? {
          "meetings:listCalendar": listCalendar,
          "meetings:moveCalendar": () => moveCalendar(request.direction, request.from),
          "meetings:openCalendarEntry": () => openCalendarEntry(request.id)
        }
      : {
          "meetings:calendar": () => openApp("Calendar"),
          "meetings:reconnectCalendar": reconnectCalendar,
          "meetings:listChats": () => listChats(request.scanId, !!request.deep),
          "meetings:stopChatScan": () => stopChatScan(request.scanId),
          "meetings:openChatEntry": () => openChatEntry(request.id),
          "meetings:recapDetails": recapDetails
        };
    if (!Object.hasOwn(actions, request.action)) return false;
    Promise.resolve()
      .then(actions[request.action])
      .then(
        (result) => sendResponse({ ok: true, result }),
        (error: unknown) => sendResponse({ ok: false, error: error instanceof Error ? error.message : String(error) })
      );
    return true;
  });
}
