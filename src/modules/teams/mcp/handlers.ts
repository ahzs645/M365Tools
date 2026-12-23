/**
 * Teams MCP tools, extension side (read-only). Tool names and inputs match
 * ./tools.ts; the bridge has already validated inputs with zod there, so the
 * checks here are defensive.
 */
import {
  teamsFindPeople, teamsGetMeeting, teamsListChats, teamsListDirectory, teamsListMeetings,
  teamsLiveStatus, teamsReadMessages, teamsSearchMessages, teamsSearchTranscripts
} from "./live.ts";
import { openServicePage } from "../../../background/servicePages.ts";
import type { McpToolHandler } from "../../../background/types.ts";
import type { CalendarSnapshot } from "../lib/meetingDiscovery.ts";
import { readSavedExtractions, storeExtraction } from "../lib/savedExtractions.ts";
import { orgMcpHandlers } from "../org/mcp.ts";
import {
  classifyUrl,
  teamsMessage,
  type ChatMessage,
  type ChatStateReply,
  type ExportActiveChatReply
} from "../protocol.ts";
import {
  RESULT_BUDGET_BYTES,
  askTab,
  matchingTabs,
  optionalInt,
  optionalTabId,
  resolveTab,
  tabSummary,
  takeWithinBudget
} from "./shared.ts";

const isTeamsUrl = (url: string | undefined) => classifyUrl(url).site === "teams";
const TEAMS_TAB = "Teams (teams.microsoft.com or teams.cloud.microsoft)";

/** The Node side gives up after ~32 s; an export that takes longer still finishes and is saved. */
const EXPORT_TIMEOUT_MS = 5 * 60 * 1000;

/**
 * A message as returned through MCP: embedded avatars (base64 data URIs) and
 * inline images are left out to keep results small.
 */
type McpChatMessage = Omit<ChatMessage, "avatar"> & { avatar?: string | null };

const compactMessage = (message: ChatMessage): McpChatMessage => {
  const { avatar, avatarUrl, ...rest } = message;
  const out: McpChatMessage = { ...rest };
  const avatarSource = avatarUrl || (avatar && !avatar.startsWith("data:") ? avatar : undefined);
  if (avatarSource) out.avatar = avatarSource;
  if (rest.embeddedImages?.some((image) => image.src.startsWith("data:"))) {
    out.embeddedImages = rest.embeddedImages.map((image) =>
      image.src.startsWith("data:") ? { ...image, src: "(inline image omitted)" } : image
    );
  }
  return out;
};

/** Newest `limit` messages that fit the budget (oldest dropped first). */
const newestWithinBudget = (messages: ChatMessage[], limit: number | undefined) => {
  const wanted = limit === undefined ? messages : messages.slice(-limit);
  const reversed = takeWithinBudget([...wanted].reverse().map(compactMessage), RESULT_BUDGET_BYTES);
  return { messages: reversed.items.reverse(), truncated: reversed.truncated || wanted.length < messages.length };
};

async function exportChat(input: Record<string, unknown>) {
  const maxMessages = optionalInt(input, "maxMessages", { min: 1, max: 100_000 });
  const tab = await resolveTab(optionalTabId(input), isTeamsUrl, TEAMS_TAB);
  const reply = await askTab<ExportActiveChatReply>(
    tab,
    teamsMessage("exportActiveChat"),
    EXPORT_TIMEOUT_MS,
    "the chat export"
  );
  if (!reply.ok) throw new Error(reply.error);
  if (!reply.data || !Object.keys(reply.data).length) {
    throw new Error("No messages found. Open a chat in Teams and let it load, then try again.");
  }
  // Saved like a normal export, so it also appears in the chat viewer.
  const keys = await storeExtraction(reply.data);
  const [[chat, messages]] = Object.entries(reply.data);
  const page = newestWithinBudget(messages, maxMessages);
  return {
    tab: tabSummary(tab),
    chat,
    savedKey: keys[0],
    total: messages.length,
    returned: page.messages.length,
    truncated: page.truncated,
    note: page.truncated
      ? "Only the newest messages are included. Use teams_get_saved_chat with savedKey to page through all of them."
      : undefined,
    messages: page.messages
  };
}

async function listSavedChats() {
  const { savedExtractions, savedExtractionsMeta } = await readSavedExtractions();
  const chats = Object.keys(savedExtractions)
    .map((key) => {
      const meta = savedExtractionsMeta[key];
      const messages = savedExtractions[key];
      return {
        key,
        name: meta?.name ?? key,
        savedAt: meta?.savedAt ?? null,
        source: meta?.source ?? null,
        messageCount: Array.isArray(messages) ? messages.length : 0
      };
    })
    .reverse()
    .sort((a, b) => (b.savedAt ?? "").localeCompare(a.savedAt ?? ""));
  const page = takeWithinBudget(chats);
  return { total: chats.length, returned: page.items.length, truncated: page.truncated, chats: page.items };
}

async function getSavedChat(input: Record<string, unknown>) {
  const key = input.key;
  if (typeof key !== "string" || !key) throw new Error("key is required.");
  const offset = optionalInt(input, "offset", { min: 0, max: Number.MAX_SAFE_INTEGER, fallback: 0 })!;
  const limit = optionalInt(input, "limit", { min: 1, max: 5000, fallback: 200 })!;
  const { savedExtractions, savedExtractionsMeta } = await readSavedExtractions();
  if (!Object.hasOwn(savedExtractions, key)) {
    throw new Error("No saved chat has that key. Use teams_list_saved_chats to see the keys.");
  }
  const all = Array.isArray(savedExtractions[key]) ? savedExtractions[key] : [];
  const page = takeWithinBudget(all.slice(offset, offset + limit).map(compactMessage));
  const end = offset + page.items.length;
  return {
    key,
    name: savedExtractionsMeta[key]?.name ?? key,
    savedAt: savedExtractionsMeta[key]?.savedAt ?? null,
    total: all.length,
    offset,
    returned: page.items.length,
    nextOffset: end < all.length ? end : null,
    truncated: page.truncated,
    messages: page.items
  };
}

async function listCalendarMeetings(input: Record<string, unknown>) {
  const tab = await resolveTab(optionalTabId(input), isTeamsUrl, TEAMS_TAB);
  // Only the Outlook calendar frame inside Teams answers this action.
  let reply: { ok: boolean; result?: CalendarSnapshot; error?: string };
  try {
    reply = await askTab(tab, teamsMessage("meetings:listCalendar"), 9000, "the calendar request");
  } catch {
    throw new Error(
      "The Teams Calendar is not open in that tab. Open Calendar in Teams (or My meetings), wait for it to load, and try again."
    );
  }
  if (!reply.ok || !reply.result) throw new Error(reply.error || "The calendar did not return its events.");
  const page = takeWithinBudget(reply.result.items);
  return {
    tab: tabSummary(tab),
    view: reply.result.view,
    previousEnd: reply.result.previousEnd,
    total: reply.result.items.length,
    truncated: page.truncated,
    meetings: page.items
  };
}

export const teamsMcpHandlers: Record<string, McpToolHandler> = {
  ...orgMcpHandlers,
  teams_connection_status: teamsLiveStatus,
  teams_search_messages: teamsSearchMessages,
  teams_list_chats: teamsListChats,
  teams_read_messages: teamsReadMessages,
  teams_list_teams: teamsListDirectory,
  teams_find_people: teamsFindPeople,
  teams_list_meetings: teamsListMeetings,
  teams_get_meeting: teamsGetMeeting,
  teams_search_transcripts: teamsSearchTranscripts,
  teams_open_page: input => openServicePage(input.view === "calendar" ? "calendar" : "teams", input),
  async teams_list_tabs() {
    const tabs = await matchingTabs(isTeamsUrl);
    return {
      tabs: await Promise.all(tabs.map(async tab => {
        const state = await askTab<ChatStateReply>(tab, teamsMessage("getState"), 3000, "the page context").catch(() => null);
        return {
          ...tabSummary(tab),
          reachable: !!state,
          calendar: !!state?.calendar,
          currentChat: state?.chatOpen && !state.calendar ? state.currentChat : null
        };
      }))
    };
  },

  async teams_get_current_chat(input) {
    const tab = await resolveTab(optionalTabId(input), isTeamsUrl, TEAMS_TAB);
    const state = await askTab<ChatStateReply>(tab, teamsMessage("getState"), 4000, "the chat request");
    return { tab: tabSummary(tab), currentChat: state.currentChat ?? "No chat open" };
  },

  teams_export_chat: exportChat,
  teams_list_saved_chats: listSavedChats,
  teams_get_saved_chat: getSavedChat,
  teams_list_calendar_meetings: listCalendarMeetings
};
