import { disabledModuleMessage, mergeSettings, SETTINGS_STORAGE_KEY } from "../../../core/featureFlags.ts";
import { siteOfPage } from "../../sharepoint/extraction.ts";
import * as parser from "../lib/teamsWebParsers.mjs";
import { fetchMeetingTranscript, selectTeamsSession, teamsSessionStatus, type TeamsSession } from "./session.ts";
import { optionalInt, takeWithinBudget } from "./shared.ts";

const catalogPath = "/api/v1/teams/users/me?isPrefetch=false&enableMembershipSummary=true&enableRC2Fetch=false";
const messageView = encodeURIComponent("msnp24Equivalent|supportsMessageProperties");
const conversationId = /^(?:19|48|28|8):[^\s/?#;]{1,500}$/;
const cursors = new Map<string, {
  tabId: number; generation: string; target: string; path: string; before: parser.MessageKey | null; expires: number;
}>();

type Input = Record<string, unknown>;

const limitFrom = (input: Input, fallback = 25, max = 100) => optionalInt(input, "limit", { min: 1, max, fallback })!;
const offsetFrom = (input: Input) => optionalInt(input, "offset", { min: 0, max: 10_000, fallback: 0 })!;
const text = (value: unknown) => typeof value === "string" ? value.trim() : "";
const requireText = (value: unknown, field: string) => {
  const result = text(value);
  if (!result || result.length > 500) throw new Error(`Enter ${field} with up to 500 characters.`);
  return result;
};

function page<T>(source: T[], offset: number, limit: number) {
  const result = takeWithinBudget(source.slice(offset, offset + limit));
  const next = offset + result.items.length;
  return { items: result.items, total: source.length, nextOffset: next < source.length ? next : null };
}

async function getCatalog(session: TeamsSession, withNames = false) {
  const data = await session.request({ service: "csa", path: catalogPath });
  const chats = parser.parseCsaChats(data);
  const meetings = parser.parseCsaMeetings(data);
  const names = new Map<string, string>();
  const me = "8:orgid:" + session.account;
  let namesUnavailable = false;
  if (withNames) {
    const ids = [...new Set([...chats.flatMap(chat => chat.members), ...meetings.map(meeting => meeting.organizer)])]
      .filter((id): id is string => !!id && id !== me).slice(0, 100);
    if (ids.length) {
      try {
        const profiles = await session.request({
          service: "mt",
          path: "/beta/users/fetchShortProfile?isMailAddress=false&enableGuest=true&includeIBBarredUsers=true&skypeTeamsInfo=true",
          body: ids
        });
        for (const person of parser.parseProfiles(profiles)) {
          if (person.mri && person.name) names.set(person.mri, person.name);
        }
      } catch {
        await session.check();
        namesUnavailable = true;
      }
    }
  }
  return {
    teams: parser.parseTeams(data),
    chats: chats.map(chat => ({
      ...chat,
      title: parser.chatTitle(chat, names, me),
      memberNames: chat.members.flatMap(id => names.get(id) ?? [])
    })),
    meetings: meetings.map(meeting => ({ ...meeting, organizerName: names.get(meeting.organizer ?? "") ?? null })),
    namesUnavailable
  };
}

async function messagesPage(session: TeamsSession, target: string, next?: string) {
  const collection = "/v1/users/ME/conversations/" + encodeURIComponent(target) + "/messages";
  const path = next || `${collection}?view=${messageView}&pageSize=50&startTime=1`;
  const payload = await session.request({ service: "chatsvc", path }) as {
    messages?: unknown[]; _metadata?: { backwardLink?: unknown };
  };
  const raw = Array.isArray(payload?.messages) ? payload.messages : [];
  const cursor = payload?._metadata?.backwardLink;
  if (typeof cursor !== "string" || !raw.length) return { raw, path, next: null };
  const link = new URL(cursor, "https://placeholder.invalid");
  const expected = collection.split("/");
  const actual = link.pathname.slice(link.pathname.indexOf("/v1/")).split("/");
  if (link.protocol !== "https:" || link.username || link.password || link.hash ||
      actual.length !== expected.length || actual[6] !== "messages" ||
      decodeURIComponent(actual[5] ?? "") !== target || actual.slice(0, 5).join("/") !== expected.slice(0, 5).join("/")) {
    throw new Error("Teams returned a continuation outside the selected conversation.");
  }
  const normalized = collection + link.search;
  return { raw, path, next: normalized === path ? null : normalized };
}

export async function teamsReadMessages(input: Input) {
  const session = await selectTeamsSession(input);
  const name = requireText(input.conversation, "a conversation");
  const limit = limitFrom(input, 25, 50);
  const conversation = conversationId.test(name)
    ? { id: name, title: null, kind: /@thread\.(?:tacv2|skype)$/i.test(name) ? "channel" : null }
    : parser.resolveConversation(name, await getCatalog(session, true));
  if (!conversationId.test(conversation.id)) throw new Error("Teams returned an invalid conversation identifier.");
  const thread = text(input.replyTo);
  if (thread && (!/^\d{1,24}$/.test(thread) || conversation.kind !== "channel")) throw new Error("Use a numeric channel post ID with a channel.");
  const target = conversation.id + (thread ? ";messageid=" + thread : "");
  const cursorId = text(input.cursor);
  const cursor = cursorId ? cursors.get(cursorId) : undefined;
  if (cursorId && (!cursor || cursor.expires <= Date.now() || cursor.tabId !== session.tabId || cursor.generation !== session.generation || cursor.target !== target)) {
    throw new Error("That continuation expired or belongs to another tab, account, or conversation. Read the conversation again.");
  }
  const result = await messagesPage(session, target, cursor?.path);
  const raw = cursor?.before ? result.raw.filter(row => parser.compareMessageKeys(parser.messageKey(row), cursor.before!) < 0) : result.raw;
  const entries = parser.newestEntries(raw, { limit, channel: conversation.kind === "channel" && !thread });
  // Keep the newest messages within the native-messaging budget and advance from the oldest one returned.
  const bounded = takeWithinBudget(parser.capText(entries.messages, 1_500).reverse());
  const messages = bounded.items.reverse();
  const truncated = bounded.truncated || entries.more;
  const nextPath = truncated ? result.path : result.next;
  let nextCursor: string | null = null;
  if (nextPath) {
    nextCursor = crypto.randomUUID();
    if (cursors.size >= 200) cursors.delete(cursors.keys().next().value!);
    cursors.set(nextCursor, {
      tabId: session.tabId, generation: session.generation, target, path: nextPath,
      before: truncated ? { time: messages[0].time, id: messages[0].id } : null, expires: Date.now() + 10 * 60_000
    });
  }
  return { conversation, messages, nextCursor };
}

export async function teamsListChats(input: Input) {
  const session = await selectTeamsSession(input);
  const catalog = await getCatalog(session, true);
  const query = text(input.query);
  const chats = catalog.chats.filter(chat =>
    (!input.unreadOnly || chat.unread) && (!query || parser.matchesWords(chat.title, query) || chat.memberNames.some(name => parser.matchesWords(name, query)))
  ).sort((a, b) => (b.lastMessage?.time ?? "").localeCompare(a.lastMessage?.time ?? ""));
  return { ...page(chats, offsetFrom(input), limitFrom(input)), namesUnavailable: catalog.namesUnavailable };
}

export async function teamsListDirectory(input: Input) {
  const session = await selectTeamsSession(input);
  const catalog = await getCatalog(session);
  const query = text(input.query);
  const teams = catalog.teams.flatMap(team => {
    if (!query || parser.matchesWords(team.name, query)) return [team];
    const channels = team.channels.filter(channel => parser.matchesWords(channel.name, query));
    return channels.length ? [{ ...team, channels }] : [];
  });
  return page(teams, offsetFrom(input), limitFrom(input));
}

export async function teamsSearchMessages(input: Input) {
  const query = requireText(input.query, "a search query");
  const limit = limitFrom(input, 25, 50);
  const offset = offsetFrom(input);
  const session = await selectTeamsSession(input);
  const result = parser.parseSearch(await session.request({
    service: "substrate",
    path: "/searchservice/api/v2/query",
    body: {
      entityRequests: [{
        entityType: "Message", contentSources: ["Teams"], propertySet: "Optimized",
        fields: [
          "Extension_SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId_String",
          "Extension_SkypeSpaces_ConversationPost_Extension_FileData_String",
          "Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String"
        ],
        query: { queryString: query, displayQueryString: query }, from: offset, size: limit, topResultsCount: 0
      }],
      cvid: crypto.randomUUID(), logicalId: crypto.randomUUID(),
      scenario: { Name: "powerbar", Dimensions: [
        { DimensionName: "QueryType", DimensionValue: "All" },
        { DimensionName: "FormFactor", DimensionValue: "general.web.reactSearch" }
      ] }
    }
  }));
  const items = takeWithinBudget(result.results.slice(0, limit).map(hit => ({ ...hit, text: parser.cutAt(hit.text, 1_500) }))).items;
  const next = offset + items.length;
  return { items, total: result.total, nextOffset: items.length && next < result.total && next <= 10_000 ? next : null };
}

export async function teamsFindPeople(input: Input) {
  const query = requireText(input.query, "a name or email");
  const limit = limitFrom(input, 10, 50);
  const organizationOnly = input.organizationOnly === true;
  const session = await selectTeamsSession(input);
  const items = parser.parseSuggestions(await session.request({
    service: "substrate", path: "/search/api/v1/suggestions?scenario=peoplepicker.newChat",
    body: {
      EntityRequests: [{
        Query: { QueryString: query, DisplayQueryString: query }, EntityType: "People", Size: organizationOnly ? 50 : limit,
        Fields: ["Id", "MRI", "DisplayName", "EmailAddresses", "PeopleType", "PeopleSubtype", "UserPrincipalName",
          "JobTitle", "Department", "CompanyName", "OfficeLocation", "ExternalDirectoryObjectId"]
      }],
      cvid: crypto.randomUUID(), logicalId: crypto.randomUUID(), AppName: "Microsoft Teams",
      Scenario: { Name: "peoplepicker.newChat" }
    }
  }));
  const matches = organizationOnly ? items.filter(person => person.relation === "organization") : items;
  return { items: matches.slice(0, limit), nextOffset: null };
}

export async function teamsListMeetings(input: Input) {
  const session = await selectTeamsSession(input);
  const catalog = await getCatalog(session, true);
  const query = text(input.query);
  const meetings = catalog.meetings.filter(meeting =>
    (!input.transcriptOnly || meeting.hasTranscript) &&
    (!query || parser.matchesWords(meeting.title, query) || parser.matchesWords(meeting.organizerName, query))
  ).sort((a, b) => (b.lastActivity ?? "").localeCompare(a.lastActivity ?? ""));
  return { ...page(meetings, offsetFrom(input), limitFrom(input)), namesUnavailable: catalog.namesUnavailable };
}

function findMeeting(meetings: parser.Meeting[], reference: string) {
  const normalized = reference.toLowerCase();
  const matches = meetings.filter(meeting => meeting.id === reference || meeting.title?.toLowerCase() === normalized);
  if (matches.length !== 1) throw new Error(matches.length
    ? "Several meetings have that name. Use the meeting ID from teams_list_meetings."
    : "Meeting not found. Use teams_list_meetings to find the meeting ID.");
  return matches[0];
}

async function occurrences(session: TeamsSession, meetingId: string, maxPages = 3) {
  if (!conversationId.test(meetingId)) throw new Error("Teams returned an invalid meeting ID.");
  const raw: unknown[] = [];
  let next: string | undefined;
  for (let i = 0; i < maxPages; i++) {
    const result = await messagesPage(session, meetingId, next);
    raw.push(...result.raw);
    next = result.next ?? undefined;
    if (!next || session.deadline - Date.now() < 4_000) break;
  }
  return { items: parser.meetingSessions(raw).reverse(), partial: !!next };
}

export async function teamsGetMeeting(input: Input) {
  const session = await selectTeamsSession(input);
  const meeting = findMeeting((await getCatalog(session)).meetings, requireText(input.meeting, "a meeting"));
  const result = await occurrences(session, meeting.id);
  return {
    meeting, partial: result.partial,
    items: result.items.slice(0, limitFrom(input, 10, 25)).map(({ transcriptUrl: _, ...occurrence }) => occurrence)
  };
}

async function readTranscript(session: TeamsSession, value: string) {
  if (!siteOfPage(value)) throw new Error("The recording does not have a supported SharePoint transcript link.");
  const url = new URL(value);
  url.searchParams.set("format", "json");
  const result = await fetchMeetingTranscript(url, session.deadline);
  await session.check();
  if (!result || !Array.isArray((result as { entries?: unknown }).entries)) {
    throw new Error("SharePoint did not return an available transcript.");
  }
  return result;
}

export async function teamsSearchTranscripts(input: Input) {
  const stored = await chrome.storage.local.get(SETTINGS_STORAGE_KEY);
  if (!mergeSettings(stored[SETTINGS_STORAGE_KEY]).modules.sharepoint) throw new Error(disabledModuleMessage("sharepoint"));
  const session = await selectTeamsSession(input);
  const query = requireText(input.query, "a transcript query");
  const limit = limitFrom(input, 20, 50);
  const catalog = await getCatalog(session);
  const reference = text(input.meeting);
  const selected = reference
    ? [findMeeting(catalog.meetings, reference)]
    : catalog.meetings.filter(meeting => meeting.hasTranscript)
      .sort((a, b) => (b.lastActivity ?? "").localeCompare(a.lastActivity ?? ""))
      .slice(0, optionalInt(input, "meetings", { min: 1, max: 5, fallback: 3 }));
  const items: { meeting: string | null; meetingId: string; callId: string; start: string | null; line: string; before?: string }[] = [];
  const skipped: { meetingId: string; callId?: string; reason: string }[] = [];
  let searchedMeetings = 0;
  let searchedTranscripts = 0;
  let partial = false;
  for (const meeting of selected) {
    try {
      if (items.length >= limit || Date.now() > session.deadline - 5_000) { partial = true; break; }
      const result = await occurrences(session, meeting.id, 2);
      searchedMeetings++;
      partial ||= result.partial;
      const available = result.items.filter(item => item.transcriptUrl && (!input.callId || item.callId === input.callId));
      partial ||= available.length > 3;
      for (const occurrence of available.slice(0, 3)) {
        if (items.length >= limit || Date.now() > session.deadline - 4_000) { partial = true; break; }
        try {
          const transcript = await readTranscript(session, occurrence.transcriptUrl!);
          searchedTranscripts++;
          const matches = parser.searchTranscript(transcript, query);
          partial ||= matches.length > limit - items.length;
          items.push(...matches.slice(0, limit - items.length).map(hit => ({
            meeting: meeting.title, meetingId: meeting.id, callId: occurrence.callId, start: occurrence.start,
            line: parser.cutAt(hit.line, 1_500), before: hit.before && parser.cutAt(hit.before, 600)
          })));
        } catch (error) {
          await session.check();
          skipped.push({ meetingId: meeting.id, callId: occurrence.callId, reason: error instanceof Error ? error.message : String(error) });
        }
      }
    } catch (error) {
      await session.check();
      skipped.push({ meetingId: meeting.id, reason: error instanceof Error ? error.message : String(error) });
    }
  }
  return { items, searchedMeetings, searchedTranscripts, partial: partial || !!skipped.length, skipped, nextOffset: null };
}

export async function teamsLiveStatus() {
  return { browserConnected: true, ...(await teamsSessionStatus()) };
}
