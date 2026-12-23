/**
 * Teams MCP tools (Node side: zod schemas). All read-only. Handlers live in
 * ./handlers.ts and must list the same names.
 */
import { z } from "zod";
import type { McpToolDefinition } from "../../../core/mcp.ts";

const tabId = z.number().int().nonnegative().optional();
const query = z.string().trim().min(1).max(500);
const offset = z.number().int().min(0).max(10_000).optional();
const limit = (max: number) => z.number().int().min(1).max(max).optional();
const directoryPage = {
  snapshotId: z.uuid().optional(),
  offset: z.number().int().nonnegative().max(Number.MAX_SAFE_INTEGER).optional(),
  limit: limit(100)
};


export const teamsTools: Record<string, McpToolDefinition<z.ZodType>> = {
  teams_org_profile: {
    label: "Look up a person and reporting relationships",
    description: "Read a person's directory profile by exact account ID, sign-in address or full directory name. Use teams_org_search with view people to find a match. A connected Microsoft Graph snapshot adds the manager chain and up to 50 direct reports. For immediate name or email search in the signed-in Teams account, use teams_find_people.",
    schema: z.strictObject({ person: z.string().trim().min(1).max(350), snapshotId: z.uuid().optional() }), write: false
  },
  teams_org_status: {
    label: "Check organization directory status",
    description: "Check whether Org explorer has a Microsoft Graph connection, an active directory snapshot, and an in-progress or failed sync. Credentials are excluded.",
    schema: z.strictObject({}), write: false
  },
  teams_org_refresh: {
    label: "Sync all pages of the organization directory",
    description: "Start a background sync using the Graph account already connected in Org explorer. Poll teams_org_status for completion. The existing snapshot stays usable until the complete new directory is saved.",
    schema: z.strictObject({}), write: false
  },
  teams_org_search: {
    label: "Search positions, companies, departments, or people",
    description: "Search the Org explorer directory. Use field title for job-title words, and title, department or company for exact profile-field filters. An empty exact filter selects missing values. Pass snapshot.id as snapshotId with nextOffset on subsequent pages. See teams_org_status for coverage and freshness.",
    schema: z.strictObject({
      view: z.enum(["positions", "departments", "companies", "people"]).optional(),
      query: query.optional(), field: z.enum(["all", "title", "department", "company", "person"]).optional(),
      title: z.string().trim().max(250).optional(), department: z.string().trim().max(250).optional(),
      company: z.string().trim().max(250).optional(), enabledMembers: z.boolean().optional(), ...directoryPage
    }), write: false
  },
  teams_org_compare: {
    label: "Compare positions across organizations",
    description: "Count accounts with matching normalized job titles across directory Company name values. Choose up to twelve company names from teams_org_search; the default compares the eight largest named companies by account count. Set sharedOnly to show titles found in two or more selected companies. Follow nextOffset with snapshot.id as snapshotId.",
    schema: z.strictObject({
      query: query.optional(), companies: z.array(query).min(1).max(12).optional(),
      sharedOnly: z.boolean().optional(), enabledMembers: z.boolean().optional(), ...directoryPage
    }), write: false
  },
  teams_org_download: {
    label: "Download the full directory or aggregate CSV",
    description: "Start a Chrome download from the complete active snapshot, independent of the visible filters or MCP page size. Choose accounts, positions, or authority-positions. The last option exports one row for each company and title pair. Use the download ID or the returned tab to see progress.",
    schema: z.strictObject({ kind: z.enum(["accounts", "positions", "authority-positions"]).optional() }), write: false
  },
  teams_connection_status: {
    label: "Check the MCP bridge and Teams sign-in",
    description: "Report whether the local native bridge connects and which open Teams tabs have working service captures. Does not return credentials.",
    schema: z.strictObject({}), write: false
  },
  teams_search_messages: {
    label: "Search Teams messages",
    description: "Search messages across chats and channels visible to the Teams account. Returns conversation IDs for teams_read_messages. Follow nextOffset. If search sign-in is missing, use the search box in Teams first.",
    schema: z.strictObject({ tabId, query, offset, limit: limit(50) }), write: false
  },
  teams_list_chats: {
    label: "List recent or unread Teams chats",
    description: "List live chats in the selected Teams tab, ordered by last message. Filter by unread state and optionally by title or participant names. Follow nextOffset.",
    schema: z.strictObject({ tabId, query: query.optional(), unreadOnly: z.boolean().optional(), offset, limit: limit(100) }), write: false
  },
  teams_read_messages: {
    label: "Read a Teams chat or channel thread",
    description: "Read a page of messages with sender, timestamp, reactions and shared-file links. Use a conversation ID from search or a unique name. Supply replyTo for a channel thread. Pass nextCursor as cursor until null, even after an empty page.",
    schema: z.strictObject({ tabId, conversation: query, replyTo: z.string().regex(/^\d{1,24}$/).optional(), cursor: z.uuid().optional(), limit: limit(50) }), write: false
  },
  teams_list_teams: {
    label: "List Teams and channels",
    description: "Browse teams and their channels on the selected account. Filter by a team or channel name. Follow nextOffset.",
    schema: z.strictObject({ tabId, query: query.optional(), offset, limit: limit(100) }), write: false
  },
  teams_find_people: {
    label: "Find people in Teams",
    description: "Search names or emails in the signed-in Teams people picker without a Graph connection. Returns job title and other profile fields when available. Set organizationOnly to keep results Teams identifies as directory users.",
    schema: z.strictObject({ tabId, query, limit: limit(50), organizationOnly: z.boolean().optional() }), write: false
  },
  teams_list_meetings: {
    label: "Find Teams meeting chats",
    description: "Find meetings by title or organizer using the Teams account, with transcript availability when reported. Follow nextOffset.",
    schema: z.strictObject({ tabId, query: query.optional(), transcriptOnly: z.boolean().optional(), offset, limit: limit(100) }), write: false
  },
  teams_get_meeting: {
    label: "List meeting occurrences and attendees",
    description: "Use a meeting ID or unique title to list recent calls and their start, end, attendees and recording link. Attendance indicates who joined. The partial flag indicates more meeting chat history may exist.",
    schema: z.strictObject({ tabId, meeting: query, limit: limit(25) }), write: false
  },
  teams_search_transcripts: {
    label: "Search recent Teams transcripts",
    description: "Find timestamped matches within available transcripts. Optionally select a meeting ID or title and callId. Uses signed-in SharePoint tabs to read transcripts. Reports partial coverage and skipped transcripts.",
    schema: z.strictObject({ tabId, query, meeting: query.optional(), callId: query.optional(), meetings: limit(5), limit: limit(50) }), write: false
  },
  teams_open_page: {
    label: "Open or reuse Teams",
    description: "Get a Teams or Calendar tab. Creates a background tab when needed. If several tabs match, select one using tabId. A Microsoft sign-in redirect brings the tab forward.",
    schema: z.strictObject({ view: z.enum(["teams", "calendar"]).default("teams"), tabId }),
    write: false, navigation: true
  },
  teams_list_tabs: {
    label: "List open Teams tabs",
    description: "List the Teams tabs open in Chrome (teams.microsoft.com and teams.cloud.microsoft) with tab ID, title, URL active state, reachability, Calendar state, and the current chat name when available.",
    write: false,
    schema: z.strictObject({})
  },
  teams_get_current_chat: {
    label: "Read the open Teams chat name",
    description: "Read the name of the chat or channel open in a Teams tab. Without tabId, uses the active Teams tab, else the most recently used one.",
    write: false,
    schema: z.strictObject({ tabId })
  },
  teams_export_chat: {
    label: "Export the open Teams chat",
    description: "Extract every message of the chat open in a Teams tab (Teams API, else by scrolling the chat) and return the newest messages, newest last. The export is also saved like a normal export (see teams_list_saved_chats). Long chats can take more than 30 seconds: if the call times out, the export still finishes and is saved. Avatars and inline images are left out of the result.",
    write: false,
    schema: z.strictObject({ tabId, maxMessages: z.number().int().min(1).max(100000).optional() })
  },
  teams_list_saved_chats: {
    label: "List saved chat exports",
    description: "List the chat exports saved by the extension (newest first) with key, chat name, saved time and message count.",
    write: false,
    schema: z.strictObject({})
  },
  teams_get_saved_chat: {
    label: "Read a saved chat export",
    description: "Read the messages of a saved chat export by its key from teams_list_saved_chats, oldest first, a page at a time. Use nextOffset to continue.",
    write: false,
    schema: z.strictObject({
      key: z.string().min(1).max(1000),
      offset: z.number().int().nonnegative().optional(),
      limit: z.number().int().min(1).max(5000).optional()
    })
  },
  teams_list_calendar_meetings: {
    label: "List meetings in the Teams calendar view",
    description: "List the meetings shown in the Teams Calendar view of a Teams tab (title, time, organizer, one-off or series). Calendar must already be open in that tab; the view is not changed.",
    write: false,
    schema: z.strictObject({ tabId })
  }
};
