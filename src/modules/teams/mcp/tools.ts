/**
 * Teams MCP tools (Node side: zod schemas). All read-only. Handlers live in
 * ./handlers.ts and must list the same names.
 */
import { z } from "zod";
import type { McpToolDefinition } from "../../../core/mcp.ts";

const tabId = z.number().int().nonnegative().optional();

export const teamsTools: Record<string, McpToolDefinition<z.ZodType>> = {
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
