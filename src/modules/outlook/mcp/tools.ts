import { z } from "zod";
import type { McpToolDefinition } from "../../../core/mcp.ts";

const tabId = z.number().int().nonnegative();
const limit = z.number().int().min(1).max(50).optional();

export const outlookTools: Record<string, McpToolDefinition<z.ZodType>> = {
  outlook_list_tabs: {
    label: "Find Outlook Mail tabs",
    description: "Find open Outlook work or school mail tabs and report browser permission for each tab.",
    schema: z.strictObject({}), write: false
  },
  outlook_open_page: {
    label: "Open or reuse Outlook Mail",
    description: "Open the work or school Outlook web inbox or choose an existing mail tab. Use the returned tabId for reads. Complete sign-in in Chrome when requested.",
    schema: z.strictObject({ tabId: tabId.optional() }), write: false, navigation: true
  },
  outlook_list_messages: {
    label: "Read visible Outlook messages",
    description: "Read the visible message rows from the open folder or search results in an Outlook web tab. Outlook virtualizes its list, so this returns only rows available in the current view.",
    schema: z.strictObject({ tabId, limit }), write: false
  },
  outlook_search_mail: {
    label: "Search Outlook Mail",
    description: "Run a query in the selected Outlook tab's search box and read the available results. This changes the Outlook view. If Outlook does not accept the search, use its search box and then outlook_list_messages.",
    schema: z.strictObject({ tabId, query: z.string().trim().min(1).max(300), limit }), write: false, navigation: true
  },
  outlook_read_open_message: {
    label: "Read the open Outlook message",
    description: "Read the visible text of the mail already open in Outlook's reading pane. Select the message in Outlook first.",
    schema: z.strictObject({ tabId }), write: false
  }
};
