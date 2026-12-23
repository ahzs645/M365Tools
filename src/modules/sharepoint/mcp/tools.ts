/**
 * SharePoint & Stream MCP tools (Node side: zod schemas). All read-only.
 * Handlers live in ./handlers.ts and must list the same names.
 */
import { catalogSchema, rowsSchema, folderFilesSchema } from "../extraction.ts";
import { searchSchema } from "./search.ts";
import { z } from "zod";
import type { McpToolDefinition } from "../../../core/mcp.ts";

const tabId = z.number().int().nonnegative().optional();

export const sharepointTools: Record<string, McpToolDefinition<z.ZodType>> = {
  sharepoint_list_site_tabs: {
    label: "List open SharePoint sites", description: "Find ordinary SharePoint site tabs, including lists and libraries. Use the site URL and tab ID for discovery.",
    schema: z.strictObject({}), write: false
  },
  sharepoint_open_site: {
    label: "Open a SharePoint site", description: "Open or reuse a signed-in SharePoint site tab. Pass its tabId to the catalog and list reader.",
    schema: z.strictObject({ url: z.url().max(2048), tabId }), write: false, navigation: true
  },
  sharepoint_search: {
    label: "Search indexed SharePoint content",
    description: "Search for keywords in indexed files, pages and list items using a signed-in SharePoint tabId. Defaults to the site in that tab. Choose tenant scope to search across accessible sites on the tab's SharePoint host. Pass nextOffset as offset for additional results.",
    schema: searchSchema, write: false
  },
  sharepoint_browse_lists: {
    label: "Browse SharePoint sites, lists and columns",
    description: "With a SharePoint tabId, search sites, list a site's lists and libraries, or read a list's columns. Site IDs returned by search are site URLs. Follow nextCursor.",
    schema: catalogSchema, write: false
  },
  sharepoint_list_presets: {
    label: "List SharePoint extraction presets", description: "List locally saved field selections, filters and export formats.",
    schema: z.strictObject({}), write: false
  },
  sharepoint_preview_folders: {
    label: "Preview matching article folders", description: "Read one page of folders or document sets matching the preset in a library. Use a tab on the destination host. Follow nextCursor even on empty pages.",
    schema: rowsSchema, write: false
  },
  sharepoint_list_folder_files: {
    label: "List files in an article folder", description: "List the direct files of a folder returned by sharepoint_preview_folders, with file ID, name and photo/document/other classification. Follow nextCursor.",
    schema: folderFilesSchema, write: false
  },
  sharepoint_read_list: {
    label: "Read SharePoint list items", description: "Pull selected columns from a list or library with a saved preset name or inline v1 preset. ID is included. Continue with nextCursor even when a filtered page is empty. Dates use UTC.",
    schema: rowsSchema, write: false
  },
  sharepoint_open_recording: {
    label: "Open or reuse a recording page",
    description: "Open a supplied SharePoint or Stream recording link in a background tab, or reuse the exact open recording. Use the returned tabId for transcript or recording tools.",
    schema: z.strictObject({ url: z.url().max(8192), tabId }),
    write: false, navigation: true
  },
  sharepoint_list_tabs: {
    label: "List tabs with transcripts or recordings",
    description: "Check the open Teams, SharePoint and Stream tabs and list those with a meeting transcript or recording: tab ID, title, URL, transcript availability and available download methods.",
    write: false,
    schema: z.strictObject({})
  },
  sharepoint_get_transcript_status: {
    label: "Check whether a transcript is ready",
    description: "Report whether the transcript in a Teams recap, SharePoint or Stream tab can be read now, and from where (Teams API or page). Without tabId, uses the active matching tab, else the most recently used one.",
    write: false,
    schema: z.strictObject({ tabId })
  },
  sharepoint_get_transcript: {
    label: "Read a meeting transcript",
    description: "Read the meeting transcript from a Teams recap, SharePoint or Stream tab with speaker names, as VTT, plain text ([time] Speaker: text) or JSON cues. Large transcripts are returned in parts: pass nextOffset as offset (characters for vtt/txt, cues for json). The recording may need to play briefly or the Transcript tab be opened first.",
    write: false,
    schema: z.strictObject({
      tabId,
      format: z.enum(["vtt", "txt", "json"]),
      offset: z.number().int().nonnegative().optional()
    })
  },
  sharepoint_get_recording_info: {
    label: "Read recording download options",
    description: "Report the recording in a Teams recap, SharePoint or Stream tab: title, length, file name and size when known, and which download methods are available. Does not download anything.",
    write: false,
    schema: z.strictObject({ tabId })
  },
  sharepoint_list_token_hosts: {
    label: "List SharePoint hosts with a captured sign-in",
    description: "List the SharePoint hosts the extension has captured a sign-in token for, with capture time and whether it is still fresh (under 30 minutes). Token values are never returned.",
    write: false,
    schema: z.strictObject({})
  }
};
