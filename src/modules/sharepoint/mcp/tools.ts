/**
 * SharePoint & Stream MCP tools (Node side: zod schemas). All read-only.
 * Handlers live in ./handlers.ts and must list the same names.
 */
import { z } from "zod";
import type { McpToolDefinition } from "../../../core/mcp.ts";

const tabId = z.number().int().nonnegative().optional();

export const sharepointTools: Record<string, McpToolDefinition<z.ZodType>> = {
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
