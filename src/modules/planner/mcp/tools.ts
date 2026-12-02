/**
 * Planner MCP tools (Node side only: imports zod). The extension side lives in
 * ./handlers.ts and must list the same tool names.
 */
import { z } from "zod";
import type { McpToolDefinition } from "../../../core/mcp.ts";
import { guid } from "../sync/core.ts";

const numberId = z.string().regex(/^\d{1,30}$/);

export const plannerTools: Record<string, McpToolDefinition<z.ZodType>> = {
  planner_open_page: {
    label: "Open or reuse Planner or To Do",
    description: "Find or open a background Planner or To Do tab. Supply a plan or list URL to open that exact page. For a named To Do list, open To Do and pass its tabId and name to planner_read_tasks.",
    schema: z.strictObject({ service: z.enum(["planner", "todo"]), url: z.url().max(8192).optional(), tabId: z.number().int().nonnegative().optional() }),
    write: false, navigation: true
  },
  planner_read_tasks: {
    label: "Read Basic plan or To Do list tasks",
    description: "Read a page of tasks in a specific tab. For To Do pass a list name or resourceId, or use the selected list. Duplicate names return choices. For Basic Planner, pass the plan resourceId to check the destination. Use nextOffset for more.",
    schema: z.strictObject({ tabId: z.number().int().nonnegative(), name: z.string().trim().min(1).max(500).optional(), resourceId: z.string().min(1).max(2048).optional(),
      offset: z.number().int().nonnegative().optional(), limit: z.number().int().min(1).max(100).optional() }),
    write: false
  },
  planner_list_tabs: {
    label: "List Planner and To Do tabs",
    description: "List open Planner and To Do pages with their plan or list name. To use sync tools, connect a destination in the Jira sync workspace and check planner_get_sync_plan.",
    schema: z.strictObject({}),
    write: false
  },
  planner_get_sync_plan: {
    label: "Read the connected Planner Premium plan",
    description: "Read the bound Premium plan, its buckets and task count.",
    write: false,
    schema: z.strictObject({})
  },
  planner_get_leadership_view: {
    label: "Read the Planner leadership view",
    description:
      "List cards in In Progress and Review and Assessment with dates, and verify which meeting cards remain on the connected plan.",
    write: false,
    schema: z.strictObject({})
  },
  planner_preview_jira_sync: {
    label: "Preview Jira changes in Planner Premium",
    description:
      "Compare a Jira Planner sync JSON snapshot with the connected plan. Reports changes, conflicts, meeting and exclude-from-planner exclusions, and excluded cards already present. Include parents when previewing their checklist items.",
    write: false,
    schema: z.strictObject({ snapshot: z.json() })
  },
  planner_preview_jira_csv: {
    label: "Preview a Jira CSV export in Planner Premium",
    description:
      "Map an English Jira Export CSV (all fields) to the built-in Planner preset with the meeting and exclude-from-planner rules. Pass the Jira origin, numeric project ID and time zone used by Jira in the CSV.",
    write: false,
    schema: z.strictObject({
      csv: z.string().min(1).max(800000),
      origin: z.url(),
      projectId: numberId,
      timeZone: z.string().min(1).max(100).optional()
    })
  },
  planner_apply_jira_sync: {
    label: "Apply reviewed changes to Planner Premium",
    description:
      "Apply one to ten reviewed Jira issue IDs from the latest preview in the connected plan. Requires reviewed writes to be enabled in Chrome.",
    write: true,
    schema: z.strictObject({ previewId: z.uuid(), issueIds: z.array(numberId).min(1).max(10) })
  },
  planner_get_checklist_inventory: {
    label: "Audit Planner Checklist item states",
    description: "Read each native Checklist item in the bound plan with its stable ID, parent ID, title and checked state.",
    write: false,
    schema: z.strictObject({})
  },
  planner_preview_planned_dates: {
    label: "Preview native Planner Start and Finish dates",
    description: "Compare Jira planned start and due dates with the native Planner dates of the linked parent cards.",
    write: false,
    schema: z.strictObject({ snapshot: z.json() })
  },
  planner_apply_planned_dates: {
    label: "Apply reviewed Planner Start and Finish changes",
    description:
      "Apply one to ten reviewed planned date changes to linked Planner cards and read back the dates the scheduling service saved.",
    write: true,
    schema: z.strictObject({ previewId: z.uuid(), issueIds: z.array(numberId).min(1).max(10) })
  },
  planner_setup_sync_buckets: {
    label: "Set up the Planner bucket preset",
    description:
      "Preview or create up to ten missing buckets for the Jira-to-Planner preset. Select includeOriginal to include the original Planner buckets as well.",
    write: true,
    schema: z.strictObject({ includeOriginal: z.boolean().default(false), apply: z.boolean().default(false) })
  },
  planner_cleanup_legacy_subtasks: {
    label: "Review redundant Planner subtasks",
    description:
      "Preview earlier native subtasks that have an unchanged, verified replacement in the parent Checklist. With explicit approval, pass issueIds and confirm to delete only those redundant subtasks.",
    write: true,
    destructive: true,
    schema: z.strictObject({ issueIds: z.array(numberId).min(1).max(10).optional(), confirm: z.boolean().default(false) })
  },
  planner_rename_legacy_subtasks: {
    label: "Remove old Jira prefixes from legacy subtask titles",
    description:
      "Preview older native subtasks with a verified Checklist copy and remove the Jira key prefix from selected titles. Keeps the tasks and their Checklist items.",
    write: true,
    schema: z.strictObject({ issueIds: z.array(numberId).min(1).max(10).optional(), apply: z.boolean().default(false) })
  },
  planner_audit_titles: {
    label: "Audit Jira prefixes in Planner titles",
    description: "Read the connected plan and find Jira issue key prefixes in task and checklist titles.",
    write: false,
    schema: z.strictObject({})
  },
  planner_label_inventory: {
    label: "Read Planner label slots",
    description: "List label definitions in the bound Planner Premium plan and count their task associations.",
    write: false,
    schema: z.strictObject({})
  },
  planner_preview_combined_labels: {
    label: "Preview combined Jira labels in Planner Premium",
    description:
      "Review how Jira EMR, work category and labels fit into the connected plan’s label slots and which synced cards would change. Overflow stays in card notes.",
    write: false,
    schema: z.strictObject({ snapshot: z.json() })
  },
  planner_apply_combined_labels: {
    label: "Apply reviewed Planner label changes",
    description:
      "Pass one to ten reviewed labelIds to prepare blank slots. Then pass one to ten reviewed issueIds to update card labels. Requires reviewed writes in Chrome.",
    write: true,
    schema: z.strictObject({
      previewId: z.uuid(),
      labelIds: z.array(z.string().regex(guid)).min(1).max(10).optional(),
      issueIds: z.array(numberId).min(1).max(10).optional()
    })
  }
};
