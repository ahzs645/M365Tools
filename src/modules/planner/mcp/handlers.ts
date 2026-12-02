/**
 * Planner MCP tools, extension side (no zod). Must list the same tool names
 * as ./tools.ts. The shared bridge (src/background/mcpBridge.ts) checks the
 * module and MCP settings and refuses writes unless "Allow reviewed writes" is
 * on for Planner; {@link plannerMcp.isWrite} decides which calls write.
 */
import { openServicePage } from "../../../background/servicePages.ts";
import type { BackgroundMcp, McpToolHandler } from "../../../background/types.ts";
import {
  apply,
  applyDates,
  applyLabels,
  auditTitles,
  checklistInventory,
  cleanupLegacy,
  getSyncPlan,
  labelInventory,
  preview,
  previewCsv,
  previewDates,
  previewLabels,
  readLeadership,
  setupBuckets
} from "../sync/worker.ts";

import { isPlannerUrl, plannerMessage, PREMIUM_PLAN_URL, type PlannerPageSummary } from "../protocol.ts";
import { matchingTabs, tabSummary } from "../../teams/mcp/shared.ts";
import { sendToTab } from "../../../shared/chrome.ts";

import { readTasks } from "./readTasks.ts";

const handlers: Record<string, McpToolHandler> = {
  planner_open_page: input => openServicePage(input.service === "todo" ? "todo" : "planner", input),
  planner_read_tasks: readTasks,
  async planner_list_tabs() {
    const tabs = await matchingTabs(isPlannerUrl);
    const summaries = await Promise.all(tabs.map(async (tab) => {
      const reply = await sendToTab<PlannerPageSummary>(tab.id!, plannerMessage("getPageSummary"), { frameId: 0 });
      const page = reply.ok ? reply.response : undefined;
      return {
        ...tabSummary(tab),
        name: page?.name ?? null,
        service: page?.serviceType ?? null,
        planType: page?.planType ?? null,
        premiumDestination: PREMIUM_PLAN_URL.test(tab.url ?? "")
      };
    }));
    return { tabs: summaries };
  },
  planner_get_leadership_view: () => readLeadership(),
  planner_get_sync_plan: () => getSyncPlan(),
  planner_preview_jira_sync: (input) => preview(input.snapshot),
  planner_preview_combined_labels: (input) => previewLabels(input.snapshot),
  planner_apply_combined_labels: (input) => applyLabels(input.previewId, input.labelIds, input.issueIds),
  planner_preview_jira_csv: (input) =>
    previewCsv(input.csv as string, input.origin as string, input.projectId as string, input.timeZone as string | undefined),
  planner_apply_jira_sync: (input) => apply(input.previewId, input.issueIds),
  planner_preview_planned_dates: (input) => previewDates(input.snapshot),
  planner_apply_planned_dates: (input) => applyDates(input.previewId, input.issueIds),
  planner_get_checklist_inventory: () => checklistInventory(),
  planner_setup_sync_buckets: (input) => setupBuckets(input.includeOriginal, input.apply),
  planner_cleanup_legacy_subtasks: (input) => cleanupLegacy(input.issueIds, input.confirm),
  planner_rename_legacy_subtasks: (input) => cleanupLegacy(input.issueIds, input.apply, true),
  planner_audit_titles: () => auditTitles(),
  planner_label_inventory: () => labelInventory()
};

const ALWAYS_WRITES = new Set(["planner_apply_jira_sync", "planner_apply_combined_labels", "planner_apply_planned_dates"]);

export const plannerMcp: BackgroundMcp = {
  handlers,
  isWrite(tool, input) {
    return (
      ALWAYS_WRITES.has(tool) ||
      (tool === "planner_setup_sync_buckets" && !!input?.apply) ||
      (tool === "planner_rename_legacy_subtasks" && !!input?.apply) ||
      (tool === "planner_cleanup_legacy_subtasks" && !!input?.confirm)
    );
  }
};
