/**
 * Message protocol for the Planner module. Action names are the original
 * Planner Exporter names; every message is `{ module: "planner", action, ...payload }`.
 *
 * Owner: the Planner core port. The sync and pages ports may read this file;
 * refine payload types here rather than redefining them.
 */
import type { ModuleMessage } from "../../core/messages.ts";

/** Export, To Do and import actions handled by the Planner background (planner core port). */
export const PLANNER_BACKGROUND_ACTIONS = [
  "storeToken",
  "getTokens",
  "getTabId",
  "getExtractionState",
  "domExtractionStarted",
  "domExtractionCompleted",
  "domExtractionFailed",
  "extractionProgress",
  "fetchBasicPlan",
  "fetchToDoList",
  "createToDoTask",
  "addToDoChecklistItem",
  "importTasksToToDo",
  "fetchPremiumPlan",
  "getToDoImportSession",
  "getBasicImportSession",
  "createBasicBucket",
  "createBasicImportTask",
  "updateBasicTaskDetails",
  "getImportSession",
  "createImportBucket",
  "createImportTask",
  "setTaskParent",
  "createImportChecklist",
  "openResults",
  "downloadFile"
] as const;

/** Content-script actions (panel/background → Planner or To Do tab). */
export const PLANNER_CONTENT_ACTIONS = [
  "refreshContext",
  "getContext",
  "extractPlan",
  "addTask",
  "getBuckets",
  "getToDoListsViaPage",
  "createToDoTaskViaPage",
  "addToDoSubtaskViaPage"
] as const;

/** Jira ⇄ Planner Premium sync actions (planner sync port, src/modules/planner/sync/worker.ts). */
export const PLANNER_SYNC_ACTIONS = [
  "plannerSync:popupPreview",
  "plannerSync:resumePopupReview",
  "plannerSync:leadership",
  "plannerSync:connect",
  "plannerSync:state",
  "plannerSync:preview",
  "plannerSync:previewLabels",
  "plannerSync:previewDates",
  "plannerSync:applyDates",
  "plannerSync:applyLabels",
  "plannerSync:apply",
  "plannerSync:buckets"
] as const;

export type PlannerBackgroundAction = (typeof PLANNER_BACKGROUND_ACTIONS)[number];
export type PlannerContentAction = (typeof PLANNER_CONTENT_ACTIONS)[number];
export type PlannerSyncAction = (typeof PLANNER_SYNC_ACTIONS)[number];
export type PlannerAction = PlannerBackgroundAction | PlannerContentAction | PlannerSyncAction;

export type PlannerMessage = ModuleMessage<PlannerAction> & { module: "planner" };

export function plannerMessage(action: PlannerAction, payload: Record<string, unknown> = {}): PlannerMessage {
  return { ...payload, module: "planner", action };
}

export function isSyncAction(action: string): action is PlannerSyncAction {
  return (PLANNER_SYNC_ACTIONS as readonly string[]).includes(action);
}

export const PLANNER_HOST_MATCHES = [
  "https://planner.cloud.microsoft/*",
  "https://tasks.office.com/*",
  "https://to-do.office.com/*"
];
