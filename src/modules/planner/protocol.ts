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
  "getPageSummary",
  "refreshContext",
  "getContext",
  "extractPlan",
  "addTask",
  "getBuckets",
  "readToDoTaskPage",
  "getToDoListsViaPage",
  "createToDoTaskViaPage",
  "addToDoSubtaskViaPage"
] as const;

/**
 * Broadcasts from the Planner background to extension pages (side panel,
 * results). `extractionProgress` is also sent by the content script and
 * forwarded to listening pages as-is.
 */
export const PLANNER_BROADCAST_ACTIONS = ["extractionStateChanged"] as const;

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
export type PlannerBroadcastAction = (typeof PLANNER_BROADCAST_ACTIONS)[number];
export type PlannerAction = PlannerBackgroundAction | PlannerContentAction | PlannerSyncAction | PlannerBroadcastAction;

export type PlannerMessage = ModuleMessage<PlannerAction> & { module: "planner" };

export function plannerMessage(action: PlannerAction, payload: Record<string, unknown> = {}): PlannerMessage {
  return { ...payload, module: "planner", action };
}

export function isPlannerMessage(value: unknown): value is PlannerMessage {
  return (
    !!value &&
    typeof value === "object" &&
    (value as { module?: unknown }).module === "planner" &&
    typeof (value as { action?: unknown }).action === "string"
  );
}

export function isBackgroundAction(action: string): action is PlannerBackgroundAction {
  return (PLANNER_BACKGROUND_ACTIONS as readonly string[]).includes(action);
}

export function isSyncAction(action: string): action is PlannerSyncAction {
  return (PLANNER_SYNC_ACTIONS as readonly string[]).includes(action);
}

export const PLANNER_HOST_MATCHES = [
  "https://planner.cloud.microsoft/*",
  "https://tasks.office.com/*",
  "https://to-do.office.com/*"
];

export const isPlannerUrl = (url: string | undefined): boolean =>
  !!url && PLANNER_HOST_MATCHES.some((pattern) => url.startsWith(pattern.slice(0, -1)));

export interface PlannerPageSummary {
  ready?: boolean;
  serviceType: "planner" | "todo";
  planType: "basic" | "premium" | null;
  name: string | null;
  id: string | null;
}

/** Matches a Planner Premium plan URL (the Jira export / sync / leadership tools need one). */
export const PREMIUM_PLAN_URL = /^https:\/\/planner\.cloud\.microsoft\/[^?#]*\/premiumplan\/[0-9a-f-]{36}(?:[/?#]|$)/i;

// ---------------------------------------------------------------------------
// Payloads
// ---------------------------------------------------------------------------

/** Progress reported while a plan or list is extracted (content script and background). */
export interface ExtractionProgress {
  status: string;
  message?: string;
  total?: number;
  current?: number;
}

export type ExtractionStatus = "idle" | "extracting" | "complete" | "error";

/** Background extraction state (`chrome.storage.local.extractionState`, `getExtractionState`). */
export interface ExtractionState {
  status: ExtractionStatus;
  progress: ExtractionProgress | null;
  startedAt: number | null;
  completedAt: number | null;
  error: string | null;
  taskCount: number;
  method: string | null;
}

export type PlannerServiceType = "planner" | "todo";
export type PlannerPlanType = "premium" | "basic";

/** Reply to the content action `getContext`. */
export interface PlannerTabContext {
  serviceType: PlannerServiceType | null;
  token: string | null;
  planId: string | null;
  planType: PlannerPlanType | null;
  planName: string | null;
  hasPlan: boolean;
  hasToken: boolean;
  pssToken: string | null;
  pssProjectId: string | null;
  hasPssAccess: boolean;
  listId: string | null;
  listName: string | null;
  hasList: boolean;
  tokenSource?: string;
}

/** Reply shape the Planner background and content script use (kept from Planner Exporter). */
export type PlannerReply<T = unknown> = { success: true; data?: T; [key: string]: unknown } | { success: false; error: string; [key: string]: unknown };
