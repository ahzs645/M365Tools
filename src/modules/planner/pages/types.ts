/**
 * Loose shapes of the Planner / To Do data handled by the Planner extension
 * pages (results, import). Microsoft payloads vary between Graph, PSS,
 * Substrate and DOM scraping, so every field is optional.
 *
 * Owner: Planner pages port. The Planner core port may move shared types
 * elsewhere later.
 */

export interface PlannerChecklistItem {
  id?: string;
  title?: string;
  isChecked?: boolean;
  [key: string]: unknown;
}

export interface PlannerTaskDetails {
  description?: string;
  /** Graph: keyed by checklist item id. */
  checklist?: Record<string, PlannerChecklistItem>;
  references?: unknown;
  [key: string]: unknown;
}

export interface PlannerLabel {
  id?: string;
  name?: string;
}

/** A task as stored in `plannerExportData.tasks` (API or DOM-scraped). */
export interface PlannerExportTask {
  id: string;
  title?: string;
  bucketId?: string;
  bucketName?: string;
  bucket?: string;
  /** Number (API) or "50%" (DOM). */
  percentComplete?: number | string;
  priority?: number;
  startDateTime?: string;
  dueDateTime?: string;
  duration?: string;
  /** DOM/PSS data: display names. */
  assignedTo?: string[];
  assignedUsers?: unknown[];
  /** Graph data: keyed by user id. */
  assignments?: Record<string, unknown>;
  description?: string;
  /** To Do: checklist directly on the task. */
  checklist?: PlannerChecklistItem[];
  notes?: unknown;
  labels?: Array<string | PlannerLabel>;
  customFields?: unknown;
  appliedCategories?: unknown;
  references?: unknown;
  parentId?: string;
  outlineNumber?: string;
  order?: number;
  isSummaryTask?: boolean;
  isMilestone?: boolean;
  isCritical?: boolean;
  detailsAvailable?: boolean;
  source?: string;
  raw?: {
    labelIds?: Array<string | PlannerLabel>;
    labels?: Array<string | PlannerLabel>;
    customFields?: unknown;
    [key: string]: unknown;
  };
  [key: string]: unknown;
}

export interface PlannerBucket {
  id: string;
  name: string;
  orderHint?: string;
}

/** `chrome.storage.local.plannerExportData`, written by the Planner content script. */
export interface PlannerExportData {
  serviceType?: string;
  planType?: string;
  source?: string;
  plan?: { id?: string; title?: string; [key: string]: unknown };
  planName?: string;
  planUrl?: string;
  tasks?: PlannerExportTask[];
  buckets?: PlannerBucket[];
  bucketMap?: Record<string, string>;
  detailsMap?: Record<string, PlannerTaskDetails | undefined>;
  labels?: PlannerLabel[];
  warnings?: unknown[];
  exportedAt?: string;
  [key: string]: unknown;
}

/** Original `{ success, data?, error? }` response shape from the background / content script. */
export interface PlannerResponse<T> {
  success?: boolean;
  data?: T;
  error?: string;
}

/** `getImportSession` data (Planner Premium / PSS). */
export interface PremiumImportSession {
  baseUrl?: string;
  token?: string;
  buckets?: PlannerBucket[];
  resources?: Array<{ id: string; name?: string; userPrincipalName?: string }>;
  plannerUrl?: string;
}

/** `getBasicImportSession` data (Planner Basic / Graph). */
export interface BasicImportSession {
  planId?: string;
  token?: string;
  buckets?: PlannerBucket[];
  plannerUrl?: string;
}

/** A To Do list returned by `getToDoListsViaPage`. */
export interface ToDoList {
  id: string;
  name?: string;
  wellknownListName?: string;
  [key: string]: unknown;
}

/** A task created by `createToDoTaskViaPage` (Substrate uses `Id`). */
export interface ToDoCreatedTask {
  Id?: string;
  id?: string;
  [key: string]: unknown;
}
