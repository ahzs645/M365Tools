/**
 * Shapes shared by the Jira ⇄ Planner Premium sync logic, the sync worker and
 * the sync pages. Pure types: no chrome.*, DOM or Node references.
 */

/** Identity of the Jira project an export came from. */
export interface JiraSource {
  origin: string;
  projectId: string;
  projectKey: string;
  projectName: string;
}

/** One Jira work item in a `jira-planner-sync/v1` export (or a mapped Jira CSV row). */
export interface JiraExportTask {
  issueId: string;
  key: string;
  title: string;
  issueUrl: string;
  subtask: boolean;
  sourceUpdated: string;
  bucket?: string;
  parentIssueId?: string;
  complete?: boolean;
  status?: string;
  category?: string;
  labels?: string[];
  emr?: string[];
  description?: string;
  priority?: string;
  plannedStart?: string;
  plannedDue?: string;
  actualFinish?: string;
  statementOfWork?: string[];
}

/** A task whose fields have not been validated yet (preset and exclusion rules check each field themselves). */
export type LooseJiraTask = { [K in keyof JiraExportTask]?: unknown };

export interface JiraExport {
  format: string;
  source: JiraSource;
  tasks: JiraExportTask[];
  nextPageToken?: string;
}

export interface Exclusion {
  code: string;
  reason: string;
}

/** A validated export task, mapped through the built-in preset. */
export interface ParsedTask {
  issueId: string;
  key: string;
  title: string;
  bucket: string;
  notes: string;
  hasDescription: boolean;
  issueUrl: string;
  subtask: boolean;
  sourceUpdated: string;
  parentIssueId?: string;
  complete: boolean;
  exclusion?: Exclusion;
}

export interface ParsedExport {
  source: JiraSource;
  tasks: ParsedTask[];
}

// ---------------------------------------------------------------------------
// Planner Premium board, as returned by `globalThis.plannerJiraSync` in the bound tab
// ---------------------------------------------------------------------------

export interface PlannerTask {
  id: string;
  name: string;
  bucketId?: string | null;
  notes?: string;
  parentId?: string | null;
  start?: string | null;
  finish?: string | null;
}

export interface PlannerBucket {
  id: string;
  name: string;
}

export interface PlannerChecklistItem {
  id: string;
  taskId: string;
  name: string;
  completed?: boolean;
}

export interface PlannerBoard {
  planId?: string;
  tasks: PlannerTask[];
  buckets: PlannerBucket[];
  checklists?: PlannerChecklistItem[];
}

export interface PlannerLabel {
  id: string;
  text?: string | null;
  color?: unknown;
  colorIndex?: unknown;
}

export interface LabelAssociation {
  id: string;
  labelId: string;
  taskId: string;
}

export interface LabelInventory {
  labels: PlannerLabel[];
  associations: LabelAssociation[];
}

// ---------------------------------------------------------------------------
// Sync journal and preview rows
// ---------------------------------------------------------------------------

/** Card or checklist state compared by {@link sameState}. Cards use title/bucket/notes/parentId, checklist items title/complete/parentId. */
export interface SyncState {
  title: string;
  bucket?: string | null;
  notes?: string;
  parentId?: string | null;
  complete?: boolean;
}

/** Journal entry for one Jira issue. */
export interface SyncRecord {
  kind?: "checklist";
  taskId?: string;
  checklistId?: string;
  state?: SyncState;
  pending?: SyncState;
  sourceUpdated?: string;
  beforeIds?: string[];
  legacyTaskId?: string;
  legacyState?: SyncState;
}

export type SyncRecords = Record<string, SyncRecord>;

export type RowAction =
  | "create"
  | "update"
  | "recover"
  | "unchanged"
  | "conflict"
  | "skipped"
  | "deferred"
  | "excluded"
  | "checklistCreate"
  | "checklistUpdate"
  | "checklistRecover";

export interface ExistingCard {
  taskId: string;
  title?: string;
  bucket?: string | null;
  checklistItems?: number;
  nativeSubtasks?: number;
}

export interface PreviewRow {
  issueId: string;
  key: string;
  issueUrl: string;
  sourceUpdated: string;
  parentIssueId?: string;
  desired: SyncState;
  action: RowAction;
  reason?: string;
  before?: SyncState;
  taskId?: string;
  kind?: "checklist";
  checklistId?: string;
  legacyTaskId?: string;
  legacyState?: SyncState;
  exclusion?: string;
  existingCards?: ExistingCard[];
}

export interface ExclusionSummary {
  count: number;
  existingCards: number;
}
