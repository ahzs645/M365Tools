import { importExclusion } from "./exclusions.ts";
import { groupBy } from "./groupBy.ts";
import type { Exclusion, LabelInventory, PlannerLabel } from "./types.ts";

const lifecycle = new Set([
  "closed",
  "in progress",
  "deleted",
  "done",
  "to do",
  "paused",
  "frozen",
  "blocked",
  "review and assessment",
  "up next",
  "paused - zombie bucket",
  "template - no touchy"
]);
const reporting = new Set(["gap-analysis", "enhancement", "up-next"]);
const labelKey = (value: unknown) => String(value ?? "").trim().toLowerCase();
const idKey = (value: unknown) => String(value ?? "").toLowerCase();
const clean = (value: unknown) => (typeof value === "string" ? value.trim() : "");

/** A parent card's Jira fields that feed the combined labels. */
export interface LabelTask {
  issueId: string;
  key: string;
  title: string;
  subtask?: boolean;
  emr?: unknown;
  category?: unknown;
  labels?: unknown;
  sourceUpdated?: string;
}

interface LabelEntry {
  key: string;
  name: string;
  priority: number;
  reason?: string;
}

export interface LabelCandidate extends LabelEntry {
  count: number;
}

export interface LabelDefinition {
  labelId: string;
  name: string;
}

export interface LabelChange {
  labelId: string;
  name: string;
}

export interface LabelRemoval {
  labelId: string;
  associationId: string;
  name: string;
}

export interface LabelChangeRow {
  issueId: string;
  key: string;
  title: string;
  taskId: string;
  labels: string[];
  add: LabelChange[];
  remove: LabelRemoval[];
  action: "update" | "unchanged";
}

export interface LabelIssueRow {
  issueId: string;
  key: string;
  title: string;
  taskId?: string;
  action: "excluded" | "conflict";
  reason: string;
  exclusion?: string;
  labels?: undefined;
  add?: undefined;
  remove?: undefined;
}

export type LabelRow = LabelChangeRow | LabelIssueRow;

export interface LabelPlan {
  definitions: LabelDefinition[];
  overflow: LabelCandidate[];
  rows: LabelRow[];
  totalValues: number;
  slotCount: number;
}

/** Per issue: lower-case label ID → association ID created by the sync. */
export type LabelBindings = Record<string, Record<string, string>>;

function sourceLabels(task: LabelTask): LabelEntry[] {
  const labels = new Map<string, LabelEntry>();
  const add = (value: unknown, priority: number, reason?: string) => {
    const name = clean(value),
      key = labelKey(name);
    if (!name) return;
    const previous = labels.get(key);
    if (!previous || priority < previous.priority) labels.set(key, { key, name, priority, reason });
  };
  for (const name of Array.isArray(task.emr) ? task.emr : []) add(name, 0);
  const category = clean(task.category);
  if (category)
    add(
      category,
      lifecycle.has(labelKey(category)) ? 5 : 1,
      lifecycle.has(labelKey(category)) ? "Existing workflow or source category" : undefined
    );
  const project = task.key.slice(0, task.key.lastIndexOf("-")).toLowerCase();
  for (const name of Array.isArray(task.labels) ? task.labels : []) {
    const key = labelKey(name);
    const internal = (key.startsWith(project + "-") && key.endsWith("-qa")) || /^planner-src-[a-f0-9]+$/.test(key);
    add(name, internal ? 5 : reporting.has(key) ? 2 : 3, internal ? "Test or import label" : undefined);
  }
  return [...labels.values()];
}

export function planCombinedLabels(
  tasks: LabelTask[],
  inventory: LabelInventory,
  records: Record<string, { taskId?: string }>,
  owned: LabelBindings = {}
): LabelPlan {
  const parents = tasks.filter((task) => !task.subtask);
  const exclusions = new Map<string, Exclusion | undefined>(parents.map((task) => [task.issueId, importExclusion(task)]));
  const byIssue = new Map(
    parents.filter((task) => !exclusions.get(task.issueId)).map((task) => [task.issueId, sourceLabels(task)])
  );
  const candidates = new Map<string, LabelCandidate>();
  for (const entries of byIssue.values())
    for (const entry of entries) {
      const previous = candidates.get(entry.key);
      const preferred = previous && previous.priority <= entry.priority ? previous : entry;
      candidates.set(entry.key, { ...preferred, count: (previous?.count ?? 0) + 1 });
    }
  const names = new Map<string, PlannerLabel & { planned?: boolean }>();
  const slots = new Map(inventory.labels.map((label) => [idKey(label.id), label]));
  const empty: PlannerLabel[] = [];
  for (const label of inventory.labels) {
    const key = labelKey(label.text);
    if (!key) empty.push(label);
    else {
      if (names.has(key)) throw new Error("Duplicate label names already exist in this Planner plan.");
      names.set(key, label);
    }
  }
  const sorted = [...candidates.values()].sort(
    (a, b) => a.priority - b.priority || b.count - a.count || a.name.localeCompare(b.name)
  );
  const definitions: LabelDefinition[] = [];
  const overflow: LabelCandidate[] = [];
  for (const candidate of sorted) {
    if (candidate.priority >= 5 || candidate.name.length > 50) {
      overflow.push({ ...candidate, reason: candidate.reason ?? "Label is too long" });
    } else if (!names.has(candidate.key)) {
      const slot = empty.shift();
      if (!slot) overflow.push({ ...candidate, reason: "No available Planner label slot" });
      else {
        names.set(candidate.key, { ...slot, text: candidate.name, planned: true });
        definitions.push({ labelId: slot.id, name: candidate.name });
      }
    }
  }
  const relations = groupBy(inventory.associations, (item) => idKey(item.taskId));
  const rows = parents.map((task): LabelRow => {
    const taskId = records[task.issueId]?.taskId;
    const exclusion = exclusions.get(task.issueId);
    if (exclusion)
      return {
        issueId: task.issueId,
        key: task.key,
        title: task.title,
        taskId,
        action: "excluded",
        reason: exclusion.reason,
        exclusion: exclusion.code
      };
    const desired = (byIssue.get(task.issueId) ?? [])
      .filter((item) => item.priority < 5 && item.name.length <= 50)
      .flatMap((item) => (names.has(item.key) ? [names.get(item.key)!] : []));
    if (!taskId)
      return {
        issueId: task.issueId,
        key: task.key,
        title: task.title,
        action: "conflict",
        reason: "Sync the Planner card before applying labels."
      };
    const current = relations.get(idKey(taskId)) ?? [];
    const currentByLabel = new Map(current.map((item) => [idKey(item.labelId), item]));
    const desiredIds = new Set(desired.map((label) => idKey(label.id)));
    const previous = owned[task.issueId] ?? {};
    // Every desired label has a non-empty name (it was found by name).
    const add = desired
      .filter((label) => !currentByLabel.has(idKey(label.id)))
      .map((label) => ({ labelId: label.id, name: label.text as string }));
    const remove = current
      .filter((item) => !desiredIds.has(idKey(item.labelId)) && previous[idKey(item.labelId)] === item.id)
      .map((item) => ({
        labelId: item.labelId,
        associationId: item.id,
        name: slots.get(idKey(item.labelId))?.text || item.labelId
      }));
    return {
      issueId: task.issueId,
      key: task.key,
      title: task.title,
      taskId,
      labels: desired.map((label) => label.text as string),
      add,
      remove,
      action: add.length || remove.length ? "update" : "unchanged"
    };
  });
  return { definitions, overflow, rows, totalValues: candidates.size, slotCount: inventory.labels.length };
}
