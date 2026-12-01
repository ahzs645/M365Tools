import { importExclusion } from "./exclusions.ts";
import { groupBy } from "./groupBy.ts";
import { descriptionHeading, presetBucket, presetNotes } from "./preset.ts";
import type {
  ExistingCard,
  JiraSource,
  LooseJiraTask,
  ParsedExport,
  ParsedTask,
  PlannerBoard,
  PlannerBucket,
  PlannerChecklistItem,
  PlannerTask,
  PreviewRow,
  RowAction,
  SyncRecord,
  SyncRecords,
  SyncState
} from "./types.ts";

export const format = "jira-planner-sync/v1";
export const guid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const keyPattern = /^[A-Z][A-Z0-9_]*$/;
const numeric = /^\d{1,30}$/;
const clean = (value: unknown, max: number): value is string =>
  typeof value === "string" && !!value.trim() && value.length <= max;
const jiraTitlePrefix = /^\[[A-Z][A-Z0-9_]*-\d+\]\s+(?=\S)/;
export const plainTitle = (title: string): string => title.trim().replace(jiraTitlePrefix, "");

/** Planner Premium plan ID from a planner.cloud.microsoft URL. Throws on an invalid URL, like `new URL`. */
export function planId(url: string | undefined): string | undefined {
  const parsed = new URL(url as string);
  if (parsed.origin !== "https://planner.cloud.microsoft") return undefined;
  const id = parsed.pathname.match(/\/premiumplan\/([^/]+)(?:\/|$)/i)?.[1];
  return guid.test(id ?? "") ? id!.toLowerCase() : undefined;
}

interface LooseExport {
  format?: unknown;
  source?: { origin?: unknown; projectId?: unknown; projectKey?: unknown; projectName?: unknown };
  tasks?: unknown;
  nextPageToken?: unknown;
}

export function parseExport(input: unknown): ParsedExport {
  const value = input as LooseExport | null | undefined;
  if (
    !value ||
    value.format !== format ||
    !value.source ||
    !Array.isArray(value.tasks) ||
    value.tasks.length > 5000 ||
    value.nextPageToken
  )
    throw new Error("Choose a complete Jira Planner sync JSON export.");
  const { origin, projectId, projectKey, projectName } = value.source;
  const url = new URL(origin as string);
  if (
    url.origin !== origin ||
    url.protocol !== "https:" ||
    typeof projectId !== "string" ||
    !numeric.test(projectId) ||
    typeof projectKey !== "string" ||
    !keyPattern.test(projectKey) ||
    !clean(projectName, 255)
  )
    throw new Error("Invalid Jira project identity.");
  const seen = new Set<string>(),
    keys = new Set<string>();
  const tasks = (value.tasks as Array<LooseJiraTask | null | undefined>).map((candidate): ParsedTask => {
    const task = candidate as LooseJiraTask;
    if (
      !candidate ||
      typeof task.issueId !== "string" ||
      !numeric.test(task.issueId) ||
      typeof task.key !== "string" ||
      !task.key.startsWith(projectKey + "-") ||
      !numeric.test(task.key.slice(projectKey.length + 1)) ||
      !clean(task.title, 255) ||
      !clean(task.bucket, 100) ||
      task.issueUrl !== origin + "/browse/" + task.key ||
      typeof task.subtask !== "boolean" ||
      !Number.isFinite(Date.parse(task.sourceUpdated as string)) ||
      seen.has(task.issueId) ||
      keys.has(task.key)
    )
      throw new Error("Invalid or duplicate Jira work item in the export.");
    seen.add(task.issueId);
    keys.add(task.key);
    const { issueId, key, title, issueUrl, subtask, sourceUpdated, parentIssueId } = task as {
      issueId: string;
      key: string;
      title: string;
      issueUrl: string;
      subtask: boolean;
      sourceUpdated: string;
      parentIssueId?: unknown;
    };
    if (
      parentIssueId !== undefined &&
      (typeof parentIssueId !== "string" || !numeric.test(parentIssueId) || parentIssueId === issueId)
    ) {
      throw new Error("Invalid Jira parent identity for " + key + ".");
    }
    const complete =
      typeof task.complete === "boolean"
        ? task.complete
        : /^(done|closed|completed)$/i.test((task.status ?? "") as string);
    return {
      issueId,
      key,
      title: plainTitle(title),
      bucket: presetBucket(task),
      notes: presetNotes(task),
      hasDescription: typeof task.description === "string",
      issueUrl,
      subtask,
      sourceUpdated,
      parentIssueId: parentIssueId as string | undefined,
      complete,
      exclusion: importExclusion(task)
    };
  });
  return {
    source: { origin: origin as string, projectId, projectKey, projectName },
    tasks
  };
}

export function sourceKey(source: Pick<JiraSource, "origin" | "projectId">): string {
  return source.origin + "#" + source.projectId;
}

export function taskState(task: PlannerTask, buckets: PlannerBucket[]): SyncState & { notes: string } {
  return {
    title: task.name,
    bucket: task.bucketId ? buckets.find((b) => b.id === task.bucketId)?.name : null,
    notes: typeof task.notes === "string" ? task.notes : "",
    parentId: task.parentId?.toLowerCase() ?? null
  };
}

function normalizedDescription(notes: string | undefined): string | undefined {
  const start = typeof notes === "string" ? notes.indexOf(descriptionHeading) : -1;
  if (start < 0) return notes;
  return (
    notes!.slice(0, start) +
    notes!
      .slice(start)
      .replace(/(?:&#0*39;|&#x0*27;|&apos;)/gi, "'")
      .replace(/(?:&#0*34;|&#x0*22;|&quot;)/gi, '"')
      .replace(/<br\s*\/?>/gi, "<br>")
  );
}

export function sameState(left: SyncState | undefined, right: SyncState | undefined): boolean {
  return Boolean(
    left &&
      right &&
      left.title === right.title &&
      left.complete === right.complete &&
      left.bucket === right.bucket &&
      (left.notes === right.notes || normalizedDescription(left.notes) === normalizedDescription(right.notes)) &&
      (left.parentId?.toLowerCase() ?? null) === (right.parentId?.toLowerCase() ?? null)
  );
}

export function checklistState(item: PlannerChecklistItem): SyncState & { complete: boolean; parentId: string } {
  return { title: item.name, complete: item.completed === true, parentId: item.taskId.toLowerCase() };
}

type RowBase = Pick<PreviewRow, "issueId" | "key" | "issueUrl" | "sourceUpdated" | "parentIssueId" | "desired">;

function previewChecklist(
  task: ParsedTask,
  common: RowBase,
  parent: PlannerTask,
  items: PlannerChecklistItem[],
  previous: SyncRecord | undefined,
  mapped: Set<string>
): PreviewRow {
  const desired: SyncState = { title: task.title, complete: task.complete, parentId: parent.id.toLowerCase() };
  const base = { ...common, kind: "checklist" as const, desired };
  const existing = items.find((item) => item.id.toLowerCase() === previous?.checklistId?.toLowerCase());
  const before = existing ? checklistState(existing) : undefined;
  const legacyTaskId = previous?.legacyTaskId ?? previous?.taskId;
  const legacyState = previous?.legacyState ?? (previous?.taskId ? previous.state : undefined);
  const issue = (reason: string, action: RowAction = "conflict"): PreviewRow => ({ ...base, action, reason, before });
  const result = (
    action: RowAction,
    checklistId?: string,
    target: SyncState = desired,
    sourceUpdated: string = task.sourceUpdated
  ): PreviewRow => ({ ...base, action, checklistId, desired: target, sourceUpdated, before, legacyTaskId, legacyState });
  if (previous?.kind === "checklist" && previous.pending) {
    const matches = items.filter(
      (item) =>
        sameState(checklistState(item), previous.pending) &&
        (previous.checklistId
          ? item.id.toLowerCase() === previous.checklistId.toLowerCase()
          : !(previous.beforeIds ?? []).includes(item.id.toLowerCase()))
    );
    if (matches.length === 1) return result("checklistRecover", matches[0].id, previous.pending, previous.sourceUpdated);
    if (existing && sameState(before, previous.state)) return result("checklistUpdate", existing.id);
    return issue("An earlier checklist write has an uncertain outcome.");
  }
  if (previous?.kind === "checklist") {
    // sameState needs `before`, so `existing` is defined here.
    if (sameState(desired, before)) return result("unchanged", existing!.id);
    if (Date.parse(task.sourceUpdated) < Date.parse(previous.sourceUpdated!))
      return issue("This snapshot predates the last applied Jira version.", "skipped");
    if (!existing || !sameState(before, previous.state) || before!.parentId !== desired.parentId) {
      return issue("The linked checklist item was edited, removed, or moved.");
    }
    return result("checklistUpdate", existing.id);
  }
  if (items.some((item) => item.name === desired.title && !mapped.has(item.id.toLowerCase()))) {
    return issue("A checklist item already has this name without an established Jira mapping.");
  }
  return result("checklistCreate");
}

export function previewRows(exported: ParsedExport, board: PlannerBoard, records: SyncRecords): PreviewRow[] {
  const rows: PreviewRow[] = [];
  const currentTasks = new Map(board.tasks.map((item) => [item.id.toLowerCase(), item]));
  const groupByName = groupBy(board.buckets, (bucket) => bucket.name.toLowerCase());
  const groupByLink = groupBy<string | undefined, PlannerTask>(
    board.tasks,
    (item) => item.notes?.match(/<a href="([^"]+)"[^>]*>[A-Z][A-Z0-9_]*-\d+<\/a>/)?.[1]
  );
  const checklists = groupBy<string | undefined, PlannerChecklistItem>(board.checklists ?? [], (item) =>
    item.taskId.toLowerCase()
  );
  const subtasks = groupBy(
    board.tasks.filter((task) => task.parentId),
    (task) => task.parentId!.toLowerCase()
  );
  const mappedChecklists = new Set(
    Object.values(records).flatMap((record) => (record.checklistId ? [record.checklistId.toLowerCase()] : []))
  );
  const sourceTasks = new Map<string | undefined, ParsedTask>(exported.tasks.map((task) => [task.issueId, task]));
  const ordered = [...exported.tasks].sort((left, right) => Number(left.subtask) - Number(right.subtask));
  for (const task of ordered) {
    const parentRecord = task.parentIssueId ? records[task.parentIssueId] : undefined;
    const parent = parentRecord?.taskId ? currentTasks.get(parentRecord.taskId.toLowerCase()) : undefined;
    const desired: SyncState & { notes: string } = {
      title: task.title,
      bucket: task.bucket,
      notes: task.notes,
      parentId: null
    };
    const base: RowBase = {
      issueId: task.issueId,
      key: task.key,
      issueUrl: task.issueUrl,
      sourceUpdated: task.sourceUpdated,
      parentIssueId: task.parentIssueId,
      desired
    };
    const previous = records[task.issueId];
    const current = previous?.taskId ? currentTasks.get(previous.taskId.toLowerCase()) : undefined;
    const state = current ? taskState(current, board.buckets) : undefined;
    if (!task.hasDescription && state?.notes.includes(descriptionHeading)) {
      desired.notes += state.notes.slice(state.notes.indexOf(descriptionHeading));
    }
    const priorState =
      previous?.state &&
      (previous.state.notes === undefined ? { ...previous.state, notes: "Jira: " + task.issueUrl } : previous.state);
    const sameKey = groupByLink.get(task.issueUrl) ?? [];
    const matchingBuckets = groupByName.get(desired.bucket!.toLowerCase()) ?? [];
    const issue = (reason: string, action: RowAction = "conflict") =>
      rows.push({ ...base, action, reason, ...(state ? { before: state } : {}) });
    const sourceParent = sourceTasks.get(task.parentIssueId);
    const exclusion =
      task.exclusion ??
      (task.subtask && sourceParent?.exclusion
        ? {
            code: "excluded-parent",
            reason: `Parent ${sourceParent.key} is excluded (${sourceParent.exclusion.reason})`
          }
        : undefined);
    if (exclusion) {
      const existing = new Map([...(current ? [current] : []), ...sameKey].map((card) => [card.id.toLowerCase(), card]));
      const existingCards: ExistingCard[] = task.subtask
        ? []
        : [...existing].map(([id, card]) => ({
            taskId: card.id,
            title: card.name,
            bucket: taskState(card, board.buckets).bucket,
            checklistItems: checklists.get(id)?.length ?? 0,
            nativeSubtasks: subtasks.get(id)?.length ?? 0
          }));
      const checklist = previous?.checklistId
        ? checklists
            .get(parent?.id.toLowerCase())
            ?.find((item) => item.id.toLowerCase() === previous.checklistId!.toLowerCase())
        : undefined;
      const detail: Partial<PreviewRow> = task.subtask
        ? {
            kind: "checklist",
            checklistId: checklist?.id,
            desired: { title: task.title, complete: task.complete, parentId: parent?.id.toLowerCase() }
          }
        : { existingCards };
      rows.push({ ...base, ...detail, action: "excluded", reason: exclusion.reason, exclusion: exclusion.code });
    } else if (task.subtask && !task.parentIssueId) {
      issue("The Jira export lacks the numeric parent issue ID for this subtask.", "skipped");
    } else if (task.subtask && !sourceParent) {
      issue("Include the Jira parent in the export to check import exclusions.");
    } else if (task.subtask && !parent) {
      issue("Sync the Jira parent task first.", "deferred");
    } else if (task.subtask) {
      rows.push(
        previewChecklist(task, base, parent!, checklists.get(parent!.id.toLowerCase()) ?? [], previous, mappedChecklists)
      );
    } else if (matchingBuckets.length > 1 || matchingBuckets.some((bucket) => bucket.name !== desired.bucket)) {
      issue("The destination bucket name is ambiguous. Review the existing buckets.");
    } else if (previous?.pending) {
      if (!previous.taskId && sameKey.length === 1 && sameState(taskState(sameKey[0], board.buckets), previous.pending)) {
        rows.push({
          ...base,
          desired: previous.pending,
          sourceUpdated: previous.sourceUpdated!,
          action: "recover",
          taskId: sameKey[0].id
        });
      } else if (current && sameState(state, previous.pending)) {
        rows.push({
          ...base,
          desired: previous.pending,
          sourceUpdated: previous.sourceUpdated!,
          action: "recover",
          taskId: current.id
        });
      } else if (current && sameState(state, priorState)) {
        rows.push({ ...base, before: state, action: "update", taskId: current.id });
      } else {
        issue("An earlier Planner write has an uncertain outcome. Check the destination before retrying.");
      }
    } else if (
      previous &&
      Date.parse(task.sourceUpdated) < Date.parse(previous.sourceUpdated!) &&
      !sameState(desired, state)
    ) {
      issue("This snapshot predates the last applied Jira version.", "skipped");
    } else if (!previous) {
      if (sameKey.length) issue("A task already has this Jira key without an established sync mapping.");
      else rows.push({ ...base, action: "create" });
    } else if (
      !current ||
      sameKey.some((item) => item.id !== current.id) ||
      (!sameState(priorState, state) && !sameState(desired, state))
    ) {
      issue("The mapped Planner task was edited, deleted, or duplicated. Review it before applying.");
    } else if (sameState(state, desired)) {
      rows.push({ ...base, action: "unchanged", taskId: current.id, before: state });
    } else {
      rows.push({ ...base, action: "update", taskId: current.id, before: state });
    }
  }
  return rows;
}

export const actionable = (row: { action: string }): boolean =>
  ["create", "update", "recover", "checklistCreate", "checklistUpdate", "checklistRecover"].includes(row.action);
