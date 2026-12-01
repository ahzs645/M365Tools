import { plainTitle } from "./core.ts";
import { importExclusion } from "./exclusions.ts";
import { calendarDate } from "./preset.ts";
import type { JiraExportTask, PlannerBoard, PlannerTask, SyncRecords } from "./types.ts";

export interface PlannerDates {
  start: string | null;
  finish: string | null;
}

export type DateAction = "update" | "unchanged" | "conflict" | "skipped" | "excluded";

export interface DateRow {
  issueId: string;
  key: string;
  title: string;
  taskId?: string;
  before?: PlannerDates;
  jira: PlannerDates;
  desired: PlannerDates;
  action: DateAction;
  reason?: string;
  exclusion?: string;
}

function dateOnly(value: unknown): string | null {
  const date = calendarDate(value);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return null;
  const parsed = new Date(date);
  return Number.isFinite(parsed.getTime()) && parsed.toISOString().slice(0, 10) === date ? date : null;
}

export function plannerDates(task: Pick<PlannerTask, "start" | "finish">): PlannerDates {
  return { start: dateOnly(task.start), finish: dateOnly(task.finish) };
}

export function sameDates(a: PlannerDates, b: PlannerDates | undefined): boolean {
  return a.start === b!.start && a.finish === b!.finish;
}

export function datePreview(tasks: JiraExportTask[], board: PlannerBoard, records: SyncRecords): DateRow[] {
  const current = new Map(board.tasks.map((task) => [task.id.toLowerCase(), task]));
  return tasks
    .filter((task) => !task.subtask)
    .map((task): DateRow => {
      const record = records[task.issueId];
      const live = record?.taskId && current.get(record.taskId.toLowerCase());
      const before = live ? plannerDates(live) : undefined;
      const jira = { start: dateOnly(task.plannedStart), finish: dateOnly(task.plannedDue) };
      const desired = { start: jira.start ?? before?.start ?? null, finish: jira.finish ?? before?.finish ?? null };
      const row = { issueId: task.issueId, key: task.key, title: plainTitle(task.title), taskId: live ? live.id : undefined, before, jira, desired };
      const stop = (reason: string, action: DateAction = "conflict"): DateRow => ({ ...row, action, reason });
      const exclusion = importExclusion(task);
      if (exclusion) return { ...stop(exclusion.reason, "excluded"), exclusion: exclusion.code };
      if ((task.plannedStart && !jira.start) || (task.plannedDue && !jira.finish)) return stop("A Jira planned date is invalid.");
      if (!jira.start && !jira.finish) return stop("Jira has no planned dates for this card.", "skipped");
      if (!live || live.parentId || record!.pending) return stop("Finish syncing the parent card first.");
      if (jira.start && jira.finish && jira.start > jira.finish) return stop("The Jira start falls after the finish.");
      if (Date.parse(task.sourceUpdated) < Date.parse(record!.sourceUpdated!))
        return stop("This snapshot predates the last applied Jira version.", "skipped");
      return { ...row, action: sameDates(before!, desired) ? "unchanged" : "update" };
    });
}
