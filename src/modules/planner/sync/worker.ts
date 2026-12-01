/**
 * Jira ⇄ Planner Premium sync, background half.
 *
 * Binds one Planner Premium tab (opened with `?plannerJiraSync=<id>`) and
 * talks to it through `globalThis.plannerJiraSync`, which the Planner page
 * script defines in the MAIN world. Previews and journals live in
 * chrome.storage.session / chrome.storage.local under the original keys.
 *
 * The shell owns the runtime message listener and the native port: this file
 * exports {@link handleSyncMessage} for `plannerSync:*` envelopes and the
 * per-tool functions used by ../mcp/handlers.ts.
 */
import { formatError } from "../../../core/errors.ts";
import type { ModuleMessage } from "../../../core/messages.ts";
import { NOT_HANDLED } from "../../../background/types.ts";
import { isFromExtensionPage } from "../../../shared/chrome.ts";
import {
  actionable,
  checklistState,
  parseExport,
  plainTitle,
  planId,
  previewRows,
  sameState,
  sourceKey,
  taskState
} from "./core.ts";
import { datePreview, plannerDates, sameDates, type DateRow, type PlannerDates } from "./dates.ts";
import { summarizeExclusions } from "./exclusions.ts";
import { fromJiraCsv } from "./jira-csv.ts";
import { planCombinedLabels, type LabelBindings, type LabelChangeRow, type LabelPlan, type LabelTask } from "./labels.ts";
import { leadershipView } from "./leadership.ts";
import { presetBuckets, transformedBuckets } from "./preset.ts";
import { summarizeImport } from "./review-summary.ts";
import type {
  JiraExport,
  JiraSource,
  LabelInventory,
  ParsedExport,
  PlannerBoard,
  PlannerChecklistItem,
  PlannerTask,
  PreviewRow,
  SyncRecords,
  SyncState
} from "./types.ts";

export const SYNC_PAGE = "src/modules/planner/pages/sync/index.html";
export const LEADERSHIP_PAGE = "src/modules/planner/pages/leadership/index.html";
export const SIDE_PANEL_PAGE = "sidepanel.html";

const stateKey = "jira-planner-sync-target";
const previewKey = "jira-planner-sync-preview";
const labelPreviewKey = "jira-planner-label-preview";
const datePreviewKey = "jira-planner-date-preview";
const popupReviewKey = "jira-planner-popup-review";

/** The Planner Premium tab bound for sync. */
export interface SyncTarget {
  tabId: number;
  planId: string;
  syncId: string;
  url?: string;
  title?: string;
}

/** Operations understood by `globalThis.plannerJiraSync` (plannerBrowserExport). */
export type PlannerOperation =
  | { type: "read" }
  | { type: "readTask"; taskId: string }
  | { type: "readChecklists" }
  | { type: "readLabels" }
  | { type: "nameLabel"; labelId: string; name: string }
  | { type: "addLabel"; taskId: string; labelId: string }
  | { type: "removeLabel"; associationId: string }
  | { type: "createChecklist" | "updateChecklist"; checklistId?: string; parentId: string; title: string; complete: boolean }
  | { type: "removeLegacyTask"; taskId: string }
  | { type: "renameLegacyTask"; taskId: string; title: string }
  | { type: "scheduleTask"; taskId: string; start: string | null; finish: string | null }
  | { type: "createBucket"; name: string }
  | { type: "createTask"; title: string; bucketId: string; notes: string; issueUrl: string }
  | { type: "updateTask"; taskId: string; title: string; bucketId: string; notes: string };

/** What a `read` returns. */
type ReadBoard = PlannerBoard & { planId: string; checklists: PlannerChecklistItem[] };

interface Journal {
  sourceId: string;
  records: SyncRecords;
  pendingBuckets: Record<string, boolean>;
  labelBindings?: LabelBindings;
  labelVersions?: Record<string, string>;
}

interface SavedPreview {
  id: string;
  syncId: string;
  exported: ParsedExport;
  rows: PreviewRow[];
}

interface SavedDatePreview {
  id: string;
  syncId: string;
  source: JiraSource;
  rows: DateRow[];
}

interface SavedLabelPreview {
  id: string;
  syncId: string;
  source: JiraSource;
  tasks: LabelTask[];
  review: LabelPlan;
}

interface SavedPopupReview {
  id: string;
  syncId: string;
  snapshot: unknown;
  fileName: string;
}

type PageResult = { ok: true; data: unknown } | { ok: false; error?: string };

const session = () => chrome.storage.session;
const local = () => chrome.storage.local;

async function read<T>(storage: chrome.storage.StorageArea, key: string): Promise<T | undefined> {
  return (await storage.get(key))[key] as T | undefined;
}

async function target(): Promise<SyncTarget> {
  const current = await read<SyncTarget>(session(), stateKey);
  if (!current) throw new Error("Connect a destination Planner Premium tab first.");
  const tab = await chrome.tabs.get(current.tabId).catch(() => undefined);
  if (
    !tab?.url ||
    planId(tab.url) !== current.planId ||
    new URL(tab.url).searchParams.get("plannerJiraSync") !== current.syncId ||
    (tab.pendingUrl && planId(tab.pendingUrl) !== current.planId)
  )
    throw new Error("The connected Planner tab changed or closed.");
  return current;
}

async function callPlanner<T>(bound: SyncTarget, operation: PlannerOperation): Promise<T> {
  const [execution] = await chrome.scripting.executeScript({
    target: { tabId: bound.tabId },
    world: "MAIN",
    args: [bound.syncId, operation] as [string, PlannerOperation],
    // Serialized into the page: must not reference anything outside its own body.
    func: async (syncId: string, request: PlannerOperation): Promise<PageResult> => {
      const page = globalThis as unknown as {
        plannerJiraSync?: (syncId: string, request: PlannerOperation) => Promise<unknown>;
      };
      try {
        if (!page.plannerJiraSync) throw new Error("The Planner sync tab is still loading.");
        return { ok: true, data: await page.plannerJiraSync(syncId, request) };
      } catch (error) {
        return { ok: false, error: (error as { message?: string } | null)?.message };
      }
    }
  });
  const result = execution?.result as PageResult | undefined;
  if (!result?.ok) throw new Error((result as { error?: string } | undefined)?.error || "The bound Planner tab did not respond.");
  return result.data as T;
}

const readBoard = (bound: SyncTarget) => callPlanner<ReadBoard>(bound, { type: "read" });
const readTask = (bound: SyncTarget, taskId: string) => callPlanner<PlannerTask>(bound, { type: "readTask", taskId });

async function connect(tabId: number): Promise<SyncTarget> {
  const tab = await chrome.tabs.get(tabId);
  const id = planId(tab.url);
  if (!id) throw new Error("Start from the destination Planner Premium plan.");
  const old = await read<SyncTarget>(session(), stateKey);
  if (old?.planId === id) {
    const current = await target().catch(() => undefined);
    if (current) return current;
  }
  const syncId = crypto.randomUUID();
  const url = new URL(tab.url!);
  url.searchParams.delete("plannerJiraExport");
  url.searchParams.set("plannerJiraSync", syncId);
  const opened = await chrome.tabs.create({ url: url.href, active: false, windowId: tab.windowId });
  const bound: SyncTarget = { tabId: opened.id!, planId: id, syncId, url: tab.url, title: tab.title };
  await session().set({ [stateKey]: bound });
  await session().remove([previewKey, labelPreviewKey, datePreviewKey, popupReviewKey]);
  return bound;
}

function journalKey(plan: { planId: string }): string {
  return "jira-planner-sync-journal:" + plan.planId;
}

async function journal(plan: SyncTarget, source: JiraSource): Promise<Journal> {
  const key = journalKey(plan);
  const sourceId = sourceKey(source);
  const data = (await read<Journal>(local(), key)) ?? { sourceId, records: {}, pendingBuckets: {} };
  if (data.sourceId !== sourceId) throw new Error("This Planner plan is already linked to a different Jira project.");
  return data;
}

export async function preview(snapshot: unknown, expectedSyncId?: string) {
  const bound = await target();
  if (expectedSyncId && bound.syncId !== expectedSyncId) throw new Error("The connected Planner plan changed.");
  const exported = parseExport(snapshot);
  const [board, data] = await Promise.all([readBoard(bound), journal(bound, exported.source)]);
  const rows = previewRows(exported, board, data.records);
  const id = crypto.randomUUID();
  await session().set({ [previewKey]: { id, syncId: bound.syncId, exported, rows } satisfies SavedPreview });
  return { previewId: id, planId: bound.planId, source: exported.source, exclusions: summarizeExclusions(rows), rows };
}

export function previewCsv(csv: string, origin: string, projectId: string, timeZone?: string) {
  return preview(fromJiraCsv(csv, origin, projectId, timeZone));
}

async function readReadyBoard(bound: SyncTarget): Promise<ReadBoard> {
  for (let attempt = 0; attempt < 12; attempt++) {
    if ((await read<SyncTarget>(session(), stateKey))?.syncId !== bound.syncId)
      throw new Error("The connected Planner plan changed.");
    const tab = await chrome.tabs.get(bound.tabId).catch(() => undefined);
    if (
      !tab ||
      (tab.pendingUrl && planId(tab.pendingUrl) !== bound.planId) ||
      (tab.url && tab.url !== "about:blank" && planId(tab.url) !== bound.planId)
    ) {
      throw new Error("The connected Planner tab changed or closed.");
    }
    try {
      if (!tab.url || new URL(tab.url).searchParams.get("plannerJiraSync") !== bound.syncId) {
        throw new Error("The Planner sync tab is still loading.");
      }
      return await readBoard(bound);
    } catch (error) {
      if (
        attempt === 11 ||
        !/still loading|has not opened the task session|bound Planner tab did not respond/.test(formatError(error))
      )
        throw error;
      await new Promise((resolve) => setTimeout(resolve, 750));
    }
  }
  // Unreachable: the last attempt either returns or throws.
  throw new Error("The Planner sync tab is still loading.");
}

async function popupPreview(tabId: number, snapshot: unknown, fileName: unknown) {
  const exported = parseExport(snapshot);
  const bound = await connect(tabId);
  const [board, data] = await Promise.all([readReadyBoard(bound), journal(bound, exported.source)]);
  if ((await target()).syncId !== bound.syncId) throw new Error("The connected Planner plan changed. Open the popup again.");
  const id = crypto.randomUUID();
  await session().set({
    [popupReviewKey]: {
      id,
      syncId: bound.syncId,
      snapshot,
      fileName: String(fileName ?? "").slice(0, 200)
    } satisfies SavedPopupReview
  });
  return { reviewId: id, planId: bound.planId, summary: summarizeImport(previewRows(exported, board, data.records)) };
}

async function resumePopupReview(id: unknown, tabId: number) {
  const bound = await target();
  const tab = await chrome.tabs.get(tabId);
  const saved = await read<SavedPopupReview>(session(), popupReviewKey);
  if (planId(tab.url) !== bound.planId || !saved || saved.id !== id || saved.syncId !== bound.syncId) {
    throw new Error("Open the Jira export again for this Planner plan.");
  }
  return { fileName: saved.fileName, snapshot: saved.snapshot, preview: await preview(saved.snapshot, bound.syncId) };
}

export async function readLeadership() {
  const bound = await read<SyncTarget>(session(), stateKey);
  if (!bound) throw new Error("Connect a destination Planner Premium tab first.");
  const board = await readReadyBoard(bound);
  return { planId: bound.planId, title: bound.title, url: bound.url, ...leadershipView(board) };
}

export async function previewDates(input: unknown) {
  const bound = await target();
  const { source } = parseExport(input);
  // parseExport validated the snapshot.
  const snapshot = input as JiraExport;
  const [board, data] = await Promise.all([readBoard(bound), journal(bound, source)]);
  const rows = datePreview(snapshot.tasks, board, data.records);
  const id = crypto.randomUUID();
  await session().set({ [datePreviewKey]: { id, syncId: bound.syncId, source, rows } satisfies SavedDatePreview });
  return { previewId: id, planId: bound.planId, source, exclusions: summarizeExclusions(rows), rows };
}

interface DateApplyRow {
  key: string;
  taskId?: string;
  jira: PlannerDates;
  before?: PlannerDates;
  actual?: PlannerDates;
  result: "verified" | "needs review";
  message?: string;
}

export async function applyDates(previewId: unknown, issueIds: unknown) {
  if (!Array.isArray(issueIds) || !issueIds.length || issueIds.length > 10 || new Set(issueIds).size !== issueIds.length) {
    throw new Error("Select one to ten distinct cards from the planned date preview.");
  }
  const bound = await target();
  return navigator.locks.request(journalKey(bound), async () => {
    const review = await read<SavedDatePreview>(session(), datePreviewKey);
    if (!review || review.id !== previewId || review.syncId !== bound.syncId)
      throw new Error("Generate a new date preview for this connected plan.");
    const selected = review.rows.filter((row) => row.action === "update" && issueIds.includes(row.issueId));
    if (selected.length !== issueIds.length) throw new Error("Choose cards with reviewed date changes.");
    const data = await journal(bound, review.source);
    const rows: DateApplyRow[] = [];
    for (const row of selected) {
      const { jira, key } = row;
      // Update rows always carry the linked task.
      const taskId = row.taskId!;
      try {
        const current = await readTask(bound, taskId);
        if (
          data.records[row.issueId]?.taskId?.toLowerCase() !== taskId.toLowerCase() ||
          current.parentId ||
          !sameDates(plannerDates(current), row.before)
        )
          throw new Error("The mapped card or dates changed. Generate a new preview.");
        await callPlanner(bound, { type: "scheduleTask", taskId, ...jira });
        const saved = plannerDates(await readTask(bound, taskId));
        const exact = (!jira.start || saved.start === jira.start) && (!jira.finish || saved.finish === jira.finish);
        rows.push({
          key,
          taskId,
          jira,
          before: row.before,
          actual: saved,
          result: exact ? "verified" : "needs review",
          ...(!exact && { message: "Planner saved a schedule that differs from the requested Jira dates." })
        });
      } catch (error) {
        rows.push({ key, taskId, jira, result: "needs review", message: formatError(error) });
      }
    }
    return { planId: bound.planId, rows };
  });
}

export async function previewLabels(input: unknown) {
  const bound = await target();
  const { source } = parseExport(input);
  const snapshot = input as JiraExport;
  const tasks: LabelTask[] = snapshot.tasks
    .filter((task) => !task.subtask)
    .map(({ issueId, key, title, emr, category, labels, sourceUpdated }) => ({
      issueId,
      key,
      title: plainTitle(title),
      emr,
      category,
      labels,
      sourceUpdated
    }));
  const review = await labelReview(bound, source, tasks);
  const id = crypto.randomUUID();
  await session().set({ [labelPreviewKey]: { id, syncId: bound.syncId, source, tasks, review } satisfies SavedLabelPreview });
  return { previewId: id, planId: bound.planId, source, exclusions: summarizeExclusions(review.rows), ...review };
}

async function labelReview(bound: SyncTarget, source: JiraSource, tasks: LabelTask[]): Promise<LabelPlan> {
  const [inventory, board, data] = await Promise.all([
    callPlanner<LabelInventory>(bound, { type: "readLabels" }),
    readBoard(bound),
    journal(bound, source)
  ]);
  const live = new Set(board.tasks.filter((task) => !task.parentId).map((task) => task.id.toLowerCase()));
  const records = Object.fromEntries(
    tasks.flatMap((task) => {
      const record = data.records[task.issueId];
      if (!record?.taskId || !live.has(record.taskId.toLowerCase())) return [];
      return [[task.issueId, record]];
    })
  );
  return planCombinedLabels(tasks, inventory, records, data.labelBindings);
}

export async function applyLabels(previewId: unknown, labelIds: unknown, issueIds: unknown) {
  const selectedIds = labelIds ?? issueIds;
  if (
    (labelIds && issueIds) ||
    !Array.isArray(selectedIds) ||
    !selectedIds.length ||
    selectedIds.length > 10 ||
    new Set(selectedIds).size !== selectedIds.length
  )
    throw new Error("Select one to ten distinct label slots or cards from the preview.");
  const bound = await target();
  return navigator.locks.request(journalKey(bound), async () => {
    const saved = await read<SavedLabelPreview>(session(), labelPreviewKey);
    if (!saved || saved.id !== previewId || saved.syncId !== bound.syncId)
      throw new Error("Generate a new label preview for this connected plan.");
    const readLabels = () => callPlanner<LabelInventory>(bound, { type: "readLabels" });
    let inventory = await readLabels();
    if (labelIds) {
      // `selectedIds` is `labelIds` here and was checked to be an array.
      const ids = labelIds as unknown[];
      const selected = saved.review.definitions.filter((row) => ids.includes(row.labelId));
      if (selected.length !== ids.length) throw new Error("Choose only label slots from the reviewed preview.");
      const rows: Array<{ labelId: string; name: string; result: "named" }> = [];
      for (const row of selected) {
        const slot = inventory.labels.find((slot) => slot.id === row.labelId);
        if (
          !slot ||
          (slot.text?.trim() && slot.text !== row.name) ||
          inventory.labels.some(
            (label) => label.id !== row.labelId && label.text?.trim().toLowerCase() === row.name.toLowerCase()
          )
        ) {
          throw new Error("The label definitions changed. Generate a new preview.");
        }
        if (slot.text !== row.name) await callPlanner(bound, { type: "nameLabel", ...row });
        rows.push({ ...row, result: "named" });
      }
      inventory = await readLabels();
      if (rows.some((row) => !inventory.labels.some((label) => label.id === row.labelId && label.text === row.name))) {
        throw new Error("Planner did not verify the named slots. Generate a new preview.");
      }
      return { planId: bound.planId, rows };
    }
    const ids = issueIds as unknown[];
    const selected = saved.review.rows.filter(
      (row): row is LabelChangeRow => row.action === "update" && ids.includes(row.issueId)
    );
    if (selected.length !== ids.length) throw new Error("Choose cards with reviewed label changes.");
    const data = await journal(bound, saved.source);
    data.labelBindings ??= {};
    data.labelVersions ??= {};
    const labelBindings = data.labelBindings;
    const labelVersions = data.labelVersions;
    const tasks = new Map(saved.tasks.map((task) => [task.issueId, task]));
    const sameLabel = (left: string, right: string) => left.toLowerCase() === right.toLowerCase();
    const rows: Array<
      | { key: string; taskId: string; labels: string[]; added: number; removed: number; result: "verified" }
      | { key: string; result: "needs review"; message: string }
    > = [];
    for (const row of selected) {
      try {
        // Every reviewed row comes from the saved tasks.
        const task = tasks.get(row.issueId)!;
        const record = data.records[row.issueId];
        if (
          record?.taskId !== row.taskId ||
          Date.parse(task.sourceUpdated!) < Date.parse(record.sourceUpdated!) ||
          Date.parse(task.sourceUpdated!) < Date.parse(labelVersions[row.issueId])
        ) {
          throw new Error("The mapped task or source version changed. Generate a new preview.");
        }
        const live = await readTask(bound, row.taskId);
        if (live.parentId) throw new Error("The mapped task is no longer a parent card.");
        const owned = (labelBindings[row.issueId] ??= {});
        const findAssociation = (labelId: string) =>
          inventory.associations.find((item) => sameLabel(item.taskId, row.taskId) && sameLabel(item.labelId, labelId));
        if (row.add.some((item) => !inventory.labels.some((label) => label.id === item.labelId && label.text === item.name))) {
          throw new Error("Prepare the reviewed label slots before attaching labels.");
        }
        if (
          row.remove.some((item) => {
            const association = findAssociation(item.labelId);
            return (
              association &&
              (association.id !== item.associationId ||
                owned[item.labelId.toLowerCase()] !== item.associationId ||
                !inventory.labels.some((label) => sameLabel(label.id, item.labelId) && label.text === item.name))
            );
          })
        )
          throw new Error("A label association changed. Generate a new preview.");
        const added = row.add.filter((item) => !findAssociation(item.labelId));
        for (const item of added) await callPlanner(bound, { type: "addLabel", taskId: row.taskId, labelId: item.labelId });
        const removed = row.remove.filter((item) => findAssociation(item.labelId));
        for (const item of removed) await callPlanner(bound, { type: "removeLabel", associationId: item.associationId });
        inventory = await readLabels();
        if (row.add.some((item) => !findAssociation(item.labelId)) || row.remove.some((item) => findAssociation(item.labelId))) {
          throw new Error("Planner did not verify the card labels.");
        }
        for (const item of added) owned[item.labelId.toLowerCase()] = findAssociation(item.labelId)!.id;
        for (const item of row.remove) delete owned[item.labelId.toLowerCase()];
        labelVersions[row.issueId] = task.sourceUpdated!;
        await local().set({ [journalKey(bound)]: data });
        rows.push({
          key: row.key,
          taskId: row.taskId,
          labels: row.labels,
          added: added.length,
          removed: removed.length,
          result: "verified"
        });
      } catch (error) {
        inventory = await readLabels();
        rows.push({ key: row.key, result: "needs review", message: formatError(error) });
      }
    }
    return { planId: bound.planId, rows };
  });
}

type ApplyRow =
  | { key: string; checklistId: string; parentId: string; result: "created" | "updated" | "recovered" }
  | { key: string; taskId: string; result: "created" | "updated" | "recovered" }
  | { key: string; result: "needs review"; message: string };

export async function apply(previewId: unknown, issueIds: unknown) {
  const bound = await target();
  if (!Array.isArray(issueIds) || !issueIds.length || issueIds.length > 10 || new Set(issueIds).size !== issueIds.length) {
    throw new Error("Select one to ten distinct issues from the preview.");
  }
  return navigator.locks.request(journalKey(bound), async () => {
    const review = await read<SavedPreview>(session(), previewKey);
    if (!review || review.id !== previewId || review.syncId !== bound.syncId)
      throw new Error("Generate a new preview for this connected plan.");
    const selected = review.rows.filter((row) => issueIds.includes(row.issueId) && actionable(row));
    if (selected.length !== issueIds.length) throw new Error("Choose reviewed rows that have an available action.");
    const data = await journal(bound, review.exported.source);
    const save = () => local().set({ [journalKey(bound)]: data });
    const snapshot = () => readBoard(bound);
    let board = await snapshot();
    const rows: ApplyRow[] = [];
    for (const expected of selected) {
      try {
        if (expected.taskId) {
          const liveTask = await readTask(bound, expected.taskId);
          board.tasks = board.tasks.map((task) => (task.id === liveTask.id ? liveTask : task));
        }
        const current = previewRows(review.exported, board, data.records).find((row) => row.issueId === expected.issueId);
        if (
          !current ||
          current.action !== expected.action ||
          current.taskId !== expected.taskId ||
          current.checklistId !== expected.checklistId ||
          current.sourceUpdated !== expected.sourceUpdated ||
          !sameState(current.desired, expected.desired) ||
          ((current.before || expected.before) && !sameState(current.before, expected.before))
        ) {
          throw new Error("The destination changed. Generate a new preview.");
        }
        const { issueId, sourceUpdated, desired, action } = current;
        if (current.kind === "checklist") {
          const { legacyTaskId, legacyState } = current;
          let checklistId = current.checklistId;
          // Checklist rows always target a parent card.
          const parentId = desired.parentId!;
          if (action !== "checklistRecover") {
            const beforeIds = board.checklists
              .filter((item) => item.taskId.toLowerCase() === desired.parentId && item.name === desired.title)
              .map((item) => item.id.toLowerCase());
            data.records[issueId] = {
              kind: "checklist",
              checklistId,
              state: current.before,
              pending: desired,
              sourceUpdated,
              beforeIds,
              legacyTaskId,
              legacyState
            };
            await save();
            const updated = await callPlanner<{ id?: string }>(bound, {
              type: action === "checklistCreate" ? "createChecklist" : "updateChecklist",
              checklistId,
              parentId,
              title: desired.title,
              complete: desired.complete!
            });
            checklistId = checklistId ?? updated.id;
          }
          board.checklists = await callPlanner<PlannerChecklistItem[]>(bound, { type: "readChecklists" });
          const matching = board.checklists.filter(
            (item) =>
              (checklistId
                ? item.id.toLowerCase() === checklistId.toLowerCase()
                : !data.records[issueId].beforeIds!.includes(item.id.toLowerCase())) &&
              sameState(checklistState(item), desired)
          );
          if (matching.length !== 1) throw new Error("Planner did not verify the checklist item and its completion.");
          data.records[issueId] = {
            kind: "checklist",
            checklistId: matching[0].id,
            state: desired,
            sourceUpdated,
            legacyTaskId,
            legacyState
          };
          await save();
          rows.push({
            key: current.key,
            checklistId: matching[0].id,
            parentId,
            result: action === "checklistCreate" ? "created" : action === "checklistUpdate" ? "updated" : "recovered"
          });
          continue;
        }
        let taskId = current.taskId;
        if (action !== "recover") {
          let bucketId = board.buckets.find((bucket) => bucket.name === desired.bucket)?.id;
          const bucketKey = "name:" + desired.bucket;
          if (!bucketId) {
            if (data.pendingBuckets[bucketKey])
              throw new Error("An earlier bucket creation is unresolved. Check the plan and retry the preview.");
            data.pendingBuckets[bucketKey] = true;
            await save();
            await callPlanner(bound, { type: "createBucket", name: desired.bucket! });
            board = await snapshot();
            const created = board.buckets.filter((bucket) => bucket.name === desired.bucket);
            if (created.length !== 1) throw new Error("Planner did not verify a unique new bucket.");
            bucketId = created[0].id;
          }
          delete data.pendingBuckets[bucketKey];
          data.records[issueId] = { taskId, state: current.before, pending: desired, sourceUpdated };
          await save();
          if (action === "create") {
            const created = await callPlanner<{ id?: string }>(bound, {
              type: "createTask",
              title: desired.title,
              bucketId,
              notes: desired.notes!,
              issueUrl: current.issueUrl
            });
            taskId = created.id;
            if (taskId) {
              data.records[issueId].taskId = taskId;
              await save();
            }
          } else
            await callPlanner(bound, {
              type: "updateTask",
              taskId: taskId!,
              title: desired.title,
              bucketId,
              notes: desired.notes!
            });
        }
        let task: PlannerTask | undefined;
        if (taskId) task = await readTask(bound, taskId);
        else {
          board = await snapshot();
          const matches = board.tasks.filter((task) => sameState(taskState(task, board.buckets), desired));
          if (matches.length === 1) task = matches[0];
        }
        if (!task || !sameState(taskState(task, board.buckets), desired))
          throw new Error("Planner did not verify the task title, bucket and parent.");
        const verified = task;
        if (board.tasks.some((item) => item.id === verified.id))
          board.tasks = board.tasks.map((item) => (item.id === verified.id ? verified : item));
        else board.tasks.push(verified);
        data.records[issueId] = { taskId: verified.id, state: desired, sourceUpdated };
        await save();
        rows.push({
          key: current.key,
          taskId: verified.id,
          result: action === "create" ? "created" : action === "update" ? "updated" : "recovered"
        });
      } catch (error) {
        rows.push({ key: expected.key, result: "needs review", message: formatError(error) });
      }
    }
    return { planId: bound.planId, rows };
  });
}

interface LegacyRow {
  issueId: string;
  legacyTaskId: string;
  checklistId: string;
  parentId: string;
  title: string;
  newTitle?: string;
}

export async function cleanupLegacy(issueIds: unknown, confirm: unknown, rename = false) {
  const bound = await target();
  return navigator.locks.request(journalKey(bound), async () => {
    const data = await read<Journal>(local(), journalKey(bound));
    if (!data) return { planId: bound.planId, rows: [] };
    let board = await readBoard(bound);
    const eligible = (): LegacyRow[] =>
      Object.entries(data.records).flatMap(([issueId, record]) => {
        if (record.kind !== "checklist" || !record.legacyTaskId || record.pending) return [];
        const task = board.tasks.find((item) => item.id.toLowerCase() === record.legacyTaskId!.toLowerCase());
        const item = board.checklists.find((item) => item.id === record.checklistId);
        const parentId = record.state!.parentId!;
        if (
          !task ||
          !item ||
          !task.parentId ||
          task.parentId.toLowerCase() !== parentId ||
          board.tasks.some((item) => item.parentId?.toLowerCase() === task.id.toLowerCase()) ||
          board.checklists.some((item) => item.taskId.toLowerCase() === task.id.toLowerCase()) ||
          !sameState(checklistState(item), record.state) ||
          !sameState(taskState(task, board.buckets), record.legacyState)
        )
          return [];
        const newTitle = plainTitle(task.name);
        if (rename && (newTitle === task.name || newTitle !== record.state!.title)) return [];
        return [
          {
            issueId,
            legacyTaskId: task.id,
            checklistId: item.id,
            parentId,
            title: task.name,
            ...(rename ? { newTitle } : {})
          }
        ];
      });
    if (!confirm) return { planId: bound.planId, rows: eligible() };
    if (!Array.isArray(issueIds) || !issueIds.length || issueIds.length > 10 || new Set(issueIds).size !== issueIds.length) {
      throw new Error("Select one to ten verified legacy subtasks.");
    }
    const selected = eligible().filter((row) => issueIds.includes(row.issueId));
    if (selected.length !== issueIds.length) throw new Error("Some legacy subtasks or checklist copies changed. Preview again.");
    if (rename) {
      for (const row of selected) {
        await callPlanner(bound, { type: "renameLegacyTask", taskId: row.legacyTaskId, title: row.newTitle! });
        const saved = await readTask(bound, row.legacyTaskId);
        const record = data.records[row.issueId];
        const expected: SyncState = { ...record.legacyState!, title: row.newTitle! };
        if (!sameState(taskState(saved, board.buckets), expected)) throw new Error("Planner did not verify the legacy title.");
        record.legacyState = expected;
        await local().set({ [journalKey(bound)]: data });
      }
      return { planId: bound.planId, rows: selected.map((row) => ({ ...row, result: "renamed" })) };
    }
    const checklistBefore = new Map(board.checklists.map((item) => [item.id.toLowerCase(), checklistState(item)]));
    for (const row of selected) await callPlanner(bound, { type: "removeLegacyTask", taskId: row.legacyTaskId });
    board = await readBoard(bound);
    if (
      selected.some((row) => board.tasks.some((task) => task.id.toLowerCase() === row.legacyTaskId.toLowerCase())) ||
      board.checklists.length !== checklistBefore.size ||
      board.checklists.some((item) => !sameState(checklistState(item), checklistBefore.get(item.id.toLowerCase())))
    ) {
      throw new Error(
        "Planner did not verify that the selected legacy tasks were removed with all checklist items intact."
      );
    }
    return { planId: bound.planId, rows: selected.map((row) => ({ ...row, result: "removed" })) };
  });
}

export async function setupBuckets(includeOriginal: unknown, applyChanges: unknown) {
  const bound = await target();
  const names = includeOriginal ? presetBuckets : transformedBuckets;
  return navigator.locks.request(journalKey(bound), async () => {
    const board = await readBoard(bound);
    const present = new Set(board.buckets.map((bucket) => bucket.name.toLowerCase()));
    const conflicts = names.filter(
      (name) =>
        board.buckets.some((bucket) => bucket.name.toLowerCase() === name.toLowerCase() && bucket.name !== name) ||
        board.buckets.filter((bucket) => bucket.name === name).length > 1
    );
    if (conflicts.length)
      throw new Error("Resolve duplicate or differently capitalized bucket names: " + conflicts.join(", "));
    const missing = names.filter((name) => !present.has(name.toLowerCase()));
    if (!applyChanges) return { planId: bound.planId, missing };
    const journalId = journalKey(bound) + ":preset-buckets";
    const previous = await read<string>(local(), journalId);
    if (previous && missing.includes(previous))
      throw new Error("Planner has not verified the creation of " + previous + ". Check the plan before retrying.");
    const created: string[] = [];
    for (const name of missing.slice(0, 10)) {
      await local().set({ [journalId]: name });
      await callPlanner(bound, { type: "createBucket", name });
      created.push(name);
    }
    const saved = await readBoard(bound);
    if (created.some((name) => saved.buckets.filter((bucket) => bucket.name === name).length !== 1)) {
      throw new Error("Planner did not verify all newly created buckets.");
    }
    await local().remove(journalId);
    return { planId: bound.planId, created, remaining: missing.slice(10) };
  });
}

// ---------------------------------------------------------------------------
// Read-only MCP reads that only exist as tools
// ---------------------------------------------------------------------------

export async function getSyncPlan() {
  const { syncId, ...bound } = await target();
  const board = await readBoard({ ...bound, syncId });
  return { planId: bound.planId, title: bound.title, url: bound.url, buckets: board.buckets, taskCount: board.tasks.length };
}

export async function checklistInventory() {
  const bound = await target();
  const items = (await callPlanner<PlannerChecklistItem[]>(bound, { type: "readChecklists" })).map((item) => ({
    id: item.id,
    ...checklistState(item)
  }));
  return { planId: bound.planId, itemCount: items.length, checkedCount: items.filter((item) => item.complete).length, items };
}

export async function auditTitles() {
  const bound = await target();
  const board = await readBoard(bound);
  const prefixed = (name: string) => plainTitle(name) !== name.trim();
  return {
    planId: bound.planId,
    taskCount: board.tasks.length,
    checklistCount: board.checklists.length,
    prefixedTasks: board.tasks.filter((task) => prefixed(task.name)).map((task) => ({ id: task.id, title: task.name })),
    prefixedChecklistItems: board.checklists
      .filter((item) => prefixed(item.name))
      .map((item) => ({ id: item.id, title: item.name }))
  };
}

export async function labelInventory() {
  const bound = await target();
  const { labels, associations } = await callPlanner<LabelInventory>(bound, { type: "readLabels" });
  return { planId: bound.planId, labels, associationCount: associations.length };
}

// ---------------------------------------------------------------------------
// Extension messages
// ---------------------------------------------------------------------------

/** Actions the leadership page may send. */
const LEADERSHIP_ACTIONS = ["plannerSync:connect", "plannerSync:leadership"];

/**
 * Handles `{ module: "planner", action: "plannerSync:…" }` envelopes.
 *
 * - The sync workspace page may send every sync action.
 * - The side panel may send only `plannerSync:popupPreview`.
 * - The leadership page may send only `plannerSync:connect` and `plannerSync:leadership`.
 *
 * Other senders, and non-sync actions, get {@link NOT_HANDLED} (no reply), as
 * the original listener ignored them. Replies are `{ ok: true, data }` or
 * `{ ok: false, error }`.
 */
export function handleSyncMessage(
  message: ModuleMessage,
  sender: chrome.runtime.MessageSender
): Promise<unknown> | typeof NOT_HANDLED {
  const action = message?.action;
  if (typeof action !== "string" || !action.startsWith("plannerSync:")) return NOT_HANDLED;
  const workspace = isFromExtensionPage(sender, SYNC_PAGE);
  const popup = isFromExtensionPage(sender, SIDE_PANEL_PAGE) && action === "plannerSync:popupPreview";
  const leadership = isFromExtensionPage(sender, LEADERSHIP_PAGE) && LEADERSHIP_ACTIONS.includes(action);
  if (!workspace && !popup && !leadership) return NOT_HANDLED;
  return (async (): Promise<unknown> => {
    switch (action) {
      case "plannerSync:popupPreview":
        return popupPreview(message.tabId as number, message.snapshot, message.fileName);
      case "plannerSync:resumePopupReview":
        return resumePopupReview(message.reviewId, message.tabId as number);
      case "plannerSync:leadership":
        return readLeadership();
      case "plannerSync:connect":
        return connect(message.tabId as number);
      case "plannerSync:state":
        return { target: await read<SyncTarget>(session(), stateKey) };
      case "plannerSync:preview":
        return preview(message.snapshot);
      case "plannerSync:previewLabels":
        return previewLabels(message.snapshot);
      case "plannerSync:previewDates":
        return previewDates(message.snapshot);
      case "plannerSync:applyDates":
        return applyDates(message.previewId, message.issueIds);
      case "plannerSync:applyLabels":
        return applyLabels(message.previewId, message.labelIds, message.issueIds);
      case "plannerSync:apply":
        return apply(message.previewId, message.issueIds);
      case "plannerSync:buckets":
        return setupBuckets(message.includeOriginal, message.apply);
      default:
        throw new Error("Unknown Planner sync action.");
    }
  })().then(
    (data) => ({ ok: true, data }),
    (error: unknown) => ({ ok: false, error: formatError(error) })
  );
}
