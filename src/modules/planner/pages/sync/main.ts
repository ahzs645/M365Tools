/**
 * Jira to Planner Premium sync workspace (src/modules/planner/pages/sync/index.html).
 *
 * Opened from the Planner side panel with `?tab=<Planner tab id>` and, after a
 * side-panel review, `&review=<review id>`. Every sync request goes to the
 * background as a `{ module: "planner", action: "plannerSync:…" }` envelope.
 * The MCP bridge is the shared one: this page shows its state and can start or
 * stop it; MCP access and reviewed writes are set in Settings → MCP bridge.
 */
import { formatError } from "../../../../core/errors.ts";
import type { M365Settings } from "../../../../core/featureFlags.ts";
import type { McpBridgeState, ShellMessage } from "../../../../core/messages.ts";
import { sendToBackground } from "../../../../shared/chrome.ts";
import { plannerMessage, type PlannerSyncAction } from "../../protocol.ts";
import { actionable } from "../../sync/core.ts";
import type { DateRow } from "../../sync/dates.ts";
import { fromJiraCsv } from "../../sync/jira-csv.ts";
import type { LabelCandidate, LabelDefinition, LabelRow } from "../../sync/labels.ts";
import type { ExclusionSummary, JiraSource, PreviewRow } from "../../sync/types.ts";
import type { SyncTarget } from "../../sync/worker.ts";

type Reply<T> = { ok: true; data: T } | { ok: false; error?: string } | undefined;
type Mode = "cards" | "labels" | "dates";

interface Preview {
  previewId: string;
  planId: string;
  source: JiraSource;
  exclusions?: ExclusionSummary;
  rows: Array<PreviewRow | LabelRow | DateRow>;
  definitions?: LabelDefinition[];
  overflow?: LabelCandidate[];
  totalValues?: number;
  slotCount?: number;
}

interface ApplyResult {
  planId: string;
  rows: Array<{ key?: string; labelId?: string; result: string; message?: string }>;
}

const parameters = new URL(location.href).searchParams;
const tabId = Number(parameters.get("tab"));
const popupReviewId = parameters.get("review");
const $ = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
const input = (id: string) => $<HTMLInputElement>(id);
const button = (id: string) => $<HTMLButtonElement>(id);
const status = $("status");
const table = $<HTMLTableElement>("results");
const body = table.tBodies[0];
input("time-zone").value = Intl.DateTimeFormat().resolvedOptions().timeZone;
let currentPreview: Preview | undefined;
let mode: Mode = "cards";
let remainingLabels: LabelDefinition[] = [];
let loadedSnapshot: unknown;
let busy = false;

async function send<T>(action: string, options: Record<string, unknown> = {}): Promise<T> {
  const result = await sendToBackground<Reply<T>>(plannerMessage(("plannerSync:" + action) as PlannerSyncAction, options));
  if (!result?.ok) throw new Error((result && !result.ok && result.error) || "The Planner extension did not respond.");
  return result.data;
}

async function shell<T>(message: ShellMessage): Promise<T> {
  const result = await sendToBackground<Reply<T>>(message);
  if (!result?.ok) throw new Error((result && !result.ok && result.error) || "M365 Tools did not respond.");
  return result.data;
}

const selection = () => [...body.querySelectorAll<HTMLInputElement>("input:checked")].map((node) => node.value);
function toggleApply() {
  const count = selection().length;
  button("apply").disabled = busy || !count || count > 10 || (mode === "labels" && remainingLabels.length > 0);
  button("prepare-labels").disabled = busy || !remainingLabels.length;
}

function run(action: () => Promise<void>) {
  return async () => {
    if (busy) return;
    try {
      busy = true;
      toggleApply();
      await action();
    } catch (error) {
      status.textContent = formatError(error);
    } finally {
      busy = false;
      toggleApply();
    }
  };
}

function startRow(row: { action: string; issueId: string; key: string }, canApply: boolean) {
  const line = body.insertRow();
  if (row.action === "unchanged") {
    line.dataset.unchanged = "";
    line.hidden = !input("show-unchanged").checked;
  }
  const first = line.insertCell();
  if (canApply) {
    const box = document.createElement("input");
    box.type = "checkbox";
    box.value = row.issueId;
    box.setAttribute("aria-label", "Apply " + row.key);
    box.addEventListener("change", toggleApply);
    first.append(box);
  }
  line.insertCell().textContent = row.key;
  return line;
}

function showCurrent(cell: HTMLElement, current: string) {
  const before = document.createElement("small");
  before.className = "before";
  before.textContent = "Currently " + current;
  cell.append(before);
}

function noteText(html: string | undefined) {
  // Parsed in an inert <template>: nothing runs or loads; only text is read back.
  const template = document.createElement("template");
  template.innerHTML = (html ?? "").replace(/<br\s*\/?>/gi, "\n");
  return [...template.content.childNodes]
    .map((node) => node.textContent)
    .join("\n")
    .trim();
}

function exclusionResult(cell: HTMLElement, row: { reason?: string; existingCards?: PreviewRow["existingCards"] }) {
  cell.textContent = `Excluded · ${row.reason}`;
  for (const card of row.existingCards ?? []) {
    const detail = document.createElement("small");
    detail.className = "before";
    detail.textContent = card.bucket ? `Already in Planner · ${card.bucket}` : "Already in Planner";
    cell.append(detail);
  }
}

function render(rows: PreviewRow[]) {
  body.replaceChildren();
  for (const row of rows) {
    const line = startRow(row, actionable(row));
    const title = line.insertCell();
    title.textContent = row.desired.title;
    const bucket = line.insertCell();
    if (row.action === "excluded") {
      bucket.textContent = row.kind === "checklist" ? "Checklist" : "—";
      exclusionResult(line.insertCell(), row);
      continue;
    }
    bucket.textContent =
      row.kind === "checklist" ? "Checklist · " + (row.desired.complete ? "checked" : "open") : (row.desired.bucket ?? "");
    if (row.before) {
      if (row.before.title !== row.desired.title) showCurrent(title, row.before.title);
      if (row.kind === "checklist" && row.before.complete !== row.desired.complete) {
        showCurrent(bucket, row.before.complete ? "checked" : "open");
      }
      if (row.kind !== "checklist" && row.before.bucket !== row.desired.bucket)
        showCurrent(bucket, row.before.bucket ?? "unassigned");
    }
    if (row.kind !== "checklist") {
      const info = document.createElement("details");
      const label = document.createElement("summary");
      const changed = row.before && row.before.notes !== row.desired.notes;
      label.textContent = changed ? "Compare notes" : "Jira task notes";
      const content = document.createElement("div");
      content.className = "notes";
      content.textContent = (changed ? "Proposed\n" : "") + (noteText(row.desired.notes) || "No notes");
      info.append(label);
      if (changed) {
        const before = document.createElement("div");
        before.className = "notes before";
        before.textContent = "Current\n" + (noteText(row.before!.notes) || "No notes");
        info.append(before);
      }
      info.append(content);
      title.append(info);
    }
    line.insertCell().textContent = row.action + (row.reason ? " · " + row.reason : "");
  }
  table.hidden = false;
}

function listItems(id: string, items: string[]) {
  $(id).replaceChildren(
    ...items.map((text) => {
      const item = document.createElement("li");
      item.textContent = text;
      return item;
    })
  );
}

function renderLabels(preview: Preview) {
  const overflow = preview.overflow ?? [];
  $("label-review").hidden = false;
  $("label-summary").textContent = `${preview.totalValues} source values and ${preview.slotCount} Planner label slots.`;
  $("label-overflow").hidden = !overflow.length;
  listItems(
    "overflow-labels",
    overflow.map((item) => `${item.name} (${item.count} cards) · ${item.reason}`)
  );
  body.replaceChildren();
  for (const row of preview.rows as LabelRow[]) {
    const line = startRow(row, row.action === "update");
    line.insertCell().textContent = row.title;
    line.insertCell().textContent = row.labels?.join(", ") || "—";
    const changes = [
      row.add?.length ? "Add " + row.add.map((item) => item.name).join(", ") : "",
      row.remove?.length ? "Remove " + row.remove.map((item) => item.name).join(", ") : ""
    ];
    const result = line.insertCell();
    if (row.action === "excluded") exclusionResult(result, row);
    else result.textContent = ("reason" in row && row.reason) || changes.filter(Boolean).join(" · ") || "Unchanged";
  }
  updateSlotList();
  table.hidden = false;
}

function renderDates(rows: DateRow[]) {
  body.replaceChildren();
  for (const row of rows) {
    const line = startRow(row, row.action === "update");
    line.insertCell().textContent = row.title;
    const date = line.insertCell();
    date.textContent = `Start ${row.desired.start ?? "—"} · Finish ${row.desired.finish ?? "—"}`;
    if (row.before && row.action === "update") {
      showCurrent(date, `Start ${row.before.start ?? "—"} · Finish ${row.before.finish ?? "—"}`);
    }
    const result = line.insertCell();
    if (row.action === "excluded") exclusionResult(result, row);
    else result.textContent = row.reason || row.action;
  }
  table.hidden = false;
}

function updateSlotList() {
  $("label-slots").hidden = !remainingLabels.length;
  listItems(
    "new-labels",
    remainingLabels.map((row) => row.name)
  );
}

// ---------------------------------------------------------------------------
// Shared MCP bridge
// ---------------------------------------------------------------------------

async function bridgeSummary(): Promise<{ text: string; writes: boolean }> {
  const [state, settings] = await Promise.all([
    shell<McpBridgeState>({ module: "shell", action: "mcpState" }),
    shell<M365Settings>({ module: "shell", action: "getSettings" })
  ]);
  const access = settings.mcp.planner;
  const writes = access.enabled && access.allowWrites;
  const parts = ["MCP bridge is " + state.mode + "."];
  if (!access.enabled) parts.push("Planner MCP access is off.");
  else parts.push(writes ? "Planner allows reviewed writes." : "Planner is read only.");
  if (state.mode === "off" && state.error) parts.push(state.error);
  return { text: parts.join(" "), writes };
}

async function refreshBridge() {
  try {
    $("bridge-state").textContent = (await bridgeSummary()).text;
  } catch (error) {
    $("bridge-state").textContent = formatError(error);
  }
}

let windowId: number | undefined;
void chrome.windows
  .getCurrent()
  .then((current) => (windowId = current.id))
  .catch(() => undefined);

$("open-settings").addEventListener("click", () => {
  const openTab = () => void chrome.tabs.create({ url: chrome.runtime.getURL("sidepanel.html?view=settings") });
  // sidePanel.open must run inside the click (user gesture), so the window ID is looked up beforehand.
  if (windowId === undefined || !chrome.sidePanel?.open) return openTab();
  chrome.sidePanel.open({ windowId }).catch(openTab);
});

chrome.runtime.onMessage.addListener((message: unknown) => {
  const value = message as { module?: unknown; action?: unknown } | undefined;
  if (value?.module === "shell" && value.action === "settingsChanged") void refreshBridge();
});
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible") void refreshBridge();
});

// ---------------------------------------------------------------------------
// Actions
// ---------------------------------------------------------------------------

button("connect").addEventListener(
  "click",
  run(async () => {
    if (!Number.isInteger(tabId) || tabId <= 0)
      throw new Error("Open the import workspace from the M365 Tools side panel on the destination Planner Premium plan.");
    const bound = await send<SyncTarget>("connect", { tabId });
    $("target").textContent = bound.title || bound.planId;
    status.textContent = "Connected. Wait for Planner to load, then preview the Jira export.";
  })
);
button("start").addEventListener(
  "click",
  run(async () => {
    await shell<McpBridgeState>({ module: "shell", action: "mcpStart" });
    const { text, writes } = await bridgeSummary();
    $("bridge-state").textContent = text;
    status.textContent = "MCP bridge " + (writes ? "allows reviewed writes." : "is read only.");
  })
);
button("stop").addEventListener(
  "click",
  run(async () => {
    await shell<McpBridgeState>({ module: "shell", action: "mcpStop" });
    await refreshBridge();
    status.textContent = "MCP bridge stopped.";
  })
);
button("check-buckets").addEventListener(
  "click",
  run(async () => {
    const result = await send<{ missing: string[] }>("buckets", { includeOriginal: input("original").checked, apply: false });
    status.textContent = result.missing.length
      ? "Missing buckets: " + result.missing.join(", ") + "."
      : "All preset buckets are present.";
  })
);
button("add-buckets").addEventListener(
  "click",
  run(async () => {
    const result = await send<{ created: string[]; remaining: string[] }>("buckets", {
      includeOriginal: input("original").checked,
      apply: true
    });
    status.textContent = result.created.length + " buckets added. " + result.remaining.length + " missing.";
  })
);
input("file").addEventListener("change", () => {
  loadedSnapshot = undefined;
  $("loaded-export").hidden = true;
  $("csv-settings").hidden = !input("file").files?.[0]?.name.toLowerCase().endsWith(".csv");
  remainingLabels = [];
  body.replaceChildren();
  table.hidden = true;
  $("unchanged-control").hidden = true;
  $("label-review").hidden = true;
  toggleApply();
});
input("show-unchanged").addEventListener("change", () => {
  for (const row of body.querySelectorAll<HTMLElement>("[data-unchanged]")) row.hidden = !input("show-unchanged").checked;
});
async function selectedSnapshot(): Promise<unknown> {
  const file = input("file").files?.[0];
  if (!file && loadedSnapshot) return loadedSnapshot;
  if (!file || file.size > 5_000_000) throw new Error("Choose a Jira export file under 5 MB.");
  const text = await file.text();
  return file.name.toLowerCase().endsWith(".csv")
    ? fromJiraCsv(text, input("origin").value.trim(), input("project-id").value.trim(), input("time-zone").value.trim())
    : JSON.parse(text);
}
async function preview(nextMode: Mode) {
  const actions = { cards: "preview", labels: "previewLabels", dates: "previewDates" };
  renderPreview(await send<Preview>(actions[nextMode], { snapshot: await selectedSnapshot() }), nextMode);
}

function renderPreview(result: Preview, nextMode: Mode) {
  currentPreview = result;
  mode = nextMode;
  remainingLabels = currentPreview.definitions ?? [];
  input("origin").value = currentPreview.source.origin;
  input("project-id").value = currentPreview.source.projectId;
  $("change-column").textContent = { cards: "Bucket", labels: "Planner labels", dates: "Planned dates" }[mode];
  $("label-review").hidden = mode !== "labels";
  if (mode === "labels") renderLabels(currentPreview);
  else if (mode === "dates") renderDates(currentPreview.rows as DateRow[]);
  else render(currentPreview.rows as PreviewRow[]);
  const changes = currentPreview.rows.filter(actionable).length;
  const unchanged = currentPreview.rows.filter((row) => row.action === "unchanged").length;
  const skipped = currentPreview.rows.filter((row) => row.action === "skipped").length;
  const excluded = currentPreview.exclusions ?? { count: 0, existingCards: 0 };
  const review = currentPreview.rows.length - changes - unchanged - skipped - excluded.count;
  $("unchanged-control").hidden = !unchanged;
  const counts = [`${changes} changes ready to apply`, `${unchanged} unchanged`, `${review} to review`];
  if (skipped) counts.push(`${skipped} skipped`);
  if (excluded.count) counts.push(`${excluded.count} excluded`);
  if (excluded.existingCards) counts.push(`${excluded.existingCards} excluded cards already in Planner`);
  status.textContent = counts.join(" · ");
}
button("preview").addEventListener(
  "click",
  run(() => preview("cards"))
);
button("preview-labels").addEventListener(
  "click",
  run(() => preview("labels"))
);
button("preview-dates").addEventListener(
  "click",
  run(() => preview("dates"))
);
button("prepare-labels").addEventListener(
  "click",
  run(async () => {
    const result = await send<ApplyResult>("applyLabels", {
      previewId: currentPreview?.previewId,
      labelIds: remainingLabels.slice(0, 10).map((row) => row.labelId)
    });
    remainingLabels = remainingLabels.filter((row) => !result.rows.some((item) => item.labelId === row.labelId));
    updateSlotList();
    status.textContent = `${result.rows.length} label slots prepared. ${remainingLabels.length} remaining.`;
  })
);
button("apply").addEventListener(
  "click",
  run(async () => {
    const actions = { cards: "apply", labels: "applyLabels", dates: "applyDates" };
    const result = await send<ApplyResult>(actions[mode], { previewId: currentPreview?.previewId, issueIds: selection() });
    for (const item of result.rows) {
      const line = [...body.rows].find((row) => row.cells[1].textContent === item.key);
      if (!line) continue;
      line.cells[0].replaceChildren();
      line.cells[4].textContent = item.result + (item.message ? " · " + item.message : "");
    }
    status.textContent = result.rows.filter((row) => row.result !== "needs review").length + " verified changes.";
  })
);
void run(async () => {
  const state = await send<{ target?: SyncTarget }>("state");
  $("target").textContent = state.target?.title ?? "";
  await refreshBridge();
  if (popupReviewId) {
    const review = await send<{ fileName: string; snapshot: unknown; preview: Preview }>("resumePopupReview", {
      reviewId: popupReviewId,
      tabId
    });
    loadedSnapshot = review.snapshot;
    $("loaded-export").textContent = "Loaded export · " + (review.fileName || "Jira export");
    $("loaded-export").hidden = false;
    renderPreview(review.preview, "cards");
  }
})();
