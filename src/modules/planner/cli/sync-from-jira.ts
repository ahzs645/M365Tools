/**
 * Sync a Jira project into the connected Planner Premium plan through two MCP
 * servers: the Jira bridge (`<jira-repo>/bridge/server.mjs`) as the source and
 * the M365 Tools MCP server (src/mcp/server.ts, Planner tools only) as the
 * destination.
 *
 *   npm run sync:jira -- --jira-origin https://jira.example.com --project DEMO --plan-id <guid> [--apply]
 *
 * Start the M365 Tools MCP bridge in Chrome (Settings → MCP bridge) with
 * Planner MCP access on, and "Allow reviewed writes" for --apply.
 */
import { parseArgs } from "node:util";
import { fileURLToPath } from "node:url";
import { resolve } from "node:path";
import { writeFile } from "node:fs/promises";
import { setTimeout as delay } from "node:timers/promises";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { actionable, format, guid, parseExport } from "../sync/core.ts";
import type { ExclusionSummary, JiraExportTask, JiraSource, PreviewRow } from "../sync/types.ts";
import type { LabelCandidate, LabelDefinition, LabelRow } from "../sync/labels.ts";

const { values: args } = parseArgs({
  options: {
    // Default: a `confluence` checkout next to this repository, as before.
    "jira-repo": { type: "string", default: fileURLToPath(new URL("../../../../../confluence/", import.meta.url)) },
    "jira-origin": { type: "string" },
    project: { type: "string" },
    "plan-id": { type: "string" },
    issues: { type: "string" },
    snapshot: { type: "string" },
    apply: { type: "boolean" },
    "max-writes": { type: "string", default: "10" },
    "all-project-issues": { type: "boolean" },
    "combined-labels": { type: "boolean" },
    cycles: { type: "string", default: "1" },
    "interval-seconds": { type: "string", default: "60" }
  }
});
const maxWrites = Number(args["max-writes"]);
const cycles = Number(args.cycles);
const interval = Number(args["interval-seconds"]);
if (
  !args["jira-origin"] ||
  !/^[A-Z][A-Z0-9_]*$/.test(args.project ?? "") ||
  !guid.test(args["plan-id"] ?? "") ||
  !Number.isInteger(maxWrites) ||
  maxWrites < 1 ||
  maxWrites > 3000
) {
  throw new Error("Supply --jira-origin, --project and --plan-id. Set --max-writes between 1 and 3000 when needed.");
}
if (
  !Number.isInteger(cycles) ||
  cycles < 1 ||
  cycles > 10 ||
  !Number.isInteger(interval) ||
  interval < 5 ||
  interval > 3600 ||
  (cycles > 1 && args.snapshot)
) {
  throw new Error("Use one to ten cycles with an interval of 5–3600 seconds. Save a snapshot in single-cycle mode.");
}
const planIdArg = args["plan-id"]!;
const issues = args.issues
  ?.split(",")
  .map((key) => key.trim())
  .filter(Boolean);

/** Calls one MCP tool and returns its structured result. */
type CallTool = <T>(name: string, input?: Record<string, unknown>) => Promise<T>;

async function open(path: string, client: Client, extraArgs: string[] = []): Promise<CallTool> {
  await client.connect(
    new StdioClientTransport({
      command: process.execPath,
      args: [path, ...extraArgs],
      env: process.env as Record<string, string>
    })
  );
  return async <T>(name: string, input: Record<string, unknown> = {}) => {
    const result = await client.callTool({ name, arguments: input });
    if (result.isError) {
      const [first] = result.content as Array<{ text?: string }>;
      throw new Error(first?.text || "The connected app returned an error.");
    }
    return result.structuredContent as T;
  };
}

interface SyncPreview {
  previewId: string;
  planId: string;
  source: JiraSource;
  exclusions: ExclusionSummary;
  rows: PreviewRow[];
}

interface LabelPreview {
  previewId: string;
  planId: string;
  exclusions: ExclusionSummary;
  definitions: LabelDefinition[];
  overflow: LabelCandidate[];
  rows: LabelRow[];
}

interface ApplyResult {
  planId: string;
  rows: Array<{ result: string }>;
}

interface JiraPage {
  format: string;
  source: JiraSource;
  tasks: JiraExportTask[];
  nextPageToken?: string;
}

async function syncLabels(planner: CallTool, snapshot: unknown, expectedPlan: string, maxChanges: number) {
  const preview = await planner<LabelPreview>("planner_preview_combined_labels", { snapshot });
  if (preview.planId !== expectedPlan) throw new Error("The Planner connection changed before label preview.");
  const issueIds = preview.rows.filter((row) => row.action === "update").map((row) => row.issueId);
  const labelIds = preview.definitions.map((row) => row.labelId);
  const conflicts = preview.rows.filter((row) => row.action === "conflict");
  const summary = {
    slotsToName: labelIds.length,
    cardsToUpdate: issueIds.length,
    conflicts: conflicts.length,
    excluded: preview.exclusions.count,
    notesOnlyValues: preview.overflow.map((item) => item.name)
  };
  if (!args.apply) return { summary, preview };
  if (conflicts.length || labelIds.length + issueIds.length > maxChanges) {
    console.log(JSON.stringify({ summary, preview }, null, 2));
    throw new Error("Review the label conflicts or increase the approved write limit before applying labels.");
  }
  const rows: ApplyResult["rows"] = [];
  for (const [key, ids] of [
    ["labelIds", labelIds],
    ["issueIds", issueIds]
  ] as const) {
    for (let index = 0; index < ids.length; index += 10) {
      const result = await planner<ApplyResult>("planner_apply_combined_labels", {
        previewId: preview.previewId,
        [key]: ids.slice(index, index + 10)
      });
      if (result.planId !== expectedPlan) throw new Error("The Planner connection changed during label sync.");
      rows.push(...result.rows);
      if (result.rows.some((row) => row.result === "needs review")) {
        console.log(JSON.stringify({ summary, rows }, null, 2));
        throw new Error("Planner reported a label change that requires review.");
      }
    }
  }
  return { summary, rows };
}

async function syncOnce(jira: CallTool, planner: CallTool) {
  const target = await planner<{ planId: string }>("planner_get_sync_plan");
  if (target.planId !== planIdArg.toLowerCase()) throw new Error("The connected Planner plan does not match --plan-id.");
  const tasks: JiraExportTask[] = [];
  const cursors = new Set<string>();
  let source: JiraSource | undefined;
  let nextPageToken: string | undefined;
  do {
    const page = await jira<JiraPage>("jira_export_planner_sync", {
      projectKey: args.project,
      issues,
      nextPageToken,
      allProjectIssues: args["all-project-issues"] === true
    });
    if (
      page.format !== format ||
      page.source.origin !== args["jira-origin"] ||
      page.source.projectKey !== args.project ||
      (source && source.projectId !== page.source.projectId)
    )
      throw new Error("The Jira source does not match the requested site and project.");
    source = page.source;
    tasks.push(...page.tasks);
    nextPageToken = page.nextPageToken;
    if (nextPageToken && cursors.has(nextPageToken)) throw new Error("Jira repeated a results page.");
    if (nextPageToken) cursors.add(nextPageToken);
  } while (nextPageToken);
  const snapshot = { format, source, tasks };
  parseExport(snapshot);
  if (!tasks.length || (issues && issues.some((key) => !tasks.some((task) => task.key === key)))) {
    throw new Error("Jira did not return the requested issue set.");
  }
  if (args.snapshot) await writeFile(args.snapshot, JSON.stringify(snapshot, null, 2) + "\n", { mode: 0o600, flag: "wx" });
  let preview = await planner<SyncPreview>("planner_preview_jira_sync", { snapshot });
  if (preview.planId !== target.planId) throw new Error("The Planner connection changed after export.");
  const candidates = preview.rows.filter(actionable);
  const summary = {
    planId: target.planId,
    source: preview.source,
    total: preview.rows.length,
    changes: candidates.length,
    deferred: preview.rows.filter((row) => row.action === "deferred").length,
    unchanged: preview.rows.filter((row) => row.action === "unchanged").length,
    skipped: preview.rows.filter((row) => row.action === "skipped").length,
    excluded: preview.exclusions.count,
    excludedCardsAlreadyInPlanner: preview.exclusions.existingCards,
    conflicts: preview.rows.filter((row) => row.action === "conflict").length
  };
  if (!args.apply) {
    const labels = args["combined-labels"] ? await syncLabels(planner, snapshot, target.planId, maxWrites) : undefined;
    console.log(JSON.stringify({ summary, preview, labels }, null, 2));
  } else {
    if (summary.conflicts || candidates.length + summary.deferred > maxWrites) {
      console.log(JSON.stringify({ summary, preview }, null, 2));
      throw new Error("Review conflicts or the size of this run before applying changes.");
    }
    const rows: ApplyResult["rows"] = [];
    for (let phase = 0; phase < 3; phase++) {
      const pending = preview.rows.filter(actionable);
      if (preview.rows.some((row) => row.action === "conflict") || rows.length + pending.length > maxWrites) {
        throw new Error("The next stage exceeded the approved write limit or contains conflicts.");
      }
      for (let index = 0; index < pending.length; index += 10) {
        const result = await planner<ApplyResult>("planner_apply_jira_sync", {
          previewId: preview.previewId,
          issueIds: pending.slice(index, index + 10).map((row) => row.issueId)
        });
        rows.push(...result.rows);
        if (result.rows.some((row) => row.result === "needs review")) {
          console.log(JSON.stringify({ summary, rows }, null, 2));
          throw new Error("Planner reported a change that requires review.");
        }
        if (pending.length > 10 && (rows.length % 50 === 0 || index + 10 >= pending.length)) {
          console.error(`Verified ${rows.length} Planner writes.`);
        }
      }
      if (!preview.rows.some((row) => row.action === "deferred")) break;
      if (!pending.length) throw new Error("Some Jira parents still need to be linked before their subtasks can sync.");
      preview = await planner<SyncPreview>("planner_preview_jira_sync", { snapshot });
    }
    const labels = args["combined-labels"]
      ? await syncLabels(planner, snapshot, target.planId, maxWrites - rows.length)
      : undefined;
    console.log(JSON.stringify({ summary, rows, labels }, null, 2));
  }
}

const jiraClient = new Client({ name: "jira-planner-sync-source", version: "1.0.0" });
const plannerClient = new Client({ name: "jira-planner-sync-destination", version: "1.0.0" });
try {
  const jira = await open(resolve(args["jira-repo"]!, "bridge/server.mjs"), jiraClient);
  // The unified M365 Tools MCP server, limited to the Planner tools (same tool names as before).
  const planner = await open(fileURLToPath(new URL("../../../mcp/server.ts", import.meta.url)), plannerClient, [
    "--modules",
    "planner"
  ]);
  for (let cycle = 1; cycle <= cycles; cycle++) {
    if (cycles > 1) console.error(`Sync cycle ${cycle} of ${cycles}.`);
    await syncOnce(jira, planner);
    if (cycles > 1) console.error(`Sync cycle ${cycle} complete.`);
    if (cycle < cycles) await delay(interval * 1000);
  }
} finally {
  await Promise.allSettled([jiraClient.close(), plannerClient.close()]);
}
