import { actionable } from "./core.ts";
import { summarizeExclusions } from "./exclusions.ts";
import type { ExclusionSummary, PreviewRow } from "./types.ts";

export interface ImportSummary {
  newCards: number;
  existingCards: number;
  checklistChanges: number;
  unchanged: number;
  needsReview: number;
  exclusions: ExclusionSummary;
  examples: Array<{ key: string; title: string; description: string }>;
}

export function summarizeImport(rows: PreviewRow[]): ImportSummary {
  const changes = rows.filter(actionable);
  const needsReview = rows.filter((row) => ["conflict", "deferred", "skipped"].includes(row.action));
  const excluded = rows.filter((row) => row.action === "excluded");
  const describe = (row: PreviewRow) => {
    if (row.reason) return row.reason;
    if (row.action === "create") return "Create Planner card";
    if (row.action === "checklistCreate") return "Add checklist item";
    if (row.action === "recover" || row.action === "checklistRecover") return "Verify earlier sync";
    const fields: string[] = [];
    if (row.before?.title !== row.desired.title) fields.push("title");
    if (row.kind === "checklist") {
      if (row.before?.complete !== row.desired.complete) fields.push("checked state");
    } else {
      if (row.before?.bucket !== row.desired.bucket) fields.push("bucket");
      if (row.before?.notes !== row.desired.notes) fields.push("notes");
    }
    return fields.length ? "Update " + fields.join(", ") : "Update Planner item";
  };
  return {
    newCards: changes.filter((row) => row.action === "create").length,
    existingCards: changes.filter((row) => row.kind !== "checklist" && row.action !== "create").length,
    checklistChanges: changes.filter((row) => row.kind === "checklist").length,
    unchanged: rows.filter((row) => row.action === "unchanged").length,
    needsReview: needsReview.length,
    exclusions: summarizeExclusions(rows),
    examples: [...changes.slice(0, 3), ...needsReview.slice(0, 3), ...excluded.slice(0, 2)].map((row) => ({
      key: row.key,
      title: row.desired.title,
      description: describe(row)
    }))
  };
}
