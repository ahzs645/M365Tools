import type { Exclusion, ExclusionSummary, ExistingCard, LooseJiraTask } from "./types.ts";

const normalize = (value: unknown) => (typeof value === "string" ? value.trim().toLowerCase() : "");
const meetings = new Set(["meeting", "meetings"]);

export function importExclusion(task: LooseJiraTask): Exclusion | undefined {
  const labels = Array.isArray(task.labels) ? task.labels.map(normalize) : [];
  if (labels.includes("exclude-from-planner")) {
    return { code: "exclusion-label", reason: "Jira label exclude-from-planner" };
  }
  if (meetings.has(normalize(task.category))) {
    return { code: "meeting-category", reason: "Jira Meetings category" };
  }
  if (labels.some((label) => meetings.has(label))) {
    return { code: "meeting-label", reason: "Jira meeting label" };
  }
}

export function summarizeExclusions(rows: ReadonlyArray<{ action: string; existingCards?: ExistingCard[] }>): ExclusionSummary {
  const excluded = rows.filter((row) => row.action === "excluded");
  const existingCards = new Set(excluded.flatMap((row) => (row.existingCards ?? []).map((card) => card.taskId.toLowerCase())));
  return { count: excluded.length, existingCards: existingCards.size };
}
