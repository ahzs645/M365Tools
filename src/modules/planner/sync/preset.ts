import type { LooseJiraTask } from "./types.ts";

export const transformedBuckets = [
  "To Do",
  "Up Next",
  "In Progress",
  "Blocked",
  "Review and Assessment",
  "Paused",
  "Frozen",
  "Implementation",
  "Operational",
  "Meetings",
  "Done"
];
export const originalBuckets = [
  "For Review/Assessment",
  "Backlog (Needs Assignment)",
  "Up Next",
  "In Progress",
  "Paused - Zombie Bucket",
  "Blocked (Anything with a Barrier)",
  "Closed",
  "TEMPLATE - NO TOUCHY",
  "Meetings",
  "Moved to JIRA",
  "eca",
  "deleted"
];
export const presetBuckets = [...new Set([...transformedBuckets, ...originalBuckets])];
const normalized = (value: unknown) => String(value ?? "").trim().toLowerCase();

export function presetBucket(task: LooseJiraTask): string {
  const status = normalized(task.status);
  const category = normalized(task.category);
  const labels = Array.isArray(task.labels) ? task.labels.map(normalized) : [];
  if (task.complete === true || ["done", "closed", "completed"].includes(status)) return "Done";
  if (["paused", "frozen", "blocked", "review and assessment"].includes(status)) {
    // Always found: each of these statuses is a transformed bucket name.
    return transformedBuckets.find((bucket) => normalized(bucket) === status)!;
  }
  if (["for review/assessment", "for review and assessment"].includes(status)) return "Review and Assessment";
  if (labels.includes("up-next") || category === "up next") return "Up Next";
  if (labels.includes("paused")) return "Paused";
  if (["implementation", "operational", "meetings"].includes(category)) {
    return transformedBuckets.find((bucket) => normalized(bucket) === category)!;
  }
  if (status === "in progress") return "In Progress";
  return transformedBuckets.find((bucket) => normalized(bucket) === normalized(task.bucket)) ?? "To Do";
}

const escape = (value: unknown) =>
  String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
const list = (value: unknown) =>
  Array.isArray(value)
    ? value
        .filter((item): item is string => typeof item === "string")
        .join(", ")
        .slice(0, 1000)
    : "";
const string = (value: unknown) => (typeof value === "string" ? value.slice(0, 500) : "");
const months = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

export function calendarDate(value: unknown): string {
  const text = string(value);
  const iso = text.match(/^(\d{4}-\d{2}-\d{2})(?:T|$)/);
  if (iso) return iso[1];
  const jira = text.match(/^(\d{1,2})[/-]([A-Za-z]{3})[/-](\d{2}|\d{4})(?:\s|$)/);
  if (!jira) return text;
  const month = months.indexOf(jira[2].toLowerCase()) + 1;
  if (!month) return text;
  const year = Number(jira[3]) + (jira[3].length === 2 ? 2000 : 0);
  return year + "-" + String(month).padStart(2, "0") + "-" + jira[1].padStart(2, "0");
}

export const descriptionHeading = "<p><strong>Jira description</strong></p>";

export function presetNotes(task: LooseJiraTask): string {
  const lines: Array<[string, string]> = [
    ["Jira status", string(task.status)],
    ["Work category", string(task.category)],
    ["EMR", list(task.emr)],
    ["Priority", string(task.priority)],
    ["Planned start", calendarDate(task.plannedStart)],
    ["Planned due", calendarDate(task.plannedDue)],
    ["Actual finish", calendarDate(task.actualFinish)],
    ["Statement of work", list(task.statementOfWork)],
    ["Jira labels", list(task.labels)]
  ];
  const metadata =
    '<p>Jira: <a href="' +
    escape(task.issueUrl) +
    '">' +
    escape(task.key) +
    "</a></p>" +
    lines
      .filter(([, value]) => value)
      .map(([label, value]) => "<p>" + label + ": " + escape(value) + "</p>")
      .join("");
  const description = typeof task.description === "string" ? task.description.trim() : "";
  if (!description) return metadata;
  const available = 12000 - metadata.length - descriptionHeading.length - "<p></p>".length;
  const html = escape(description)
    .replaceAll("&#39;", "'")
    .replaceAll("&quot;", '"')
    .replace(/\r\n?|\n/g, "<br>");
  if (html.length <= available) return metadata + descriptionHeading + "<p>" + html + "</p>";
  const notice = "… See the linked Jira issue for the remaining description.";
  const fit = html.slice(0, Math.max(0, available - notice.length)).replace(/(?:&[#\w]*|<b?r?)$/, "");
  return metadata + descriptionHeading + "<p>" + fit + notice + "</p>";
}
