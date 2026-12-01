import { format } from "./core.ts";
import type { JiraExport, JiraExportTask } from "./types.ts";

function parseRows(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [],
    value = "",
    quoted = false;
  const content = text.replace(/^﻿/, "");
  for (let i = 0; i < content.length; i++) {
    const character = content[i];
    if (quoted) {
      if (character === '"' && content[i + 1] === '"') {
        value += '"';
        i++;
      } else if (character === '"') quoted = false;
      else value += character;
    } else if (character === '"' && value === "") quoted = true;
    else if (character === ",") {
      row.push(value);
      value = "";
    } else if (character === "\n" || character === "\r") {
      if (character === "\r" && content[i + 1] === "\n") i++;
      if (row.length || value) rows.push([...row, value]);
      row = [];
      value = "";
    } else value += character;
  }
  if (quoted) throw new Error("The Jira CSV has an unterminated quoted value.");
  if (row.length || value) rows.push([...row, value]);
  return rows;
}

const month = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
function date(text: string, formatter: Intl.DateTimeFormat | undefined, offsetMinutes: number | undefined): string {
  const jira = text.match(/^(\d{1,2})[/-]([A-Za-z]{3})[/-](\d{2}|\d{4})(?:[ ,]+(\d{1,2}):(\d{2})(?:\s*(AM|PM))?)?$/i);
  if (!jira) return text;
  const [, day, monthName, year, hours = "0", minutes = "0", period] = jira;
  const index = month.indexOf(monthName.toLowerCase());
  if (index < 0) return text;
  const hour = period ? (Number(hours) % 12) + (period.toUpperCase() === "PM" ? 12 : 0) : Number(hours);
  const local = Date.UTC(Number(year) + (year.length === 2 ? 2000 : 0), index, Number(day), hour, Number(minutes));
  if (offsetMinutes !== undefined) return new Date(local - offsetMinutes * 60000).toISOString();
  const wallTime = (timestamp: number) => {
    // `formatter` is always set when there is no fixed offset.
    const fields: Record<string, number> = Object.fromEntries(
      formatter!.formatToParts(timestamp).map(({ type, value }) => [type, Number(value)])
    );
    return Date.UTC(fields.year, fields.month - 1, fields.day, fields.hour, fields.minute);
  };
  let utc = local;
  for (let attempt = 0; attempt < 3; attempt++) utc += local - wallTime(utc);
  if (wallTime(utc) !== local) throw new Error("An Updated date does not exist in the selected Jira time zone.");
  if (wallTime(utc - 3600000) === local) utc -= 3600000;
  return new Date(utc).toISOString();
}

export function fromJiraCsv(
  text: string,
  origin: string,
  projectId: string,
  timeZone: string = Intl.DateTimeFormat().resolvedOptions().timeZone
): JiraExport {
  if (typeof text !== "string" || !text.trim() || text.length > 5_000_000) throw new Error("Choose a Jira CSV under 5 MB.");
  const site = new URL(origin);
  if (site.protocol !== "https:" || site.origin !== origin || !/^\d{1,30}$/.test(projectId ?? "")) {
    throw new Error("Enter the Jira site origin and numeric project ID for a CSV import.");
  }
  const fixed = timeZone.match(/^([+-])(0\d|1[0-4]):([0-5]\d)$/);
  const offsetMinutes = fixed ? (fixed[1] === "-" ? -1 : 1) * (Number(fixed[2]) * 60 + Number(fixed[3])) : undefined;
  const formatter = fixed
    ? undefined
    : new Intl.DateTimeFormat("en-CA", {
        timeZone,
        year: "numeric",
        month: "numeric",
        day: "numeric",
        hour: "numeric",
        minute: "numeric",
        hourCycle: "h23"
      });
  const [header, ...rows] = parseRows(text);
  const names = header?.map((value) => value.trim().toLowerCase()) ?? [];
  const columns = (key: string) => names.flatMap((name, index) => (name === key ? [index] : []));
  for (const required of ["issue key", "issue id", "issue type", "summary", "status", "updated"]) {
    if (!columns(required).length) throw new Error("Jira CSV must include " + required + ". Export all fields.");
  }
  const get = (row: string[], ...fields: string[]) =>
    fields.map((field) => row[columns(field)[0]]?.trim()).find(Boolean) ?? "";
  const getList = (row: string[], ...fields: string[]) =>
    fields.flatMap((field) =>
      columns(field).flatMap((index) =>
        String(row[index] ?? "")
          .split(",")
          .map((text) => text.trim())
          .filter(Boolean)
      )
    );
  const projectKeys = new Set<string>();
  const tasks = rows.map((row) => {
    const key = get(row, "issue key");
    const projectKey = key.replace(/-\d+$/, "");
    projectKeys.add(projectKey);
    if (
      (get(row, "project key") && get(row, "project key") !== projectKey) ||
      (get(row, "project id") && get(row, "project id") !== projectId)
    ) {
      throw new Error("The CSV row belongs to a different Jira project.");
    }
    const subtask = /sub[ -]?task/i.test(get(row, "issue type"));
    return {
      issueId: get(row, "issue id"),
      key,
      title: get(row, "summary"),
      status: get(row, "status"),
      subtask,
      parentReference: subtask ? get(row, "parent id", "parent", "parent key", "parent issue key") : "",
      bucket: "To Do",
      category: get(row, "category", "custom field (category)"),
      issueUrl: origin + "/browse/" + key,
      sourceUpdated: date(get(row, "updated"), formatter, offsetMinutes),
      labels: getList(row, "labels"),
      emr: getList(row, "custom field (emr)", "emr"),
      description: columns("description").length ? get(row, "description") : undefined,
      priority: get(row, "priority"),
      plannedStart: get(row, "custom field (start date)", "start date"),
      plannedDue: get(row, "due date"),
      actualFinish: get(row, "custom field (actual finish)", "actual finish"),
      statementOfWork: getList(row, "custom field (statement of work)", "statement of work")
    };
  });
  if (projectKeys.size !== 1) throw new Error("Export exactly one Jira project per CSV file.");
  const [projectKey] = projectKeys;
  const issueIds = new Map(tasks.map((task) => [task.key, task.issueId]));
  return {
    format,
    source: { origin, projectId, projectKey, projectName: get(rows[0], "project name") || projectKey },
    tasks: tasks.map(
      ({ parentReference, ...task }): JiraExportTask => ({
        ...task,
        parentIssueId: /^\d{1,30}$/.test(parentReference) ? parentReference : issueIds.get(parentReference)
      })
    )
  };
}
