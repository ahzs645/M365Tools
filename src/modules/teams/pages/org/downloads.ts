import { authorityPositions, groupsOf, orderGroups, type Profile } from "./directory.ts";
import type { Snapshot } from "./snapshot.ts";

export const exportKinds = ["accounts", "positions", "authority-positions"] as const;
export type ExportKind = (typeof exportKinds)[number];
export const isExportKind = (value: unknown): value is ExportKind => exportKinds.some(kind => kind === value);

function csvRow(values: (string | number | boolean)[]): string {
  return values.map(value => {
    if (typeof value !== "string") return String(value);
    const safe = /^[\s]*[=+@-]|^[\t\r\n]/u.test(value) ? `'${value}` : value;
    return /[",\r\n]/.test(safe) ? `"${safe.replaceAll('"', '""')}"` : safe;
  }).join(",") + "\r\n";
}

function* rows(kind: ExportKind, profiles: Profile[]): Generator<(string | number | boolean)[]> {
  if (kind === "accounts") {
    yield ["Display name", "Email", "User principal name", "Job title", "Department", "Office", "Company name", "User type", "Account enabled"];
    for (const profile of profiles) {
      yield [profile.name, profile.email, profile.principalName, profile.title, profile.department, profile.office, profile.company, profile.userType, profile.enabled ?? ""];
    }
  } else if (kind === "positions") {
    yield ["Job title", "Accounts"];
    for (const position of groupsOf(profiles, "title").sort(orderGroups)) yield [position.label, position.count];
  } else {
    yield ["Job title", "Company name", "Accounts", "Companies with this job title"];
    const companies = new Map(groupsOf(profiles, "company").map(company => [company.key, company.label]));
    for (const position of authorityPositions(profiles)) {
      for (const [company, total] of position.companies) yield [position.title, companies.get(company) ?? company, total, position.companies.size];
    }
  }
}

export function exportFilename(kind: ExportKind, snapshot: Snapshot): string {
  return `org-${kind}-${snapshot.savedAt.slice(0, 10)}.csv`;
}

export async function downloadDirectory(kind: ExportKind, snapshot: Snapshot, profiles: Profile[]): Promise<number> {
  const chunks = ["\ufeff"];
  let lines: string[] = [];
  for (const row of rows(kind, profiles)) {
    lines.push(csvRow(row));
    if (lines.length === 2_000) {
      chunks.push(lines.join(""));
      lines = [];
    }
  }
  chunks.push(lines.join(""));
  const url = URL.createObjectURL(new Blob(chunks, { type: "text/csv;charset=utf-8" }));
  try {
    const id = await chrome.downloads.download({ url, filename: exportFilename(kind, snapshot), saveAs: false, conflictAction: "uniquify" });
    const check = (change: chrome.downloads.DownloadDelta) => {
      if (change.id === id && (change.state?.current === "complete" || change.state?.current === "interrupted")) release();
    };
    const release = () => {
      chrome.downloads.onChanged.removeListener(check);
      URL.revokeObjectURL(url);
    };
    chrome.downloads.onChanged.addListener(check);
    void chrome.downloads.search({ id }).then(([item]) => { if (!item || item.state !== "in_progress") release(); }, release);
    return id;
  } catch (error) {
    URL.revokeObjectURL(url);
    throw error;
  }
}
