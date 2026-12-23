import type { McpToolHandler } from "../../../background/types.ts";
import { pageUrl } from "../../../shared/chrome.ts";
import {
  authorityPositions, groupKey, groupsOf, orderGroups, searchProfiles, type DirectoryFilters, type GroupField, type SearchField
} from "../pages/org/directory.ts";
import { exportFilename, isExportKind } from "../pages/org/downloads.ts";
import { getSnapshot, readSnapshot } from "../pages/org/snapshot.ts";
import { directoryProfile } from "./profile.ts";
import { orgStatus, refreshStaleGraph, startOrgSync } from "./sync.ts";

type Input = Record<string, unknown>;
type DownloadReceipt = { id: number } | { error: string };
const pendingDownloads = new Map<string, (receipt: DownloadReceipt) => void>();

function text(value: unknown): string | undefined {
  return typeof value === "string" ? groupKey(value) : undefined;
}

function filters(input: Input): DirectoryFilters {
  const field = input.field;
  return {
    query: text(input.query),
    field: ["all", "title", "department", "company", "person"].includes(String(field)) ? field as SearchField : undefined,
    title: text(input.title), department: text(input.department), company: text(input.company), enabledMembers: input.enabledMembers === true
  };
}

function page<T>(items: T[], input: Input) {
  const offset = Number.isSafeInteger(input.offset) && Number(input.offset) > 0 ? Number(input.offset) : 0;
  const limit = Number.isSafeInteger(input.limit) && Number(input.limit) > 0 ? Math.min(Number(input.limit), 100) : 25;
  return { items: items.slice(offset, offset + limit), total: items.length, nextOffset: offset + limit < items.length ? offset + limit : null };
}

async function directory(input: Input) {
  const id = typeof input.snapshotId === "string" ? input.snapshotId : undefined;
  const data = await readSnapshot(id);
  if (!data) throw new Error(id ? "The directory snapshot changed. Start again without a snapshot ID." : "Open Org explorer and connect Microsoft Graph or import a directory CSV first.");
  // Page continuations stay on the active snapshot. Start any stale refresh on a fresh search.
  if (!id) await refreshStaleGraph(data.snapshot);
  return data;
}

export function recordOrgDownload(requestId: unknown, id: unknown, error: unknown): void {
  if (typeof requestId !== "string") return;
  const complete = pendingDownloads.get(requestId);
  if (!complete) return;
  if (typeof id === "number") complete({ id });
  else complete({ error: typeof error === "string" && error ? error : "The browser could not download the directory." });
}

export const orgMcpHandlers: Record<string, McpToolHandler> = {
  teams_org_status: () => orgStatus(),

  teams_org_profile: input => directoryProfile(input.person, input.snapshotId),

  async teams_org_refresh() {
    return { sync: await startOrgSync() };
  },

  async teams_org_search(input) {
    const { profiles, snapshot } = await directory(input);
    const matches = searchProfiles(profiles, filters(input));
    const view = typeof input.view === "string" ? input.view : "positions";
    const field: GroupField = view === "companies" ? "company" : view === "departments" ? "department" : "title";
    const output = view === "people" ? page(matches, input) : page(groupsOf(matches, field).sort(orderGroups), input);
    return { snapshot, matchingAccounts: matches.length, ...output };
  },

  async teams_org_compare(input) {
    const { snapshot, profiles } = await directory(input);
    const matches = searchProfiles(profiles, { query: text(input.query), field: "title", enabledMembers: input.enabledMembers === true });
    const companies = groupsOf(profiles, "company").filter(company => company.key).sort(orderGroups);
    const requested = Array.isArray(input.companies) ? new Set(input.companies.map(text).filter(Boolean)) : undefined;
    const selected = requested ? companies.filter(company => requested.has(company.key)) : companies.slice(0, 8);
    if (requested && selected.length !== requested.size) throw new Error("Choose company names returned by teams_org_search with view set to companies.");
    const positions = authorityPositions(matches, new Set(selected.map(company => company.key)))
      .filter(position => input.sharedOnly !== true || position.companies.size > 1);
    const result = page(positions, input);
    const items = result.items.map(position => ({
      title: position.title, total: position.total, companyCount: position.companies.size,
      counts: selected.map(company => ({ company: company.label, count: position.companies.get(company.key) ?? 0 }))
    }));
    return { snapshot, companies: selected.map(company => company.label), availableCompanies: companies.length, ...result, items };
  },

  async teams_org_download(input) {
    const kind = input.kind ?? "accounts";
    if (!isExportKind(kind)) throw new Error("Choose accounts, positions, or authority-positions.");
    const snapshot = await getSnapshot();
    if (!snapshot) throw new Error("Load a directory before downloading it.");
    const requestId = crypto.randomUUID();
    let timer: ReturnType<typeof setTimeout> | undefined;
    const receipt = new Promise<DownloadReceipt | null>(resolve => {
      pendingDownloads.set(requestId, resolve);
      timer = setTimeout(() => resolve(null), 20_000);
    });
    try {
      const tab = await chrome.tabs.create({
        active: false, url: pageUrl("teams", "org", { download: kind, snapshot: snapshot.id, receipt: requestId })
      });
      const result = await receipt;
      if (result && "error" in result) throw new Error(result.error);
      return { status: result ? "started" : "queued", downloadId: result?.id, tabId: tab.id, filename: exportFilename(kind, snapshot), snapshot };
    } finally {
      clearTimeout(timer);
      pendingDownloads.delete(requestId);
    }
  }
};
