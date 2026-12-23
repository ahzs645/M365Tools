import { z } from "zod";
import { siteOfPage, siteRoot } from "../extraction.ts";

const maxOffset = 50_000;
export const searchSchema = z.strictObject({
  tabId: z.number().int().nonnegative(),
  query: z.string().trim().max(300).regex(/[\p{L}\p{N}]/u, "Enter at least one search keyword."),
  scope: z.enum(["site", "tenant"]).default("site"),
  siteUrl: z.url().max(2048).optional().describe("A SharePoint site address on the tab's host. Defaults to the site in the tab."),
  offset: z.number().int().min(0).max(maxOffset).default(0),
  pageSize: z.number().int().min(1).max(50).default(20)
}).refine(v => v.scope === "site" || !v.siteUrl, "Use siteUrl only with site scope.");

interface SearchCell { Key: string; Value: string | null }
interface SearchRow { Cells: SearchCell[] | { results: SearchCell[] } }
interface SearchReply {
  PrimaryQueryResult?: { RelevantResults?: { TotalRows?: number; Table?: { Rows?: SearchRow[] | { results: SearchRow[] } } } };
}

// The request runs in the selected tab with its existing SharePoint session.
async function fetchSearch(href: string) {
  try {
    if (new URL(href).origin !== location.origin) throw new Error("The selected SharePoint tab changed.");
    const response = await fetch(href, {
      credentials: "same-origin",
      mode: "same-origin",
      redirect: "error",
      headers: { Accept: "application/json;odata=nometadata" },
      signal: AbortSignal.timeout(20_000)
    });
    if (!response.ok) throw new Error(`SharePoint search returned HTTP ${response.status}. Check the sign-in and search permissions.`);
    return { payload: await response.json() as SearchReply | { d: { query: SearchReply } } };
  } catch (error) {
    return { error: error instanceof Error ? error.message : "SharePoint search could not be reached." };
  }
}

function odataString(value: string) {
  return `'${value.replaceAll("'", "''")}'`;
}

function normalizePath(url: URL) {
  return decodeURIComponent(url.pathname).replace(/\/+$/, "").toLowerCase();
}

function resultUrl(value: string, root: URL): URL | null {
  try {
    const url = new URL(value);
    if (!siteOfPage(value) || url.origin !== root.origin) return null;
    const path = normalizePath(url);
    const prefix = normalizePath(root);
    return path === prefix || path.startsWith(prefix + "/") ? url : null;
  } catch {
    return null;
  }
}

export async function searchContent(input: unknown) {
  const v = searchSchema.parse(input);
  const tab = await chrome.tabs.get(v.tabId);
  const tabSite = siteOfPage(tab.url);
  if (!tabSite || tab.pendingUrl) throw new Error("Select a signed-in SharePoint tab and retry.");

  const origin = new URL(tabSite).origin;
  const root = new URL(v.scope === "tenant" ? origin : v.siteUrl ? siteRoot(v.siteUrl) : tabSite);
  if (root.origin !== origin) throw new Error("Select a signed-in SharePoint tab on the same host as the requested site.");

  // Quote each keyword so user text cannot change the path restriction with KQL operators.
  const keywords = v.query.match(/[\p{L}\p{M}\p{N}]+(?:[.'’_-][\p{L}\p{M}\p{N}]+)*/gu)!;
  const query = `${keywords.map(word => `"${word}"`).join(" AND ")} AND Path:"${root.href}"`;
  const endpoint = new URL(root.href.replace(/\/$/, "") + "/_api/search/query");
  endpoint.search = new URLSearchParams({
    querytext: odataString(query),
    selectproperties: odataString("Title,Path,FileType,ContentClass,LastModifiedTime,ListId,ListItemId"),
    rowlimit: String(v.pageSize),
    startrow: String(v.offset),
    trimduplicates: "false"
  }).toString();

  const [frame] = await chrome.scripting.executeScript({
    target: { tabId: v.tabId, frameIds: [0] },
    world: "ISOLATED",
    func: fetchSearch,
    args: [endpoint.href]
  });
  if (frame?.result?.error) throw new Error(frame.result.error);
  const payload = frame?.result?.payload;
  const result = (payload && "d" in payload ? payload.d.query : payload)?.PrimaryQueryResult?.RelevantResults;
  const rawRows = result?.Table?.Rows;
  const rows = Array.isArray(rawRows) ? rawRows : rawRows?.results;
  if (!Array.isArray(rows)) throw new Error("SharePoint did not return search results. Check the selected tab and try again.");

  const matches = rows.flatMap(row => {
    const cells = Array.isArray(row.Cells) ? row.Cells : row.Cells?.results;
    if (!Array.isArray(cells)) return [];
    const properties = new Map(cells.map(cell => [cell.Key, cell.Value]));
    const url = resultUrl(properties.get("Path") ?? "", root);
    if (!url) return [];
    return [{
      url: url.href,
      title: properties.get("Title") || url.href,
      fileType: properties.get("FileType") || null,
      contentClass: properties.get("ContentClass") || null,
      modifiedAt: properties.get("LastModifiedTime") || null,
      listId: properties.get("ListId") || null,
      itemId: properties.get("ListItemId") || null
    }];
  });

  // Advance by the index's row count, including any rows filtered out above.
  const next = v.offset + rows.length;
  const total = result?.TotalRows ?? null;
  const hasMore = rows.length > 0 && (total === null ? rows.length === v.pageSize : next < total);
  return {
    scope: v.scope, scopeUrl: root.href, estimatedTotal: total, matches,
    nextOffset: hasMore && next <= maxOffset ? next : null,
    offsetLimitReached: hasMore && next > maxOffset
  };
}
