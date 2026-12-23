import { catalogSchema, rowsSchema, folderFilesSchema, csv, siteOfPage, siteRoot, resolveFieldDefaults, savedPresets, projectRow, type Row, type Entry, type Page } from "./extraction.ts";
import { RESULT_BUDGET_BYTES, jsonBytes } from "../teams/mcp/shared.ts";

function continuation(raw: string, base: URL) {
  const next = new URL(raw, base);
  // Classic REST percent-encodes the apostrophes in lists(guid'…') on subsequent pages.
  const sameCollection = next.pathname.replaceAll("%27", "'") === base.pathname.replaceAll("%27", "'");
  if (next.origin !== base.origin || !sameCollection || next.username || next.password || next.hash || next.href.length > 8192) {
    throw new Error("SharePoint returned a continuation outside the selected collection.");
  }
  next.pathname = base.pathname;
  return next.href;
}

// Runs in the isolated world of the selected tab. Only the worker constructs API paths.
async function fetchCollection(expectedOrigin: string, href: string) {
  try {
    if (location.origin !== expectedOrigin) throw new Error("The selected SharePoint tab changed.");
    const response = await fetch(href, { credentials: "same-origin", mode: "same-origin", redirect: "error",
      headers: { Accept: href.includes("/_api/web/") ? "application/json;odata=nometadata" : "application/json" }, signal: AbortSignal.timeout(20000) });
    if (!response.ok) return { status: response.status, error: "SharePoint returned HTTP " + response.status + ". Check the site, list and sign-in." };
    const data = await response.json();
    if (!Array.isArray(data.value)) throw new Error("SharePoint did not return a collection.");
    return { values: data.value as Row[], next: (data["@odata.nextLink"] ?? data["odata.nextLink"]) as string | undefined };
  } catch (error) { return { error: error instanceof Error ? error.message : "SharePoint could not be reached." }; }
}

async function read(tabId: number, path: string, params: Record<string,string>, cursor?: string): Promise<Page<Row>> {
  const tab = await chrome.tabs.get(tabId);
  if (tab.pendingUrl || !siteOfPage(tab.url)) throw new Error("Select a signed-in SharePoint tab and retry.");
  const base = new URL("/_api/v2.0/sites" + path, tab.url);
  return readCollectionPage(tabId, base, params, cursor);
}

class SharePointReadError extends Error {
  readonly status?: number;
  constructor(message: string, status?: number) {
    super(message);
    this.status = status;
  }
}

async function readCollectionPage(tabId: number, base: URL, params: Record<string,string>, cursor?: string): Promise<Page<Row>> {
  base.search = new URLSearchParams(params).toString();
  const href = cursor ? continuation(cursor, base) : base.href;
  const [frame] = await chrome.scripting.executeScript({ target: { tabId, frameIds: [0] }, world: "ISOLATED",
    func: fetchCollection, args: [base.origin, href] });
  const result = frame?.result;
  if (!result?.values) throw new SharePointReadError(result?.error || "The selected SharePoint page did not respond.", result?.status);
  const nextCursor = result.next ? continuation(result.next, new URL(href)) : null;
  if (nextCursor === href) throw new Error("SharePoint repeated a continuation.");
  return { values: result.values, nextCursor };
}

function sitePath(site?: string) {
  if (!site) throw new Error("Choose a site first.");
  const url = new URL(siteRoot(site));
  return "/" + url.host + (url.pathname === "/" ? "" : ":" + url.pathname + ":") + "/lists";
}
export async function catalog(input: unknown): Promise<Page<Entry>> {
  const v = catalogSchema.parse(input);
  let path = "";
  let params: Record<string,string>;
  switch (v.collection) {
    case "sites": params = { search: v.search?.trim() || "*", "$select": "displayName,name,webUrl", "$top": "50" }; break;
    case "lists": path = sitePath(v.siteUrl); params = { "$select": "id,displayName,name,list,webUrl", "$top": "50" }; break;
    case "columns":
      if (!v.listId) throw new Error("Choose a list first.");
      path = sitePath(v.siteUrl) + "/" + v.listId + "/columns";
      params = { "$select": "displayName,name,hidden,columnGroup", "$top": "100" }; break;
  }
  const page = await read(v.tabId, path, params, v.cursor);
  const values: Entry[] = [];
  for (const item of page.values) {
    const id = v.collection === "sites" ? item.webUrl : v.collection === "columns" ? item.name : item.id;
    if (typeof id !== "string" || !id) continue;
    if (v.collection === "sites" && !siteOfPage(id)) continue;
    if (v.collection === "columns" && (item.hidden || item.columnGroup === "_Hidden" || !/^[A-Za-z_][A-Za-z0-9_]{0,127}$/.test(id))) continue;
    const list = item.list as { hidden?: boolean; template?: string } | undefined;
    if (v.collection === "lists" && (list?.hidden || !["genericList", "documentLibrary"].includes(list?.template || ""))) continue;
    values.push({ id, name: String(item.displayName || item.name || id), ...(v.collection === "lists" && { library: list?.template === "documentLibrary", webUrl: typeof item.webUrl === "string" ? item.webUrl : undefined }) });
  }
  return { values, nextCursor: page.nextCursor };
}

async function resolvePreset(v: ReturnType<typeof rowsSchema.parse>) {
  const p = v.preset ?? (await savedPresets()).find(p => p.name === v.presetName);
  if (!p) throw new Error("That preset is unavailable in this browser profile.");
  if (!p.fieldDefaults) return p;
  const columns = new Set<string>(), seen = new Set<string>();
  let cursor: string | null = null;
  do {
    const page = await catalog({ tabId: v.tabId, siteUrl: v.siteUrl, listId: v.listId, collection: "columns", cursor: cursor ?? undefined });
    for (const column of page.values) columns.add(column.id);
    cursor = page.nextCursor;
    if (cursor && seen.has(cursor)) throw new Error("SharePoint repeated a column page.");
    if (cursor) seen.add(cursor);
  } while (cursor);
  return resolveFieldDefaults(p, columns);
}

export async function readRows(input: unknown) {
  const v = rowsSchema.parse(input);
  const p = await resolvePreset(v);
  if (p.view && p.view.scope !== "items") {
    const page = await matchingFolders({ ...v, presetName: undefined, preset: p });
    return { values: page.values.map(row => row.metadata), fields: p.fields, format: p.format, nextCursor: page.nextCursor };
  }
  const fields = new Set(p.fields);
  fields.delete("ID");
  if (p.equals) fields.add(p.equals.field);
  if (p.createdFrom || p.createdThrough) fields.add("Created");
  const params: Record<string,string> = { "$select": "id", "$top": String(v.pageSize ?? p.pageSize ?? 50) };
  if (fields.size) params.expand = "fields(select=" + [...fields].join(",") + ")";
  const path = sitePath(v.siteUrl) + "/" + v.listId + "/items";
  const page = await read(v.tabId, path, params, v.cursor);
  const values = page.values.flatMap(item => {
    const row = projectRow(String(item.id), { ...(item.fields as Row), ID: item.id }, p);
    return row ? [row] : [];
  });
  const result = { values, fields: p.fields, format: p.format, nextCursor: page.nextCursor };
  if (jsonBytes(result) > RESULT_BUDGET_BYTES) throw new Error("The page is too large. Reduce pageSize or select fewer fields.");
  return result;
}

export async function readForMcp(input: unknown) {
  const result = await readRows(input);
  if (result.format === "json") return { values: result.values, nextCursor: result.nextCursor };
  const page = { csv: csv(result.values, result.fields), nextCursor: result.nextCursor };
  if (jsonBytes(page) > RESULT_BUDGET_BYTES) throw new Error("Reduce pageSize or select fewer fields.");
  return page;
}

// Classic REST exposes document sets as folders and their direct files by list item ID.
async function libraryPage(tabId: number, siteUrl: string, listId: string, suffix: string, params: Record<string,string>, cursor?: string) {
  const url = new URL(siteRoot(siteUrl) + "/_api/web/lists(guid'" + listId + "')" + suffix);
  const tab = await chrome.tabs.get(tabId);
  if (tab.pendingUrl || !siteOfPage(tab.url) || new URL(tab.url!).origin !== url.origin) {
    throw new Error("Select a signed-in tab on " + url.hostname + " to preview its article folders.");
  }
  return readCollectionPage(tabId, url, params, cursor);
}

export interface ArticleFolder { id: string; name: string; metadata: Row; path?: string }
export interface ArticleFile { id: string; name: string; kind: "photo" | "document" | "other";
  url?: string; directUrl?: string; size?: number; created?: string; modified?: string; metadata?: Row }

export async function matchingFolders(input: unknown): Promise<Page<ArticleFolder>> {
  const v = rowsSchema.parse(input);
  const preset = await resolvePreset(v);
  const fields = new Set([...preset.fields, "Id", "FileLeafRef"]);
  if (preset.view) fields.add("FileDirRef");
  if (preset.equals) fields.add(preset.equals.field);
  if (preset.createdFrom || preset.createdThrough) fields.add("Created");
  fields.delete("ID");
  const restName = (f: string) => f.startsWith("_") ? "OData_" + f : f;
  const params = { "$select": [...fields].map(restName).join(","), "$filter": "FSObjType eq 1",
    "$orderby": "Id asc", "$top": String(v.pageSize ?? preset.pageSize ?? 50) };
  const readFolders = (query: Record<string, string>) => libraryPage(v.tabId, v.siteUrl, v.listId, "/items", query, v.cursor);
  let page: Page<Row>;
  try {
    page = await readFolders(params);
  } catch (error) {
    if (v.cursor || !(error instanceof SharePointReadError) || (error.status !== 400 && error.status !== 414)) throw error;
    // Some visible columns (e.g. people and calculated fields) cannot be selected as scalar REST properties.
    page = await readFolders({ ...params, "$select": "*,FileLeafRef,FileDirRef,FieldValuesAsText", "$expand": "FieldValuesAsText" });
  }
  const values: ArticleFolder[] = [];
  for (const item of page.values) {
    const id = String(item.Id ?? item.ID);
    if (!/^[1-9][0-9]{0,9}$/.test(id)) throw new Error("SharePoint returned a folder without a list item ID.");
    const text = item.FieldValuesAsText as Row | undefined;
    const data: Row = { ID: id };
    for (const field of fields) {
      const key = restName(field), value = item[key];
      data[field] = value && typeof value === "object" && "__deferred" in value
        ? text?.[key] : value ?? text?.[key];
    }
    const metadata = projectRow(id, data, preset);
    if (metadata) {
      const name = String(item.FileLeafRef || item.Title || id);
      values.push({ id, name, metadata, path: typeof item.FileDirRef === "string" ? item.FileDirRef + "/" + name : undefined });
    }
  }
  const result = { values, nextCursor: page.nextCursor };
  if (jsonBytes(result) > RESULT_BUDGET_BYTES) throw new Error("Reduce the items per request or select fewer columns.");
  return result;
}

export async function folderFiles(input: unknown): Promise<Page<ArticleFile>> {
  const v = folderFilesSchema.parse(input);
  const params: Record<string,string> = { "$select": "UniqueId,Name,ServerRelativeUrl,Length,TimeCreated,TimeLastModified", "$top": "100" };
  const restName = (f: string) => f.startsWith("_") ? "OData_" + f : f;
  if (v.fileFields?.length) {
    params.$expand = "ListItemAllFields";
    params.$select += "," + v.fileFields.map(f => "ListItemAllFields/" + restName(f)).join(",");
  }
  const page = await libraryPage(v.tabId, v.siteUrl, v.listId, "/items(" + v.folderId + ")/Folder/Files", params, v.cursor);
  const values = page.values.map(file => {
    const id = String(file.UniqueId), name = String(file.Name ?? "");
    if (!/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(id) || !name) throw new Error("SharePoint returned incomplete file details.");
    const kind = /\.(jpe?g|png|gif|webp|heic|heif|tiff?|bmp|avif)$/i.test(name) ? "photo" :
      /\.(docx?|pdf|txt|rtf|xlsx?|pptx?|odt|ods|odp|csv)$/i.test(name) ? "document" : "other";
    const url = typeof file.ServerRelativeUrl === "string" ? file.ServerRelativeUrl : undefined;
    const metadata = file.ListItemAllFields as Row | undefined;
    return { id, name, kind, url, directUrl: url ? new URL(v.siteUrl).origin + url : undefined,
      size: file.Length != null ? Number(file.Length) : undefined,
      created: typeof file.TimeCreated === "string" ? file.TimeCreated : undefined,
      modified: typeof file.TimeLastModified === "string" ? file.TimeLastModified : undefined,
      metadata: v.fileFields?.length ? Object.fromEntries(v.fileFields.map(f => [f, metadata?.[restName(f)] ?? null])) : undefined
    } satisfies ArticleFile;
  });
  return { values, nextCursor: page.nextCursor };
}
