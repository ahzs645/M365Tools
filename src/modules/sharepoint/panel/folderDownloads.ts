import { csv, siteRoot, type Page, type Preset } from "../extraction.ts";
import type { ArticleFile, ArticleFolder } from "../listReader.ts";

export type Mode = NonNullable<Preset["downloadMode"]>;
export interface Target { tabId: number; siteUrl: string; listId: string; preset: Preset }
interface Article extends ArticleFolder { files: ArticleFile[] }
interface Inventory { target: Target; articles: Article[]; directory: string; completed: Set<string> }
type Request = <T>(action: string, args: unknown) => Promise<T>;

function pathPart(name: string) {
  const part = name.replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_").trim().replace(/^\.+|[. ]+$/g, "");
  return (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(part) ? "_" : "") + (part.slice(0, 140) || "untitled");
}

export async function eachPage<T>(read: (cursor?: string) => Promise<Page<T>>, visit: (value: T) => Promise<void> | void) {
  let cursor: string | undefined;
  const seen = new Set<string>();
  do {
    const page = await read(cursor);
    for (const row of page.values) await visit(row);
    cursor = page.nextCursor ?? undefined;
    if (cursor && seen.has(cursor)) throw new Error("SharePoint repeated a page.");
    if (cursor) seen.add(cursor);
  } while (cursor);
}

export function articleRecord(article: ArticleFolder) {
  const m = article.metadata;
  return { ...m, Id: Number(article.id), _folderPath: article.path,
    _fullName: [m.Given_x0020_Name, m.Surname].filter(Boolean).join(" ") };
}

export function folderDownloads(request: Request, summary: HTMLElement, list: HTMLElement, status: HTMLElement) {
  let inventory: Inventory | undefined;
  let activeDownload: number | undefined;
  function reset() {
    inventory = undefined;
    list.replaceChildren();
    summary.textContent = "";
  }
  function totals(files: ArticleFile[]) {
    let photos = 0, documents = 0;
    for (const file of files) {
      if (file.kind === "photo") photos++;
      if (file.kind === "document") documents++;
    }
    return { photos, documents, other: files.length - photos - documents };
  }
  const count = (n: number, label: string) => n + " " + label + (n === 1 ? "" : "s");
  const counts = (v: ReturnType<typeof totals>) => [count(v.photos, "photo"), count(v.documents, "document"), count(v.other, "other file")].join(", ");
  async function preview(target: Target) {
    reset();
    const articles: Article[] = [];
    const sum = { photos: 0, documents: 0, other: 0 };
    const ids = new Set<string>();
    await eachPage<ArticleFolder>(cursor => request("matchingFolders", { ...target, cursor }), async folder => {
      if (ids.has(folder.id)) return;
      ids.add(folder.id);
      status.textContent = "Checking files in " + folder.name + "…";
      const files = new Map<string, ArticleFile>();
      await eachPage<ArticleFile>(cursor => request("folderFiles", { tabId: target.tabId, siteUrl: target.siteUrl,
        listId: target.listId, folderId: folder.id, fileFields: target.preset.fileFields, cursor }), file => { files.set(file.id, file); });
      const article = { ...folder, files: [...files.values()] };
      articles.push(article);
      const n = totals(article.files);
      sum.photos += n.photos; sum.documents += n.documents; sum.other += n.other;
      const li = document.createElement("li");
      li.textContent = folder.name + " · " + counts(n);
      list.append(li);
    });
    inventory = { target, articles, directory: "M365 Tools/" + pathPart(target.preset.name) + " " +
      new Date().toISOString().replace(/[:.]/g, "-"), completed: new Set() };
    summary.textContent = count(articles.length, "matching folder") + " · " + counts(sum);
    status.textContent = "Preview complete.";
  }

  function fullRows() {
    if (!inventory) throw new Error("Load article files first.");
    return inventory.articles.map(article => {
      const files = article.files.map(f => ({ ...f, isImage: f.kind === "photo", isDocument: f.kind === "document",
        ...(f.metadata?.Caption ? { caption: f.metadata.Caption } : {}),
        ...(f.metadata?._Author ? { author: f.metadata._Author } : {}) }));
      return { ...articleRecord(article), _files: files, _images: files.filter(f => f.isImage), _documents: files.filter(f => f.isDocument) };
    });
  }

  async function save(mode: Mode, check: () => void, articleBundle = false) {
    const current = inventory;
    if (!current) throw new Error("Preview article folders before downloading their files.");
    const { target, articles, directory, completed } = current;
    const origin = new URL(target.siteUrl).origin;
    const selected = articles.flatMap(article => article.files
      .filter(f => (mode === "everything" && (!articleBundle || f.kind !== "other")) || (mode === "photos" && f.kind === "photo") || (mode === "documents" && f.kind === "document"))
      .map(file => ({ article, file })));
    const includeMetadata = mode === "everything" || mode === "metadata";
    const total = selected.length + Number(includeMetadata);
    let finished = 0;
    async function transfer(key: string, filename: string, url: string) {
      check();
      if (completed.has(key)) { finished++; return; }
      const tab = await chrome.tabs.get(target.tabId);
      if (tab.pendingUrl || !tab.url || new URL(tab.url).origin !== origin) throw new Error("The preview's SharePoint tab changed. Reopen the site and preview again.");
      check();
      status.textContent = "Downloading " + (finished + 1) + " of " + total + " · " + filename;
      const id = await chrome.downloads.download({ url, filename: directory + "/" + filename, saveAs: false, conflictAction: "uniquify" });
      activeDownload = id;
      try {
        while (true) {
          const [item] = await chrome.downloads.search({ id });
          if (!item || item.state === "interrupted") throw new Error("Download interrupted: " + filename + (item?.error ? " (" + item.error + ")" : ""));
          if (item.state === "complete") {
            // A sign-in redirect can produce a successful HTML download instead of the file.
            if (key !== "metadata" && /text\/html/i.test(item.mime) &&
                (!/\.html?$/i.test(filename) || (item.finalUrl && new URL(item.finalUrl).origin !== origin))) {
              await chrome.downloads.removeFile(id);
              throw new Error("SharePoint returned a web page for " + filename + ". Check your sign-in and retry.");
            }
            completed.add(key); finished++; return;
          }
          check();
          await new Promise(resolve => setTimeout(resolve, 250));
        }
      } catch (error) {
        await chrome.downloads.cancel(id).catch(() => {});
        throw error;
      } finally { if (activeDownload === id) activeDownload = undefined; }
    }
    try {
      if (includeMetadata) {
        const rows = articles.map(a => a.metadata), { preset } = target;
        const format = articleBundle ? "json" : preset.format;
        const data = articleBundle ? JSON.stringify(fullRows(), null, 2) : format === "csv" ? csv(rows, preset.fields) : JSON.stringify(rows, null, 2);
        const url = URL.createObjectURL(new Blob([data], { type: format === "csv" ? "text/csv" : "application/json" }));
        try { await transfer(articleBundle ? "bundle-json" : "metadata", pathPart(preset.name) + (articleBundle ? "-full" : "") + "." + format, url); }
        finally { URL.revokeObjectURL(url); }
      }
      for (const { article, file } of selected) {
        const url = siteRoot(target.siteUrl) + "/_api/web/GetFileById('" + file.id + "')/$value";
        await transfer(article.id + "/" + file.id, pathPart(article.name) + " (" + article.id + ")/" + pathPart(file.name), url);
      }
    } catch (error) {
      throw new Error(finished + " of " + total + " complete. " + (error instanceof Error ? error.message : String(error)));
    }
    status.textContent = total ? total + " of " + total + " complete in Downloads/" + directory + "." : "No matching files for this choice.";
  }
  return { preview, save, fullRows, reset, ready: () => !!inventory,
    cancel: () => { if (activeDownload !== undefined) void chrome.downloads.cancel(activeDownload).catch(() => {}); } };
}
