import oteDefinition from "../static/presets/ote-articles.json" with { type: "json" };
import { articleDashboard, dashboardFields, paymentReport, type ArticleView } from "./articleView.ts";
import { buildPreset, matchImportedColumns } from "./presetBuilder.ts";
import type { ArticleFolder } from "../listReader.ts";
import { eachPage, articleRecord, folderDownloads, type Target, type Mode } from "./folderDownloads.ts";
import type { PanelContext, PanelTool } from "../../../sidepanel/types.ts";
import { csv, presetSchema, resolveFieldDefaults, savedPresets, siteOfPage, type Entry, type Page, type Preset, type Row } from "../extraction.ts";

export const listTool: PanelTool = {
  id: "sharepoint-lists", title: "Lists & libraries", subtitle: "Choose columns, filter items and export a SharePoint list.",
  searchTerms: "browse site lists libraries sharepoint pull export preset fields csv json",
  icon: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18M8 9v11M3 14h18"/></svg>'
};
function download(name: string, data: string, type: string) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([data], { type }));
  a.download = name.replace(/[/\\:*?"<>|]/g, "_"); a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
export function mountLists(context: PanelContext) {
  const get = <T extends HTMLElement>(id: string) => document.getElementById("sp-" + id) as T;
  const select = (id: string) => get<HTMLSelectElement>(id);
  const input = (id: string) => get<HTMLInputElement>(id);
  const source = select("source"), site = select("site"), list = select("list"), saved = select("saved"), match = select("match");
  const fields = get("fields"), options = get("options"), status = get("status"), cancel = get("cancel");
  const controls = get<HTMLFieldSetElement>("extract-controls");
  const folderTools = get<HTMLDetailsElement>("folders");
  const folderButton = get<HTMLButtonElement>("folder-download");
  const mode = select("mode");
  const folders = folderDownloads(request, get("folder-summary"), get("folder-list"), status);
  function resetFolders() {
    folders.reset();
    folderButton.disabled = true;
  }
  const dashboard = articleDashboard();
  const builtin = presetSchema.parse(oteDefinition);
  let view: ArticleView | undefined;
  let columns = new Set<string>();
  let columnChoices: Entry[] = [];
  function closeBuilder() {
    get("builder").hidden = true;
    get("builder").replaceChildren();
  }
  const resetView = () => { closeBuilder(); get("keep").hidden = true; view = undefined; dashboard.clear(); dashboard.display(undefined); };
  let libraries = new Set<string>();
  let presets: Preset[] = [];
  let articleDefaults = new Set(["ID", "Title"]);
  let fileDefaults = new Set<string>();
  let generation = 0;
  let cancelled = false;
  const setOptions = (el: HTMLSelectElement, items: Entry[]) => el.replaceChildren(...items.map(i => new Option(i.name, i.id)));
  const prompt = (text: string) => ({ name: text, id: "" });
  const checks = () => Array.from(fields.querySelectorAll("input"));
  async function run(fn: () => Promise<void>) {
    const at = generation;
    controls.disabled = true;
    status.textContent = "Loading…";
    try { await fn(); } catch (e) { if (at === generation) status.textContent = e instanceof Error ? e.message : String(e); }
    finally { if (at === generation) { controls.disabled = false; cancel.hidden = true; cancelled = false; } }
  }
  async function request<T>(action: string, args: unknown, createOnly?: boolean): Promise<T> {
    const at = generation;
    const result = await context.sendToBackground<T & {ok?: boolean; error?: string}>({ module: "sharepoint", action, input: args, createOnly });
    if (at !== generation || cancelled) throw new Error("Export cancelled.");
    if (!result || result.ok === false) throw new Error(result?.error || "SharePoint did not respond.");
    return result;
  }
  async function entries(collection: string): Promise<Entry[]> {
    const values: Entry[] = [], seen = new Set<string>();
    let cursor: string | null = null;
    do {
      const page: Page<Entry> = await request("browseLists", { collection, tabId: Number(source.value), siteUrl: site.value || undefined,
        listId: list.value || undefined, search: input("search").value, cursor: cursor || undefined });
      values.push(...page.values); cursor = page.nextCursor;
      if (cursor && seen.has(cursor)) throw new Error("SharePoint repeated a page.");
      if (cursor) seen.add(cursor);
    } while (cursor);
    return values;
  }
  async function loadLists(currentUrl?: string) {
    resetView();
    options.hidden = true;
    list.replaceChildren();
    if (!site.value) return;
    const lists = await entries("lists");
    libraries = new Set(lists.filter(item => item.library).map(item => item.id));
    setOptions(list, [prompt("Select a list or library"), ...lists]);
    status.textContent = lists.length ? "" : "No visible lists or libraries on this site.";
    if (currentUrl) {
      const page = new URL(currentUrl);
      const found = lists.filter(l => {
        if (!l.webUrl) return false;
        const u = new URL(l.webUrl);
        const path = u.pathname.replace(/\/$/, "");
        return page.origin === u.origin && (page.pathname === path || page.pathname.startsWith(path + "/"));
      }).sort((a,b) => b.webUrl!.length - a.webUrl!.length)[0];
      if (found) { list.value = found.id; await loadColumns(); }
    }
  }
  async function currentSite() {
    const tab = await chrome.tabs.get(Number(source.value));
    const url = siteOfPage(tab.url);
    if (!url) throw new Error("Select an open SharePoint site tab.");
    setOptions(site, [{ name: url, id: url }]); await loadLists(tab.url);
  }
  async function savedOptions() {
    presets = await savedPresets();
    setOptions(saved, [prompt("Custom selection"), ...presets.map(p => ({ id: p.name, name: p.name }))]);
    if (canUseBuiltin()) {
      const hasSavedCopy = presets.some(p => p.name === builtin.name);
      const label = hasSavedCopy ? builtin.name + " (original defaults)" : builtin.name;
      const option = new Option(label, builtin.name);
      option.dataset.builtin = "true";
      // A saved copy remains the first match by name when reopening the library.
      saved.add(option);
    }
  }
  const canUseBuiltin = () => libraries.has(list.value) && builtin.fields.every(f => columns.has(f));
  const fileChecks = () => Array.from(get("file-fields").querySelectorAll("input"));
  async function loadColumns() {
    resetView();
    get("sample").hidden = true;
    resetFolders();
    folderTools.hidden = !libraries.has(list.value);
    folderTools.open = false;
    mode.value = "metadata";
    options.hidden = true;
    if (!list.value) { status.textContent = ""; return; }
    const choices = await entries("columns");
    if (!choices.some(c => c.id === "ID")) choices.unshift({ id: "ID", name: "ID" });
    columnChoices = choices;
    columns = new Set(choices.map(c => c.id));
    articleDefaults = new Set(["ID", "Title"]);
    fileDefaults = new Set();
    get<HTMLButtonElement>("all-file-fields").disabled = choices.length > 100;
    fields.replaceChildren(...choices.map(c => {
      const label = document.createElement("label"), box = document.createElement("input");
      box.type = "checkbox"; box.value = c.id; box.checked = c.id === "ID" || c.id === "Title";
      box.disabled = c.id === "ID"; label.append(box, c.name); label.title = c.id; return label;
    }));
    get("file-picker").hidden = folderTools.hidden;
    get("file-fields").replaceChildren(...choices.map(c => {
      const label = document.createElement("label"), box = document.createElement("input");
      box.type = "checkbox"; box.value = c.id; label.append(box, c.name); return label;
    }));
    setOptions(match, [prompt("Any value"), ...choices]);
    for (const id of ["value","from","through","name","import"]) input(id).value = "";
    get("value-label").hidden = true; select("format").value = "json"; input("page-size").value = "50";
    await savedOptions(); options.hidden = false; status.textContent = "";
    if (canUseBuiltin()) {
      saved.value = builtin.name; await apply(selectedPreset()!);
    }
  }
  async function apply(p: Preset) {
    resetFolders();
    if (p.downloadMode && p.downloadMode !== "metadata" && folderTools.hidden) throw new Error("Choose a document library for this file preset.");
    const available = new Set(checks().map(c => c.value));
    const configured = p.view ?? (canUseBuiltin() && p.equals?.field === builtin.view!.statusField ? builtin.view : undefined);
    if (configured && configured.scope !== "items" && folderTools.hidden) throw new Error("Choose a document library for this article view.");
    if (configured && p.equals && p.equals.field !== configured.statusField) throw new Error("The preset filter must use its status field.");
    const missing = [...p.fields, ...(p.fileFields || []), ...(configured ? dashboardFields(configured) : []), ...(p.equals ? [p.equals.field] : [])].filter(f => !available.has(f));
    if (missing.length) throw new Error("Columns missing from this list: " + [...new Set(missing)].join(", "));
    get("keep").hidden = true;
    view = configured; dashboard.display(view);
    articleDefaults = new Set(["ID", ...p.fields]);
    fileDefaults = new Set(p.fileFields);
    fileChecks().forEach(c => { c.checked = fileDefaults.has(c.value); });
    checks().forEach(c => { c.checked = c.value === "ID" || p.fields.includes(c.value); });
    input("name").value = p.name; match.value = p.equals?.field || ""; input("value").value = p.equals?.value || "";
    get("value-label").hidden = !match.value; input("from").value = configured?.dateFilter === false ? "" : p.createdFrom || "";
    input("through").value = configured?.dateFilter === false ? "" : p.createdThrough || "";
    mode.value = p.downloadMode || "metadata";
    if (p.downloadMode) folderTools.open = true;
    select("format").value = p.format; input("page-size").value = String(p.pageSize ?? 50);
    if (view) await showDashboard();
  }
  function selection(named: boolean): Preset {
    const name = input("name").value.trim() || (named ? "" : list.selectedOptions[0]?.text || "SharePoint items");
    if (!name) throw new Error("Enter a preset name.");
    const fileFields = fileChecks().filter(c => c.checked).map(c => c.value);
    let configured = !match.value || match.value === view?.statusField ? view : undefined;
    if (configured?.dateFilter === false && (input("from").value || input("through").value)) {
      configured = { ...configured, dateFilter: true };
    }
    return presetSchema.parse({ version: 1, name, view: configured,
      fileFields: fileFields.length ? fileFields : undefined, fields: checks().filter(c => c.checked).map(c => c.value),
      downloadMode: !folderTools.hidden && (folderTools.open || mode.value !== "metadata") ? mode.value : undefined,
      equals: match.value ? { field: match.value, value: input("value").value } : undefined,
      pageSize: input("page-size").valueAsNumber === 50 ? undefined : input("page-size").valueAsNumber,
      createdFrom: input("from").value || undefined, createdThrough: input("through").value || undefined, format: select("format").value });
  }
  for (const group of ["article", "file"]) {
    for (const action of ["all", "default"]) {
      get(action + "-" + group + "-fields").onclick = () => {
        const defaults = group === "article" ? articleDefaults : fileDefaults;
        for (const box of group === "article" ? checks() : fileChecks()) box.checked = action === "all" || defaults.has(box.value);
        resetFolders();
        get("sample").hidden = true;
      };
    }
  }
  source.onchange = () => void run(currentSite);
  site.onchange = () => void run(() => loadLists());
  list.onchange = () => void run(loadColumns);
  get("find").onclick = () => void run(async () => {
    resetView();
    if (!source.value) throw new Error("Open a signed-in SharePoint tab, then reopen this tool.");
    const results = await entries("sites"); setOptions(site, [prompt("Select a site"), ...results]);
    list.replaceChildren(); options.hidden = true; status.textContent = results.length ? "" : "No matching sites.";
  });
  match.onchange = () => { get("value-label").hidden = !match.value; };
  function selectedPreset() {
    return saved.selectedOptions[0]?.dataset.builtin ? resolveFieldDefaults(builtin, columns) : presets.find(p => p.name === saved.value);
  }
  saved.onchange = () => void run(async () => {
    const preset = selectedPreset();
    if (preset) await apply(preset);
    else resetView();
    status.textContent = "";
  });
  input("import").onchange = () => void run(async () => {
    const at = generation;
    const file = input("import").files?.[0];
    input("import").value = "";
    if (!file || file.size > 65536) throw new Error("Choose a preset JSON file under 64 KiB.");
    const preset = resolveFieldDefaults(presetSchema.parse(JSON.parse(await file.text())), columns);
    if (at !== generation) return;
    if ((preset.view && preset.view.scope !== "items" || preset.downloadMode && preset.downloadMode !== "metadata") && !libraries.has(list.value)) {
      throw new Error("Choose a document library for this folder preset.");
    }
    const builder = get("builder");
    const leaveMapping = () => { closeBuilder(); dashboard.display(view); status.textContent = ""; };
    if (matchImportedColumns(builder, preset, columnChoices, mapped => {
      leaveMapping();
      void run(() => openImport(mapped));
    }, leaveMapping)) {
      builder.hidden = false;
      controls.dataset.view = "builder";
      status.textContent = "";
      return;
    }
    await openImport(preset);
  });
  async function openImport(p: Preset) {
    await apply(p);
    saved.value = "";
    get("keep").hidden = !view;
    status.textContent = "Preset loaded. Choose Save preset locally to use it again.";
  }
  function sharePreset(p: Preset) {
    download(p.name + ".preset.json", JSON.stringify(p, null, 2), "application/json");
  }
  function editPreset(edit: boolean) {
    const previous = !get("dashboard").hidden;
    const base = edit ? selection(false) : undefined;
    const builder = get("builder");
    builder.hidden = false;
    controls.dataset.view = "builder";
    status.textContent = "";
    buildPreset(builder, columnChoices, libraries.has(list.value), base, {
      close() { closeBuilder(); dashboard.display(view, previous); },
      share: sharePreset,
      async save(p) {
        const at = generation;
        controls.disabled = true;
        try {
          await request("saveExtractionPreset", p, !edit || p.name !== saved.value);
          await savedOptions();
          if (at !== generation) return;
          saved.value = p.name;
          closeBuilder();
          await run(async () => { await apply(p); status.textContent = "Saved " + p.name + "."; });
        } finally { if (at === generation) controls.disabled = false; }
      }
    });
  }
  get("new").onclick = () => editPreset(false);
  get("edit").onclick = get("dashboard-edit").onclick = () => void run(async () => { editPreset(true); });
  get("keep").onclick = get("save").onclick = () => void run(async () => {
    const p = selection(true);
    if (!get("keep").hidden && (await savedPresets()).some(old => old.name === p.name)) {
      editPreset(true); status.textContent = "Choose a new name to keep both presets."; return;
    }
    await request("saveExtractionPreset", p, !get("keep").hidden); await savedOptions(); saved.value = p.name; get("keep").hidden = true; status.textContent = "Saved " + p.name + ".";
  });
  get("share").onclick = () => void run(async () => {
    const p = selection(true); sharePreset(p); status.textContent = "Preset downloaded.";
  });
  controls.oninput = event => {
    if (controls.dataset.view !== "builder" && event.target !== mode) {
      resetFolders();
      get("sample").hidden = true;
    }
  };
  async function folderTarget(requiresSite = true): Promise<Target> {
    const target = { tabId: Number(source.value), siteUrl: site.value, listId: list.value, preset: selection(false) };
    if (!requiresSite) return target;
    const tab = await chrome.tabs.get(target.tabId);
    if (!tab.url || new URL(tab.url).origin !== new URL(target.siteUrl).origin) {
      const siteTab = await request<{ status: string; tabId?: number }>("openLibrarySite", target.siteUrl);
      if (siteTab.status === "sign_in_required") throw new Error("Sign in on the destination site, then preview again.");
      if (siteTab.status !== "ready" || siteTab.tabId === undefined) throw new Error("Select a tab on the destination site, then preview again.");
      target.tabId = siteTab.tabId;
    }
    return target;
  }
  get("folder-preview").onclick = () => void run(async () => {
    cancelled = false; cancel.hidden = false; folderButton.disabled = true;
    await folders.preview(await folderTarget());
    folderButton.disabled = !folders.ready();
  });
  folderButton.onclick = () => void run(async () => {
    const at = generation;
    cancelled = false; cancel.hidden = false;
    await folders.save(mode.value as Mode, () => {
      if (at !== generation || cancelled) throw new Error("Download stopped.");
      if (!context.settings().modules.sharepoint) throw new Error("The SharePoint module was disabled.");
    });
  });
  get("preview").onclick = () => void run(async () => {
    const preset = selection(false);
    const page: Page<Row> = await request("readList", { tabId: Number(source.value), siteUrl: site.value, listId: list.value, preset });
    const sample = get("sample");
    sample.textContent = JSON.stringify(page.values.slice(0, 5), null, 2);
    sample.hidden = !page.values.length;
    status.textContent = page.values.length + " matching items on this page." +
      (page.values.length > 5 ? " Showing the first 5." : "") + (page.nextCursor ? " More pages are available." : "");
  });
  cancel.onclick = () => { cancelled = true; folders.cancel(); status.textContent = "Cancelling…"; };
  get("export").onclick = () => void run(async () => {
    cancelled = false; cancel.hidden = false;
    const p = selection(false), rows: Row[] = [], seen = new Set<string>();
    const args = { tabId: Number(source.value), siteUrl: site.value, listId: list.value, preset: p };
    let cursor: string | null = null, pages = 0;
    try {
      do {
        const page: Page<Row> = await request("readList", { ...args, cursor: cursor || undefined });
        rows.push(...page.values); cursor = page.nextCursor; pages++;
        status.textContent = rows.length + " matching items across " + pages + " pages.";
        if (cursor && seen.has(cursor)) throw new Error("SharePoint repeated a page.");
        if (cursor) seen.add(cursor);
      } while (cursor);
      download(p.name + "." + p.format, p.format === "csv" ? csv(rows, p.fields) : JSON.stringify(rows, null, 2),
        p.format === "csv" ? "text/csv;charset=utf-8" : "application/json");
      status.textContent = "Exported " + rows.length + " items.";
    } finally { cancelled = false; }
  });
  async function readArticles(target: Target) {
    const rows = new Map<string, ArticleFolder>();
    if (target.preset.view?.scope === "items") {
      await eachPage<Row>(cursor => request("readList", { ...target, cursor }), metadata => {
        const id = String(metadata.ID);
        rows.set(id, { id, name: String(metadata.Title ?? id), metadata });
      });
      return [...rows.values()];
    }
    await eachPage<ArticleFolder>(cursor => request("matchingFolders", { ...target, cursor }), row => { rows.set(row.id, row); });
    return [...rows.values()];
  }
  async function showDashboard() {
    if (!view) return;
    if (match.value && match.value !== view.statusField) throw new Error("Select the preset status column or Any value to open the article view.");
    dashboard.clear();
    resetFolders();
    dashboard.display(view, true);
    get("destination").textContent = list.selectedOptions[0].text + " · " + site.value;
    const target = await folderTarget(view.scope !== "items");
    view = target.preset.view!;
    const statPreset = { ...target.preset, fields: dashboardFields(view), equals: undefined, createdFrom: undefined, createdThrough: undefined };
    const rows = await readArticles({ ...target, preset: statPreset });
    dashboard.draw(rows, target.preset, columns, get("destination").textContent!);
    status.textContent = "";
  }
  get("view-article").onclick = get("recount").onclick = () => void run(showDashboard);
  get("view-browse").onclick = () => dashboard.display(view);
  for (const id of ["article-status","start","end"]) get(id).oninput = () => {
    if (!view) return;
    const f = dashboard.filters(view);
    match.value = f.equals?.field || ""; input("value").value = f.equals?.value || "";
    get("value-label").hidden = !match.value;
    input("from").value = f.createdFrom || ""; input("through").value = f.createdThrough || "";
    if (f.createdFrom && f.createdThrough && f.createdFrom > f.createdThrough) {
      get("count").textContent = "—"; status.textContent = "The end date precedes the start date."; return;
    }
    dashboard.count(selection(false)); status.textContent = "";
  };
  for (const button of get("dashboard").querySelectorAll<HTMLButtonElement>("[data-article-export]")) {
    button.onclick = () => void run(async () => {
      const action = button.dataset.articleExport!;
      const at = generation;
      const check = () => { if (generation !== at || cancelled || !context.settings().modules.sharepoint) throw new Error("Export stopped."); };
      cancel.hidden = false;
      const target = await folderTarget(view?.scope !== "items"), p = target.preset;
      if (action === "json" || action === "csv") {
        const rows = (await readArticles(target)).map(a => action === "json" && view?.scope !== "items" ? articleRecord(a) : a.metadata);
        download(p.name + "." + action, action === "csv" ? csv(rows, p.fields) : JSON.stringify(rows, null, 2),
          action === "csv" ? "text/csv" : "application/json");
        status.textContent = "Exported " + rows.length + (view?.scope === "items" ? " items." : " articles.");
      } else if (action === "report") {
        const report = view!.paymentReport!;
        const fields = ["Title", view!.statusField, report.unpaidField, report.amount, report.firstName, report.lastName,
          report.email, report.fallbackEmail, report.tier, report.autodeposit].filter((f): f is string => !!f && columns.has(f));
        const rows = await readArticles({ ...target, preset: { ...p, fields: [...new Set(fields)], equals: undefined,
          createdFrom: undefined, createdThrough: undefined } });
        download(p.name + "-payment-report.json", JSON.stringify(paymentReport(rows, view!), null, 2), "application/json");
        status.textContent = "Payment report exported.";
      } else {
        if (!folders.ready()) await folders.preview(target);
        folderButton.disabled = false;
        if (action === "full") {
          download(p.name + "-full.json", JSON.stringify(folders.fullRows(), null, 2), "application/json");
          status.textContent = "Exported articles with file lists.";
        } else {
          await folders.save(action === "bundle" ? "everything" : action as Mode, check, action === "bundle");
        }
      }
    });
  }
  listTool.onOpen = () => {
    resetView();
    const at = ++generation; cancelled = false; cancel.hidden = options.hidden = true;
    site.replaceChildren(); list.replaceChildren(); source.replaceChildren();
    void run(async () => {
      const [tabs, active] = await Promise.all([chrome.tabs.query({ url: "https://*.sharepoint.com/*" }), context.activeTab()]);
      if (generation !== at) return;
      setOptions(source, tabs.filter(t => t.id && siteOfPage(t.url)).map(t => ({ id: String(t.id), name: t.title || t.url! })));
      if (!source.length) throw new Error("Open a signed-in SharePoint tab, then reopen Lists & libraries.");
      if (active?.id && siteOfPage(active.url)) source.value = String(active.id);
      await currentSite();
    });
  };
  listTool.onClose = () => { generation++; folders.cancel(); resetFolders(); resetView(); };
}
