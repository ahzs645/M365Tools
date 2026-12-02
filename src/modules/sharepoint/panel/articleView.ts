import { exportChoices, itemExports, matchesValue, projectRow, type ExportAction, type Preset, type Row } from "../extraction.ts";
import type { ArticleFolder } from "../listReader.ts";

export type ArticleView = NonNullable<Preset["view"]>;
export const dashboardFields = (view: ArticleView) => [...new Set(["ID", ...(view.dateFilter === false ? [] : ["Created"]), ...(view.statusField ? [view.statusField] : []), ...view.cards.flatMap(c => c.field ? [c.field] : [])])];
const blank = (v: unknown) => v == null || v === "" || (Array.isArray(v) && !v.length);

export function paymentReport(rows: ArticleFolder[], view: ArticleView) {
  const report = view.paymentReport!;
  const unpaidArticles = rows.filter(({metadata: m}) => matchesValue(m[view.statusField!], report.accepted) && (blank(m[report.unpaidField]) || m[report.unpaidField] === false))
    .map(({ name, metadata: m }) => {
      const value = (field?: string) => field ? m[field] : undefined;
      const amount = Number(value(report.amount) || 0);
      if (!Number.isFinite(amount)) throw new Error("Invalid payment amount on " + name + ".");
      return { name, author: [value(report.firstName), value(report.lastName)].filter(Boolean).join(" "),
        email: value(report.email) || value(report.fallbackEmail), tier: value(report.tier), amount, autodeposit: value(report.autodeposit) };
    });
  return { generatedAt: new Date().toISOString(), summary: { totalArticles: rows.length, unpaidAccepted: unpaidArticles.length,
    totalOwed: unpaidArticles.reduce((c,a) => c + Math.round(a.amount * 100), 0) / 100 }, unpaidArticles };
}

export function articleDashboard() {
  const el = (id: string) => document.getElementById("sp-" + id)!;
  const status = el("article-status") as HTMLSelectElement;
  const start = el("start") as HTMLInputElement;
  const end = el("end") as HTMLInputElement;
  let snapshot: ArticleFolder[] | undefined;
  function display(view: ArticleView | undefined, show = false) {
    el("extract-controls").dataset.view = show ? "article" : "browse";
    el("file-picker").hidden = el("folders").hidden || (show && view?.scope === "items");
    el("views").hidden = !view;
    el("dashboard").hidden = !show;
    el("view-article").textContent = view?.title || "Preset";
    el("view-article").setAttribute("aria-pressed", String(show));
    el("view-browse").setAttribute("aria-pressed", String(!show));
    el(show ? "dash-fields" : "browse-fields").append(el("field-pickers"));
  }
  function clear() {
    snapshot = undefined;
    for (const b of el("dashboard").querySelectorAll<HTMLButtonElement>("[data-article-export]")) b.disabled = true;
    el("stats").replaceChildren();
    el("count").textContent = "—";
  }
  function filters(view: ArticleView) {
    return { equals: view.statusField && status.value ? { field: view.statusField, value: status.value } : undefined,
      createdFrom: start.value || undefined, createdThrough: end.value || undefined };
  }
  function count(preset: Preset) {
    if (!snapshot) return;
    const valid = !preset.createdFrom || !preset.createdThrough || preset.createdFrom <= preset.createdThrough;
    el("count").textContent = valid ? String(snapshot.filter(r => projectRow(r.id, r.metadata, preset)).length) : "—";
    end.min = start.value;
    start.max = end.value;
  }
  function draw(rows: ArticleFolder[], preset: Preset, columns: Set<string>, destination: string) {
    const view = preset.view!;
    snapshot = rows;
    for (const b of el("dashboard").querySelectorAll<HTMLButtonElement>("[data-article-export]")) b.disabled = false;
    el("destination").textContent = destination;
    const statuses = new Set(view.statuses);
    for (const {metadata} of rows) {
      const value = view.statusField ? metadata[view.statusField] : undefined;
      for (const v of Array.isArray(value) ? value : [value]) {
        if (["string","number","boolean"].includes(typeof v) && String(v)) statuses.add(String(v));
      }
    }
    if (preset.equals) statuses.add(preset.equals.value);
    status.replaceChildren(new Option(view.filterLabel ? "All values" : "All statuses", ""), ...[...statuses].map(v => new Option(v,v)));
    status.value = preset.equals?.value || ""; start.value = preset.createdFrom || ""; end.value = preset.createdThrough || "";
    el("stats").replaceChildren(...view.cards.map(card => {
      const tile = document.createElement("div"), label = document.createElement("dt"), number = document.createElement("dd");
      label.textContent = card.label;
      number.textContent = String(rows.filter(({ metadata }) => {
        if (!card.field) return true;
        const value = metadata[card.field];
        if (card.value !== undefined) return matchesValue(value, card.value);
        return blank(value) || (!view.scope && value === false);
      }).length);
      tile.append(label, number); return tile;
    }));
    const items = view.scope === "items";
    el("match-label").textContent = items ? "Items matching filters" : view.scope === "folders" ? "Folders matching filters" : "Articles matching filters";
    el("data-label").textContent = items ? "Export items" : view.scope === "folders" ? "Export folders" : "Export articles";
    el("dash-fields").querySelector("summary")!.textContent = items ? "Item fields" : "Article and file fields";
    el("filter-control").hidden = !view.statusField;
    el("filter-label").textContent = view.filterLabel || "Status";
    el("filter-dates").hidden = view.dateFilter === false;
    const enabled = view.exports ?? (items ? itemExports : Object.keys(exportChoices));
    for (const button of el("dashboard").querySelectorAll<HTMLButtonElement>("[data-article-export]")) {
      const action = button.dataset.articleExport as ExportAction;
      button.hidden = !enabled.includes(action) || (action === "report" && !view.paymentReport);
      button.closest("section")!.hidden = !button.closest("section")!.querySelector("[data-article-export]:not([hidden])");
    }
    if (view.paymentReport) {
      const p = view.paymentReport;
      const missing = [p.amount, p.unpaidField].filter(f => !columns.has(f));
      (el("report-section").querySelector("button")!).disabled = missing.length > 0;
      el("report-hint").textContent = missing.length ? "Missing report columns: " + missing.join(", ") :
        "All unpaid " + p.accepted.toLowerCase() + (items ? " items" : " folders") + ", across all dates.";
    }
    count(preset);
  }
  return { clear, display, filters, count, draw };
}
