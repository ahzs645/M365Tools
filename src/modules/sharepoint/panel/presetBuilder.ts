import { exportChoices, itemExports, presetSchema, type Entry, type ExportAction, type Preset } from "../extraction.ts";

type View = NonNullable<Preset["view"]>;
type Report = NonNullable<View["paymentReport"]>;
type Callbacks = { save(p: Preset): Promise<void>; share(p: Preset): void; close(): void };

function element<K extends keyof HTMLElementTagNameMap>(tag: K, text?: string) {
  const el = document.createElement(tag);
  if (text !== undefined) el.textContent = text;
  return el;
}
function field(label: string, input: HTMLElement) {
  const el = element("label", label);
  el.append(input);
  return el;
}
function textInput(value = "", required = false) {
  const el = element("input");
  el.className = "input"; el.value = value; el.required = required; el.maxLength = 100;
  return el;
}
function toggle(label: string, checked: boolean) {
  const input = element("input"); input.type = "checkbox"; input.checked = checked;
  const el = element("label"); el.className = "sp-check"; el.append(input, label);
  return { el, input };
}
function button(label: string, primary = false) {
  const el = element("button", label); el.type = "button";
  el.className = "button " + (primary ? "button--primary" : "button--secondary");
  return el;
}
function section(title: string) {
  const el = element("section"); el.className = "utility-card";
  const heading = element("h3", title); heading.className = "utility-card__title"; el.append(heading);
  return el;
}
function choice(entries: Entry[], current = "", empty?: string) {
  const el = element("select"); el.className = "input";
  if (empty !== undefined) el.add(new Option(empty, ""));
  for (const c of entries) el.add(new Option(c.name, c.id));
  if (current) el.value = current;
  return el;
}
function picker(title: string, columns: Entry[], selected: string[], includeId: boolean) {
  const group = element("details");
  group.append(element("summary", title)); const checks = element("div"); checks.className = "sp-builder-checks";
  const inputs = columns.map(c => {
    const fixed = includeId && c.id === "ID";
    const { el, input } = toggle(c.name, fixed || selected.includes(c.id));
    input.disabled = fixed; input.value = c.id; el.title = c.id; checks.append(el); return input;
  });
  group.append(checks);
  return { group, values: () => inputs.filter(i => i.checked).map(i => i.value) };
}

export function buildPreset(root: HTMLElement, columns: Entry[], library: boolean, base: Preset | undefined, callbacks: Callbacks) {
  const form = element("form");
  const message = element("p"); message.setAttribute("role", "status");
  const previous = base?.view;
  const name = textInput(base?.name, true);
  const title = textInput(previous?.title);
  title.placeholder = "Use preset name";
  const scope = choice(library ? [{ id: "folders", name: "Folders and document sets" }, { id: "items", name: "All library items" }]
    : [{ id: "items", name: "List items" }], library ? previous?.scope || "folders" : "items");
  const info = section(base ? "Edit preset" : "Build a preset");
  info.append(field("Preset name", name), field("Dashboard title", title), field("Count and export", scope));
  const fields = section("Fields");
  const itemFields = picker("Item fields", columns, base?.fields ?? ["ID","Title"], true);
  const fileFields = picker("File metadata fields", columns, base?.fileFields ?? [], false);
  fields.append(itemFields.group, fileFields.group);
  const filters = section("Filters");
  const filter = choice(columns, previous?.statusField ?? base?.equals?.field, "No value filter");
  const filterOptions = element("div"); filterOptions.className = "sp-builder-stack";
  const filterLabel = textInput(previous?.filterLabel);
  const statuses = element("textarea"); statuses.className = "input"; statuses.rows = 2;
  statuses.value = previous?.statuses.join("\n") ?? "";
  const initial = textInput(base?.equals?.value); initial.maxLength = 500;
  filterOptions.append(field("Filter label", filterLabel), field("Extra choices (one per line)", statuses), field("Default value", initial));
  const date = toggle("Filter by creation date", previous?.dateFilter !== false && columns.some(c => c.id === "Created"));
  date.input.disabled = !columns.some(c => c.id === "Created");
  const from = textInput(base?.createdFrom), through = textInput(base?.createdThrough);
  from.type = through.type = "date";
  const dates = element("div"); dates.className = "sp-dates"; dates.append(field("Default from (UTC)", from), field("Through (UTC)", through));
  filters.append(field("Filter column", filter), filterOptions, date.el, dates);

  const stats = section("Statistics");
  const rows = element("div"); rows.className = "sp-builder-stack";
  const add = button("Add statistic");
  type Card = View["cards"][number];
  const cards = new Map<HTMLElement, () => Card>();
  function addCard(card: Card) {
    const row = element("fieldset"); row.className = "sp-builder-stack";
    const label = textInput(card.label, true);
    const rule = choice([{ id: "total", name: "Count all" }, { id: "empty", name: "Count blank values" },
      { id: "equals", name: "Count an exact value" }], card.field ? (card.value === undefined ? "empty" : "equals") : "total");
    const column = choice(columns, card.field); const columnLabel = field("Statistic column", column);
    const value = textInput(card.value); const valueLabel = field("Value to count", value);
    function update() { columnLabel.hidden = rule.value === "total"; valueLabel.hidden = rule.value !== "equals"; value.required = !valueLabel.hidden; }
    update(); rule.onchange = update;
    const remove = button("Remove statistic");
    remove.onclick = () => { cards.delete(row); row.remove(); add.disabled = false; };
    row.append(field("Statistic label", label), field("Calculation", rule), columnLabel, valueLabel, remove);
    cards.set(row, () => ({ label: label.value.trim(), field: rule.value === "total" ? undefined : column.value,
      value: rule.value === "equals" ? value.value.trim() : undefined }));
    rows.append(row); add.disabled = cards.size >= 8;
  }
  for (const c of previous?.cards ?? [{ label: "Total items" }]) addCard(c);
  add.onclick = () => { addCard({ label: "" }); rows.lastElementChild?.querySelector("input")?.focus(); };
  stats.append(rows, add);

  const outputs = section("Exports shown on the dashboard");
  const actions = new Map<ExportAction, ReturnType<typeof toggle>>();
  for (const [id, label] of Object.entries(exportChoices)) {
    const key = id as ExportAction;
    const enabled = previous?.exports?.includes(key) ?? (previous ? (key !== "report" || !!previous.paymentReport) : ["json","csv"].includes(key));
    const t = toggle(label, enabled); actions.set(key, t); outputs.append(t.el);
  }
  const mapping = element("fieldset"); mapping.className = "sp-builder-stack"; mapping.append(element("legend", "Payment report columns"));
  const accepted = textInput(previous?.paymentReport?.accepted ?? "Accepted");
  mapping.append(field("Accepted filter value", accepted));
  const reportFields: Record<Exclude<keyof Report, "accepted">, string> = { unpaidField: "Payment status (blank means unpaid)", amount: "Amount owed",
    firstName: "First name", lastName: "Last name", email: "Email", fallbackEmail: "Alternate email", tier: "Tier", autodeposit: "Autodeposit" };
  const mapped = Object.entries(reportFields).map(([key, label]) => {
    const k = key as keyof typeof reportFields;
    const control = choice(columns, previous?.paymentReport?.[k], "Choose column");
    mapping.append(field(label, control));
    return { key: k, control };
  });
  outputs.append(mapping);
  function updateOptions() {
    const items = scope.value === "items";
    fileFields.group.hidden = items;
    filterOptions.hidden = !filter.value;
    dates.hidden = !date.input.checked;
    for (const [action, t] of actions) {
      t.input.disabled = (items && !itemExports.includes(action)) || (action === "report" && !filter.value);
      t.el.hidden = items && !itemExports.includes(action);
    }
    const report = actions.get("report")!.input;
    mapping.hidden = !report.checked || report.disabled;
    accepted.required = !mapping.hidden;
    for (const { key, control } of mapped) control.required = !mapping.hidden && (key === "unpaidField" || key === "amount");
  }
  scope.onchange = filter.onchange = date.input.onchange = actions.get("report")!.input.onchange = updateOptions;
  updateOptions();
  const actionsBar = element("div"); actionsBar.className = "sp-builder-stack";
  const save = button("Save and open preset", true); save.type = "submit";
  const share = button("Download preset file"), cancel = button("Cancel"); cancel.onclick = callbacks.close;
  actionsBar.append(save, share, cancel, message);
  form.append(info, fields, filters, stats, outputs, actionsBar);
  function draft(): Preset {
    const exports = [...actions].filter(([,t]) => t.input.checked && !t.input.disabled).map(([id]) => id);
    if (!exports.length) throw new Error("Choose at least one export.");
    if (!cards.size) throw new Error("Add at least one statistic.");
    if (date.input.checked && from.value && through.value && from.value > through.value) throw new Error("The end date precedes the start date.");
    const report = exports.includes("report") ? { accepted: accepted.value, ...Object.fromEntries(mapped
      .filter(v => v.control.value).map(({ key, control }) => [key, control.value])) } : undefined;
    const field = filter.value;
    let format = base?.format ?? "json";
    if (exports.includes("csv") && !exports.includes("json")) format = "csv";
    if (exports.includes("json") && !exports.includes("csv")) format = "json";
    return presetSchema.parse({ version: 1, name: name.value, fields: itemFields.values(), format,
      fileFields: scope.value === "folders" ? fileFields.values() : undefined,
      downloadMode: scope.value === "folders" ? base?.downloadMode : undefined, pageSize: base?.pageSize,
      equals: field && initial.value ? { field, value: initial.value } : undefined,
      createdFrom: date.input.checked && from.value || undefined, createdThrough: date.input.checked && through.value || undefined,
      view: { title: title.value.trim() || name.value, scope: scope.value, statusField: field || undefined,
        filterLabel: field ? filterLabel.value.trim() || filter.selectedOptions[0].text : undefined,
        statuses: field ? [...new Set(statuses.value.split(/\r?\n/).map(s => s.trim()).filter(Boolean))] : [],
        dateFilter: date.input.checked, cards: [...cards.values()].map(read => read()), exports, paymentReport: report } });
  }
  form.onsubmit = async e => {
    e.preventDefault();
    try { const preset = draft(); save.disabled = true; await callbacks.save(preset); }
    catch (err) { message.textContent = err instanceof Error ? err.message : String(err); }
    finally { save.disabled = false; }
  };
  share.onclick = () => {
    if (!form.reportValidity()) return;
    try { callbacks.share(draft()); message.textContent = "Preset file downloaded."; }
    catch (err) { message.textContent = err instanceof Error ? err.message : String(err); }
  };
  root.replaceChildren(form); name.focus();
}

// Only column references are mapped. Labels, exact-match values and report values stay literal.
function mapColumns(preset: Preset, column: (name: string) => string): Preset {
  const p = structuredClone(preset);
  const unique = (fields: string[]) => [...new Set(fields.map(column))];
  p.fields = unique(p.fields);
  if (p.fileFields) p.fileFields = unique(p.fileFields);
  if (p.equals) p.equals.field = column(p.equals.field);
  if (p.view) {
    if (p.view.statusField) p.view.statusField = column(p.view.statusField);
    for (const card of p.view.cards) if (card.field) card.field = column(card.field);
    const report = p.view.paymentReport;
    if (report) {
      for (const key of Object.keys(report) as (keyof Report)[]) {
        if (key !== "accepted" && report[key]) report[key] = column(report[key]!);
      }
    }
  }
  return p;
}

export function matchImportedColumns(root: HTMLElement, preset: Preset, columns: Entry[],
  apply: (preset: Preset) => void, close: () => void) {
  const known = new Set(columns.map(c => c.id));
  const missing = new Set<string>();
  mapColumns(preset, name => { if (!known.has(name)) missing.add(name); return name; });
  const hasDates = !!(preset.createdFrom || preset.createdThrough || (preset.view && preset.view.dateFilter !== false));
  const omitDates = !known.has("Created") && hasDates;
  if (!missing.size && !omitDates) return false;

  const form = element("form");
  const card = section("Match imported columns");
  card.append(element("p", "Choose the column in this list that corresponds to each preset field."));
  const replacements = new Map<string, HTMLSelectElement>();
  for (const name of missing) {
    const select = choice(columns, "", "Choose a column");
    select.required = true;
    card.append(field(name, select));
    replacements.set(name, select);
  }
  if (omitDates) card.append(element("p", "This list has no Created column. Opening this preset will turn off its creation-date filter."));
  const open = button("Open mapped preset", true); open.type = "submit";
  const cancel = button("Cancel"); cancel.onclick = close;
  form.onsubmit = event => {
    event.preventDefault();
    const mapped = mapColumns(preset, name => replacements.get(name)?.value ?? name);
    if (omitDates) {
      delete mapped.createdFrom;
      delete mapped.createdThrough;
      if (mapped.view) mapped.view.dateFilter = false;
    }
    apply(mapped);
  };
  card.append(open, cancel); form.append(card); root.replaceChildren(form);
  return true;
}
