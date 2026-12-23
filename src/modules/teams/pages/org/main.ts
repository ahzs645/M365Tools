import "../shared/tokens.css";
import "./org.css";
import { formatError } from "../../../../core/errors.ts";
import { followShellTheme } from "../shared/theme.ts";
import { mountComparison } from "./comparison.ts";
import { directoryOrder, groupKey, groupsOf, orderGroups, readDirectory, searchProfiles, type DirectoryGroup, type Profile, type SearchField } from "./directory.ts";
import { downloadDirectory, isExportKind, type ExportKind } from "./downloads.ts";
import { columnHeading, count, element } from "./elements.ts";
import { mountGraphControls, orgRequest } from "./graphControls.ts";
import { mountPersonDetails } from "./person.ts";
import { AZURE_USERS_URL, ENTRA_USERS_URL } from "./portal.ts";
import { clearSnapshot, csvBatches, DIRECTORY_CHANGED, readSnapshot, replaceSnapshot, type Snapshot } from "./snapshot.ts";

followShellTheme();

const viewButtons = {
  positions: element<HTMLButtonElement>("view-positions"),
  departments: element<HTMLButtonElement>("view-departments"),
  people: element<HTMLButtonElement>("view-people"),
  authorities: element<HTMLButtonElement>("view-authorities")
};
type View = keyof typeof viewButtons;
const file = element<HTMLInputElement>("csv");
const pick = element<HTMLButtonElement>("pick");
const clear = element<HTMLButtonElement>("clear");
const query = element<HTMLInputElement>("query");
const searchField = element<HTMLSelectElement>("search-field");
const department = element<HTMLSelectElement>("department");
const company = element<HTMLSelectElement>("company");
const members = element<HTMLInputElement>("enabled-members");
const removeTitle = element<HTMLButtonElement>("remove-title");
const reset = element<HTMLButtonElement>("reset");
const previous = element<HTMLButtonElement>("previous");
const next = element<HTMLButtonElement>("next");
const status = element("import-status");
const pageSize = 40;

element<HTMLAnchorElement>("entra").href = ENTRA_USERS_URL;
element<HTMLAnchorElement>("azure").href = AZURE_USERS_URL;

let profiles: Profile[] = [];
let snapshot: Snapshot | null = null;
let title: DirectoryGroup | undefined;
let view: View = "positions";
let page = 0;
let searchTimer: number | undefined;
let loadVersion = 0;
const showPerson = mountPersonDetails();

const comparison = mountComparison((jobTitle, companyKey, membersOnly) => {
  title = { key: groupKey(jobTitle), label: jobTitle, count: 0 };
  company.value = filterValue(companyKey);
  department.value = "";
  searchField.value = "all";
  query.value = "";
  members.checked = membersOnly;
  showView("people");
  viewButtons.people.focus();
});

function importStatus(message: string, error = false): void {
  status.textContent = message;
  status.hidden = !message;
  status.classList.toggle("error", error);
}

const filterValue = (key: string) => `group:${key}`;
const selectedKey = (select: HTMLSelectElement) => select.value ? select.value.slice("group:".length) : undefined;

function setOptions(select: HTMLSelectElement, items: DirectoryGroup[], all: string, missing: string, preserve: boolean): void {
  const selected = preserve ? select.value : "";
  const ordered = [...items].sort((a, b) => directoryOrder.compare(a.label, b.label));
  select.replaceChildren(new Option(all, ""));
  const options = document.createDocumentFragment();
  for (const group of ordered) options.append(new Option(group.label || missing, filterValue(group.key)));
  select.append(options);
  select.value = [...select.options].some(option => option.value === selected) ? selected : "";
}

function selectDirectory(imported: Profile[], preserve = false): void {
  profiles = imported;
  const titles = groupsOf(profiles, "title");
  const departments = groupsOf(profiles, "department");
  const companies = groupsOf(profiles, "company");
  const hasMembership = profiles.some(profile => profile.enabled !== null && groupKey(profile.userType) === "member");
  element("total-accounts").textContent = count.format(profiles.length);
  element("total-titles").textContent = count.format(titles.filter(group => group.key).length);
  element("total-departments").textContent = count.format(departments.filter(group => group.key).length);
  element("total-companies").textContent = count.format(companies.filter(group => group.key).length);
  element("total-missing").textContent = count.format(titles.find(group => group.key === "")?.count ?? 0);
  setOptions(department, departments, "All departments", "No department", preserve);
  setOptions(company, companies, "All companies", "No company", preserve);
  element("department-field").hidden = !departments.some(group => group.key);
  element("company-field").hidden = !companies.some(group => group.key);
  element("member-field").hidden = !hasMembership;
  if (!preserve) {
    query.value = "";
    searchField.value = "all";
    title = undefined;
    view = "positions";
  }
  if (!preserve || !hasMembership) members.checked = false;
  comparison.load(profiles, companies, preserve);
  refresh();
}

function applyDirectory(next: Snapshot | null, imported: Profile[]): void {
  if (snapshot?.id === next?.id) return;
  const preserve = snapshot?.source.type === "graph" && next?.source.type === "graph" && next.source.tenantId === snapshot.source.tenantId;
  snapshot = next;
  selectDirectory(imported, preserve);
  element("directory").hidden = !next;
  element("source-file").hidden = !next;
  const source = next?.source;
  const timestamp = next ? new Date(next.savedAt).toLocaleString() : "";
  element("filename").textContent = source ? `${source.type === "csv" ? source.name : "Microsoft Graph"} · Saved ${timestamp}` : "";
}

async function loadDirectory(): Promise<void> {
  const version = ++loadVersion;
  const current = await readSnapshot();
  if (version === loadVersion) applyDirectory(current?.snapshot ?? null, current?.profiles ?? []);
}

function showView(value: View): void {
  view = value;
  refresh();
}

function rowWith(values: (string | HTMLElement)[]): HTMLTableRowElement {
  const row = document.createElement("tr");
  for (const value of values) {
    const cell = row.insertCell();
    if (typeof value === "string") cell.textContent = value;
    else cell.append(value);
  }
  return row;
}

function groupRow(group: DirectoryGroup, positions: boolean): HTMLTableRowElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "drill-down";
  button.textContent = group.label || (positions ? "No job title" : "No department");
  button.addEventListener("click", () => {
    if (positions) {
      title = group;
      showView("people");
    } else {
      department.value = filterValue(group.key);
      showView("positions");
    }
    viewButtons[view].focus();
  });
  return rowWith([button, count.format(group.count)]);
}

function render(): void {
  for (const [name, button] of Object.entries(viewButtons)) button.setAttribute("aria-pressed", String(name === view));
  element("browse-directory").hidden = view === "authorities";
  comparison.show(view === "authorities");
  if (view === "authorities") return;
  const departmentKey = selectedKey(department);
  const companyKey = selectedKey(company);
  const matches = searchProfiles(profiles, {
    query: query.value, field: searchField.value as SearchField, title: title?.key, department: departmentKey, company: companyKey,
    enabledMembers: members.checked
  });
  const positions = view === "positions";
  const people = view === "people";
  const groups = people ? [] : groupsOf(matches, positions ? "title" : "department").sort(orderGroups);
  const total = people ? matches.length : groups.length;
  const pages = Math.max(1, Math.ceil(total / pageSize));
  page = Math.min(page, pages - 1);
  const start = page * pageSize;
  const end = Math.min(start + pageSize, total);

  element("results-table").setAttribute("aria-label", viewButtons[view].textContent ?? "Directory results");
  removeTitle.hidden = !title;
  if (title) {
    const label = title.label || "No job title";
    removeTitle.textContent = `${label} ×`;
    removeTitle.setAttribute("aria-label", `Remove job title filter: ${label}`);
  }
  reset.disabled = !query.value && searchField.value === "all" && !department.value && !company.value && !title && !members.checked;

  const columns = people ? ["Name", "Job title", "Company", "Department", "Office"] : [positions ? "Job title" : "Department", "Accounts"];
  element("columns").replaceChildren(...columns.map(columnHeading));
  const rows = people ? matches.slice(start, end).map(profile => {
    const name = document.createElement("div");
    const primary = document.createElement("button");
    primary.type = "button";
    primary.className = "drill-down";
    primary.textContent = profile.name;
    primary.addEventListener("click", () => { if (snapshot) void showPerson(profile, snapshot); });
    name.append(primary);
    if (profile.email && profile.email !== profile.name) {
      const email = document.createElement("div");
      email.className = "meta";
      email.textContent = profile.email;
      name.append(email);
    }
    return rowWith([name, profile.title || "—", profile.company || "—", profile.department || "—", profile.office || "—"]);
  }) : groups.slice(start, end).map(group => groupRow(group, positions));
  element("rows").replaceChildren(...rows);
  element("table-wrap").hidden = !total;
  const empty = element("empty-results");
  empty.hidden = !!total;
  empty.textContent = profiles.length ? "No accounts match these filters." : "This snapshot contains no directory accounts.";
  const matching = `${count.format(matches.length)} matching ${matches.length === 1 ? "account" : "accounts"}`;
  const groupCount = groups.filter(group => group.key).length;
  const unit = positions ? "job title" : "department";
  const groupSummary = `${count.format(groupCount)} ${unit}${groupCount === 1 ? "" : "s"}`;
  element("result-status").textContent = total ? (people ? matching : `${groupSummary} · ${matching}`) : "";
  element("pagination").hidden = pages <= 1;
  element("page-number").textContent = `Page ${count.format(page + 1)} of ${count.format(pages)}`;
  previous.disabled = page === 0;
  next.disabled = page + 1 >= pages;
}

function refresh(): void {
  window.clearTimeout(searchTimer);
  page = 0;
  render();
}

for (const name of Object.keys(viewButtons) as View[]) {
  viewButtons[name].addEventListener("click", () => showView(name));
}
query.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(refresh, 120);
});
for (const control of [department, company, members, searchField]) control.addEventListener("change", refresh);
removeTitle.addEventListener("click", () => {
  title = undefined;
  refresh();
  viewButtons[view].focus();
});
reset.addEventListener("click", () => {
  title = undefined;
  query.value = "";
  searchField.value = "all";
  department.value = "";
  company.value = "";
  members.checked = false;
  refresh();
  query.focus();
});
previous.addEventListener("click", () => { page--; render(); });
next.addEventListener("click", () => { page++; render(); });

pick.addEventListener("click", () => file.click());
file.addEventListener("change", async () => {
  const selected = file.files?.[0];
  if (!selected || pick.disabled) return;
  file.value = "";
  pick.disabled = clear.disabled = true;
  importStatus("Reading directory CSV…");
  try {
    const bytes = new Uint8Array(await selected.arrayBuffer());
    let encoding = "utf-8";
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) encoding = "utf-16le";
    if (bytes[0] === 0xFE && bytes[1] === 0xFF) encoding = "utf-16be";
    const { profiles: imported, skipped } = readDirectory(new TextDecoder(encoding).decode(bytes));
    const saved = await replaceSnapshot({ type: "csv", name: selected.name }, csvBatches(imported));
    loadVersion++;
    applyDirectory(saved, imported);
    importStatus(skipped ? `${count.format(skipped)} duplicate or unidentified CSV ${skipped === 1 ? "record was" : "records were"} skipped.` : "");
    query.focus();
  } catch (error) {
    importStatus(formatError(error), true);
  } finally {
    pick.disabled = clear.disabled = false;
  }
});

clear.addEventListener("click", async () => {
  pick.disabled = clear.disabled = true;
  try {
    await clearSnapshot();
    loadVersion++;
    applyDirectory(null, []);
    importStatus("");
    pick.focus();
  } catch (error) {
    importStatus(formatError(error), true);
  } finally {
    pick.disabled = clear.disabled = false;
  }
});

async function exportCsv(kind: ExportKind, requiredSnapshot?: string): Promise<number> {
  importStatus("Preparing the full CSV…");
  // Read a pinned snapshot when the MCP call originates in another tab.
  const current = requiredSnapshot ? await readSnapshot(requiredSnapshot) : snapshot && { snapshot, profiles };
  if (!current) throw new Error("This directory snapshot changed. Start the download again.");
  const downloadId = await downloadDirectory(kind, current.snapshot, current.profiles);
  importStatus("CSV download started in Chrome.");
  return downloadId;
}

const downloads = element<HTMLDetailsElement>("downloads");
for (const button of downloads.querySelectorAll("button")) {
  button.addEventListener("click", () => {
    const kind = button.dataset.kind;
    if (!isExportKind(kind)) return;
    downloads.open = false;
    void exportCsv(kind).catch(error => importStatus(formatError(error), true));
  });
}

const changes = new BroadcastChannel(DIRECTORY_CHANGED);
let updateConnection: (() => Promise<void>) | undefined;
changes.onmessage = () => {
  void loadDirectory().catch(error => importStatus(formatError(error), true));
  void updateConnection?.();
};

const params = new URLSearchParams(location.search);
const download = params.get("download");
const pinned = params.get("snapshot");
const requestId = params.get("receipt");
if (isExportKind(download) && pinned && requestId) {
  history.replaceState(null, "", location.pathname);
  void exportCsv(download, pinned).then(
    downloadId => orgRequest("org:downloadResult", { requestId, downloadId }),
    error => {
      const message = formatError(error);
      importStatus(message, true);
      return orgRequest("org:downloadResult", { requestId, error: message });
    }
  ).catch(error => importStatus(formatError(error), true));
} else {
  updateConnection = mountGraphControls();
  void loadDirectory().catch(error => importStatus(formatError(error), true));
}
