import { authorityPositions, groupKey, orderGroups, searchProfiles, type DirectoryGroup, type Profile } from "./directory.ts";
import { columnHeading, count, element } from "./elements.ts";

const defaultCompanies = 8;
const maxCompanies = 12;
const pageSize = 25;

export function mountComparison(drill: (title: string, company: string, enabledMembers: boolean) => void) {
  const query = element<HTMLInputElement>("comparison-query");
  const onlyShared = element<HTMLInputElement>("only-shared");
  const members = element<HTMLInputElement>("compare-members");
  const choices = element("company-choices");
  const prev = element<HTMLButtonElement>("comparison-previous");
  const next = element<HTMLButtonElement>("comparison-next");
  let selected = new Set<string>();
  let companies: DirectoryGroup[] = [];
  let profiles: Profile[] = [];
  let page = 0;
  let active = false;
  let searchTimer: number | undefined;

  function resetPage(): void {
    page = 0;
    window.clearTimeout(searchTimer);
    render();
  }

  function companyOptions(): void {
    for (const label of choices.querySelectorAll("label")) label.remove();
    for (const company of companies) {
      const label = document.createElement("label");
      label.className = "check-option";
      const input = document.createElement("input");
      input.type = "checkbox";
      input.value = company.key;
      input.checked = selected.has(company.key);
      input.addEventListener("change", () => {
        if (input.checked) selected.add(company.key);
        else selected.delete(company.key);
        resetPage();
      });
      label.append(input, company.label);
      choices.append(label);
    }
  }

  function render(): void {
    if (!active) return;
    element("no-companies").hidden = companies.length > 0;
    element("comparison-data").hidden = !companies.length;
    if (!companies.length) return;
    for (const input of choices.querySelectorAll("input")) input.disabled = !input.checked && selected.size >= maxCompanies;
    const displayed = companies.filter(company => selected.has(company.key));
    element("selected-companies").textContent = `Companies (${displayed.length} selected)`;

    const matches = searchProfiles(profiles, { query: query.value, field: "title", enabledMembers: members.checked });
    const known = authorityPositions(matches, selected);
    const shared = known.filter(position => position.companies.size > 1);
    const positions = onlyShared.checked ? shared : known;
    const totals = new Map(displayed.map(company => [company.key, 0]));
    let maxCell = 1;
    for (const position of positions) {
      for (const [key, accounts] of position.companies) {
        totals.set(key, (totals.get(key) ?? 0) + accounts);
        maxCell = Math.max(maxCell, accounts);
      }
    }
    element("authority-chart").hidden = !positions.length;
    const maxBar = Math.max(1, ...totals.values());
    const bars = element("authority-bars");
    bars.replaceChildren(...displayed.map(company => {
      const item = document.createElement("li");
      const name = document.createElement("span");
      const value = document.createElement("strong");
      const bar = document.createElement("span");
      const accounts = totals.get(company.key) ?? 0;
      name.textContent = company.label;
      value.textContent = count.format(accounts);
      bar.className = "chart-bar";
      bar.style.setProperty("--share", `${100 * accounts / maxBar}%`);
      bar.setAttribute("aria-hidden", "true");
      item.append(name, bar, value);
      return item;
    }));

    const pages = Math.max(1, Math.ceil(positions.length / pageSize));
    page = Math.min(page, pages - 1);
    element("matrix-wrap").hidden = !positions.length;
    element("matrix-columns").replaceChildren(...["Job title", ...displayed.map(company => company.label)].map(columnHeading));
    element("matrix-rows").replaceChildren(...positions.slice(page * pageSize, (page + 1) * pageSize).map(position => {
      const row = document.createElement("tr");
      const heading = document.createElement("th");
      heading.scope = "row";
      heading.textContent = position.title;
      row.append(heading);
      for (const company of displayed) {
        const accounts = position.companies.get(company.key) ?? 0;
        const cell = row.insertCell();
        if (accounts) {
          const button = document.createElement("button");
          button.type = "button";
          button.className = "matrix-value";
          button.textContent = count.format(accounts);
          button.style.setProperty("--share", `${12 + 46 * Math.sqrt(accounts / maxCell)}%`);
          button.setAttribute("aria-label", `${count.format(accounts)} matching accounts for ${position.title} at ${company.label}`);
          button.addEventListener("click", () => drill(position.title, company.key, members.checked));
          cell.append(button);
        } else {
          cell.textContent = "0";
        }
      }
      return row;
    }));

    const status = element("comparison-status");
    if (!displayed.length) status.textContent = "Choose companies to compare.";
    else if (onlyShared.checked && displayed.length < 2) status.textContent = "Select at least two companies to see shared titles.";
    else if (!positions.length) status.textContent = onlyShared.checked ? "No shared titles match the current filters." : "No titles match the current filters.";
    else status.textContent = `${count.format(positions.length)} ${positions.length === 1 ? "title" : "titles"} shown · ${count.format(shared.length)} shared across two or more companies`;
    element("comparison-pagination").hidden = pages <= 1;
    element("comparison-page").textContent = `Page ${count.format(page + 1)} of ${count.format(pages)}`;
    prev.disabled = page === 0;
    next.disabled = page + 1 >= pages;
  }

  query.addEventListener("input", () => {
    window.clearTimeout(searchTimer);
    searchTimer = window.setTimeout(resetPage, 120);
  });
  onlyShared.addEventListener("change", resetPage);
  members.addEventListener("change", resetPage);
  prev.addEventListener("click", () => { page--; render(); });
  next.addEventListener("click", () => { page++; render(); });

  return {
    show(visible: boolean) {
      active = visible;
      element("authority-comparison").hidden = !visible;
      if (visible) render();
    },
    load(data: Profile[], available: DirectoryGroup[], preserve: boolean) {
      profiles = data;
      companies = available.filter(company => company.key).sort(orderGroups);
      selected = new Set(companies.filter(company => preserve && selected.has(company.key)).map(company => company.key));
      if (!selected.size) selected = new Set(companies.slice(0, defaultCompanies).map(company => company.key));
      if (!preserve) { query.value = ""; onlyShared.checked = true; members.checked = false; }
      const hasStatus = profiles.some(profile => profile.enabled !== null && groupKey(profile.userType) === "member");
      element("compare-member-field").hidden = !hasStatus;
      if (!hasStatus) members.checked = false;
      companyOptions();
      resetPage();
    }
  };
}
