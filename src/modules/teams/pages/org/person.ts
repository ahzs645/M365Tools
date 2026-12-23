import { formatError } from "../../../../core/errors.ts";
import type { Person } from "../../lib/teamsWebParsers.mjs";
import type { directoryProfile } from "../../org/profile.ts";
import { classifyUrl } from "../../protocol.ts";
import type { Profile } from "./directory.ts";
import { element } from "./elements.ts";
import { orgRequest } from "./graphControls.ts";
import type { Snapshot } from "./snapshot.ts";

type DirectoryPerson = Awaited<ReturnType<typeof directoryProfile>>;

function teamsProfile(person: Person): Profile {
  return {
    name: person.name || person.email || "Directory profile", email: person.email || "", principalName: person.principalName || "",
    title: person.jobTitle || "", department: person.department || "", company: person.company || "", office: person.office || "",
    userType: "", enabled: null
  };
}

function personItem(person: Profile, open: () => void): HTMLLIElement {
  const item = document.createElement("li");
  const button = document.createElement("button");
  button.type = "button";
  button.className = "person-result";
  const name = document.createElement("strong");
  name.textContent = person.name;
  const details = document.createElement("span");
  details.className = "meta";
  details.textContent = [person.title, person.department, person.company, person.email].filter(Boolean).join(" · ");
  button.append(name, details);
  button.addEventListener("click", open);
  item.append(button);
  return item;
}

export function mountPersonDetails() {
  const dialog = element<HTMLDialogElement>("person-details");
  const teamsLink = element<HTMLAnchorElement>("person-teams");
  const managers = element("person-managers");
  const reports = element("person-reports");
  const relationships = element("person-relationships");
  const reportStatus = element("person-reporting-status");
  let detailVersion = 0;

  function message(text: string): void {
    reportStatus.textContent = text;
    reportStatus.hidden = !text;
  }

  function details(person: Profile, source: string): void {
    element("person-source").textContent = source;
    element("person-name").textContent = person.name;
    element("person-title").textContent = person.title || "Job title unavailable";
    const fields = element("person-fields");
    fields.replaceChildren();
    for (const [label, value] of [["Department", person.department], ["Company", person.company], ["Office", person.office], ["Work email", person.email]]) {
      if (!value) continue;
      const name = document.createElement("dt");
      const description = document.createElement("dd");
      name.textContent = label;
      description.textContent = value;
      fields.append(name, description);
    }
    const address = person.principalName || person.email;
    teamsLink.hidden = !/^[^\s,?&#@]+@[^\s,?&#@]+$/.test(address);
    if (!teamsLink.hidden) {
      const url = new URL("https://teams.microsoft.com/l/chat/0/0");
      url.searchParams.set("users", address);
      teamsLink.href = url.href;
    } else {
      teamsLink.removeAttribute("href");
    }
    if (!dialog.open) dialog.showModal();
  }

  function showItems(list: HTMLElement, people: Profile[] | null, fallback: string, snapshot: Snapshot): void {
    if (people?.length) {
      list.replaceChildren(...people.map(person => personItem(person, () => void showDirectory(person, snapshot))));
      return;
    }
    const item = document.createElement("li");
    item.className = "meta";
    item.textContent = people ? fallback : "Relationship data unavailable";
    list.replaceChildren(item);
  }

  async function showDirectory(person: Profile, snapshot: Snapshot): Promise<void> {
    const version = ++detailVersion;
    const source = snapshot.source.type === "graph" ? "Microsoft Graph directory" : "Imported directory";
    details(person, source);
    relationships.hidden = true;
    if (snapshot.source.type === "csv") {
      message("Connect and sync Microsoft Graph to see reporting lines here.");
      return;
    }
    message("Looking up reporting relationships…");
    try {
      const result = await orgRequest<DirectoryPerson>("org:profile", {
        person: person.objectId || person.principalName || person.email || person.name, snapshotId: snapshot.id
      });
      if (version !== detailVersion || !dialog.open) return;
      details(result.person, source);
      message(result.notice);
      if (result.reporting) {
        showItems(managers, result.reporting.managers, "No manager recorded", snapshot);
        showItems(reports, result.reporting.directReports, "No direct reports recorded", snapshot);
        element("more-reports").hidden = !result.reporting.moreDirectReports;
        relationships.hidden = false;
      }
    } catch (error) {
      if (version === detailVersion && dialog.open) message(formatError(error));
    }
  }

  dialog.addEventListener("close", () => { detailVersion++; });
  const form = element<HTMLFormElement>("people-search-form");
  const query = element<HTMLInputElement>("people-query");
  const find = element<HTMLButtonElement>("people-search");
  const tabs = element<HTMLSelectElement>("people-teams-tab");
  const scope = element<HTMLInputElement>("people-scope");
  const status = element("people-search-status");
  const results = element("people-matches");
  let tabLoad = 0;

  async function listTabs(): Promise<void> {
    const version = ++tabLoad;
    const open = (await chrome.tabs.query({})).filter(tab => tab.id !== undefined && classifyUrl(tab.url).site === "teams")
      .sort((a, b) => (b.lastAccessed ?? 0) - (a.lastAccessed ?? 0));
    if (version !== tabLoad) return;
    const selected = tabs.value;
    tabs.replaceChildren(...open.map(tab => new Option(tab.title || "Microsoft Teams", String(tab.id))));
    if (open.some(tab => String(tab.id) === selected)) tabs.value = selected;
    element("people-tab-field").hidden = open.length < 2;
  }

  function updateTabs(): void { void listTabs().catch(() => {}); }
  updateTabs();
  window.addEventListener("focus", updateTabs);

  form.addEventListener("submit", async event => {
    event.preventDefault();
    if (find.disabled || !query.value.trim()) return;
    find.disabled = true;
    status.textContent = "Searching Teams…";
    results.hidden = true;
    results.replaceChildren();
    const organizationOnly = scope.checked;
    try {
      const { items } = await orgRequest<{ items: Person[] }>("liveBrowse", {
        tool: "teams_find_people", input: { query: query.value.trim(), organizationOnly, limit: 15, ...(tabs.value ? { tabId: Number(tabs.value) } : {}) }
      });
      status.textContent = items.length ? `${items.length} ${items.length === 1 ? "match" : "matches"} from Teams.` :
        organizationOnly ? "Teams returned no matches marked as organization users. Check the spelling or clear Organization only to see all returned contacts." : "Teams returned no matches.";
      results.replaceChildren(...items.map(item => {
        const person = teamsProfile(item);
        return personItem(person, () => {
          detailVersion++;
          details(person, "Teams people search");
          relationships.hidden = true;
          message("Open the person’s profile in Teams and choose Organization to browse their reporting lines.");
        });
      }));
      results.hidden = !items.length;
    } catch (error) {
      status.textContent = formatError(error);
    } finally {
      find.disabled = false;
    }
  });

  return showDirectory;
}
