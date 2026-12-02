import { connectionCheck, rememberPage } from "../../../background/servicePages.ts";
import { sendToTab } from "../../../shared/chrome.ts";
import { GRAPH_API, graphFetch } from "../background/api.ts";
import { isObject, type Json } from "../lib/loose.ts";
import { readCollection } from "../lib/readCollection.ts";
import { isPlannerUrl, plannerMessage, type PlannerAction, type PlannerPageSummary, type PlannerTabContext } from "../protocol.ts";

async function pageRequest<T>(id: number, action: PlannerAction, payload?: Json): Promise<T> {
  const reply = await sendToTab<T>(id, plannerMessage(action, payload), { frameId: 0, timeoutMs: 10000 });
  if (!reply.ok || !reply.response) throw new Error("The selected tab did not answer. Check that it is signed in and retry.");
  return reply.response;
}

const text = (value: unknown) => typeof value === "string" ? value.slice(0, 500) : null;

export async function readTasks(input: Json) {
  const check = connectionCheck("planner");
  const tabId = Number(input.tabId);
  const tab = await chrome.tabs.get(tabId);
  if (tab.pendingUrl || !isPlannerUrl(tab.url)) throw new Error("The selected tab has changed. Open the service page again.");
  const page = await pageRequest<PlannerPageSummary>(tabId, "getPageSummary");
  const offset = Number(input.offset ?? 0);
  const limit = Number(input.limit ?? 50);
  if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(limit) || limit < 1 || limit > 100) throw new Error("Invalid task page.");
  let name = page.name;
  let id = page.id;
  let result: { rows: Json[]; nextOffset: number | null };
  if (page.serviceType === "todo" && tab.url?.startsWith("https://to-do.office.com/")) {
    const response = await pageRequest<{success: boolean; data?: {id: string; name: string}[]; error?: string}>(tabId, "getToDoListsViaPage");
    if (!response.success || !Array.isArray(response.data)) throw new Error("Couldn't read lists in this To Do tab. Sign in, open a list, then retry.");
    const lists = response.data;
    const wanted = String(input.name ?? name ?? "").trim().toLowerCase();
    const selected = input.resourceId ?? (!input.name && id && lists.some(list => list.id === id) ? id : undefined);
    const matches = selected ? lists.filter(list => list.id === selected) : lists.filter(list => list.name.trim().toLowerCase() === wanted);
    if (matches.length !== 1) {
      return { status: matches.length > 1 || (!selected && !wanted) ? "choose_list" : "list_not_found", tabId,
        totalCandidates: matches.length || lists.length,
        candidates: (matches.length ? matches : lists).slice(0, 200).map(list => ({ resourceId: list.id, name: text(list.name) })) };
    }
    ({ id, name } = matches[0]);
    check();
    const tasks = await pageRequest<{success: boolean; data?: typeof result}>(tabId, "readToDoTaskPage", { listId: id, offset, limit });
    if (!tasks.success || !tasks.data) throw new Error("Couldn't read the selected To Do list in this tab.");
    result = tasks.data;
  } else {
    if (!id || page.planType !== "basic") throw new Error("Select a Basic plan. Premium sync tools use the bound destination.");
    if ((input.resourceId && input.resourceId !== id) || (input.name && String(input.name).toLowerCase() !== name?.toLowerCase())) {
      throw new Error("The selected tab is displaying a different plan.");
    }
    const current = await pageRequest<PlannerTabContext>(tabId, "getContext");
    if (current.planType !== "basic" || current.planId !== id || !current.token || id === "." || id === "..") {
      throw new Error("Open the Basic plan in the selected tab and wait for its tasks to load.");
    }
    const endpoint = GRAPH_API + "/planner/plans/" + encodeURIComponent(id) + "/tasks";
    result = await readCollection(endpoint, url => graphFetch(url, current.token), offset, limit);
  }
  const finalTab = await chrome.tabs.get(tabId);
  if (finalTab.url !== tab.url || finalTab.pendingUrl) throw new Error("The tab navigated during the read. Select the destination again.");
  check();
  rememberPage(tab, page.serviceType, name || "Tasks");
  return { status: "ready", tabId, resourceId: id, name, offset, nextOffset: result.nextOffset,
    tasks: result.rows.map(row => {
      const due = row.DueDate ?? row.dueDateTime;
      return {
        id: text(row.id ?? row.Id), title: text(row.title ?? row.Subject ?? row.subject),
        due: text(isObject(due) ? due.DateTime ?? due.dateTime : due),
        completed: row.percentComplete === 100 || String(row.Status ?? row.status).toLowerCase() === "completed"
      };
    }) };
}
