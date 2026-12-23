import { siteOfPage, siteRoot, pageInSite } from "../modules/sharepoint/extraction.ts";
import { isTeamsHostname, teamsMessage, sharepointMessage, type ChatStateReply } from "../modules/teams/protocol.ts";
import { plannerMessage, type PlannerPageSummary } from "../modules/planner/protocol.ts";
import { sendToTab } from "../shared/chrome.ts";
import { inspectOutlookMail } from "../modules/outlook/page.ts";
import { OUTLOOK_MAIL_HOME, outlookMailUrl } from "../modules/outlook/site.ts";
import { MODULE_IDS, type ModuleId } from "../core/modules.ts";

export type Service = "teams" | "calendar" | "sharepoint-site" | "sharepoint" | "planner" | "todo" | "outlook";
export interface ConnectedPage { tabId: number; service: Service; title: string }
const homes = {
  teams: "https://teams.cloud.microsoft/", calendar: "https://teams.cloud.microsoft/",
  planner: "https://planner.cloud.microsoft/", todo: "https://to-do.office.com/tasks/", outlook: OUTLOOK_MAIL_HOME
};
const generation = Object.fromEntries(MODULE_IDS.map(id => [id, 0])) as Record<ModuleId, number>;
export function connectionCheck(module: ModuleId) {
  const started = generation[module];
  return () => {
    if (started !== generation[module]) throw new Error("The MCP connection changed. Reconnect and retry.");
  };
}

const pages = new Map<number, { service: Service; requested: string; title: string; observed: string }>();

function matches(service: Service, href: string): boolean {
  let url: URL;
  try { url = new URL(href); } catch { return false; }
  if (url.protocol !== "https:" || url.username || url.password || url.port) return false;
  switch (service) {
    case "teams":
    case "calendar": return isTeamsHostname(url.hostname);
    case "outlook": return !!outlookMailUrl(href);
    case "todo": return url.hostname === "to-do.office.com";
    case "planner": return ["planner.cloud.microsoft", "tasks.office.com"].includes(url.hostname);
    case "sharepoint-site": return !!siteOfPage(href);
    case "sharepoint": return url.hostname.endsWith(".sharepoint.com");
  }
}

function login(href: string) {
  try { return ["https://login.microsoftonline.com", "https://login.live.com"].includes(new URL(href).origin); }
  catch { return false; }
}

const owner = (service: Service): keyof typeof generation => service === "todo" ? "planner" : service === "calendar" ? "teams" : service === "sharepoint-site" ? "sharepoint" : service;

export function clearConnectedPages(enabled?: (id: ModuleId) => boolean) {
  for (const module of MODULE_IDS) {
    if (!enabled?.(module)) generation[module]++;
  }
  for (const [id, page] of pages) if (!enabled?.(owner(page.service))) pages.delete(id);
}

export async function connectedPages(): Promise<ConnectedPage[]> {
  const tabs = await chrome.tabs.query({});
  const result: ConnectedPage[] = [];
  for (const [id, p] of pages) {
    const tab = tabs.find(t => t.id === id);
    const href = tab?.pendingUrl || tab?.url || "";
    if (tab && (matches(p.service, href) || login(href))) {
      result.push({ tabId: id, service: p.service, title: login(href) ? "Microsoft sign-in" : (p.observed === href && p.title) || tab.title || p.service });
    } else if (!tab || tab.status === "complete") pages.delete(id);
  }
  return result;
}

export async function focusConnectedPage(tabId: number) {
  const tab = await chrome.tabs.get(tabId);
  const p = pages.get(tabId);
  const href = tab.pendingUrl || tab.url || "";
  if (!p || !(matches(p.service, href) || login(href))) throw new Error("This page is no longer connected.");
  await chrome.tabs.update(tabId, { active: true });
  await chrome.windows.update(tab.windowId, { focused: true });
}

async function probe(service: Service, tabId: number) {
  const options = { frameId: 0, timeoutMs: 700 };
  if (service === "teams" || service === "calendar") {
    const r = await sendToTab<ChatStateReply>(tabId, teamsMessage("getState"), options);
    if (r.ok && typeof r.response?.currentChat === "string") return {
      name: r.response.calendar ? "Teams Calendar" : r.response.chatOpen ? r.response.currentChat : null, calendar: !!r.response.calendar
    };
  } else if (service === "sharepoint" || service === "sharepoint-site") {
    const r = await sendToTab(tabId, sharepointMessage("getRecapContext"), options);
    if (r.ok && r.response) return { name: null };
  } else if (service !== "outlook") {
    const r = await sendToTab<PlannerPageSummary>(tabId, plannerMessage("getPageSummary"), options);
    if (r.ok && r.response?.ready && r.response.serviceType === service) return { name: r.response.name, resourceId: r.response.id, planType: r.response.planType };
  }
  return null;
}

function destination(service: Service, link: unknown): string {
  if (service === "sharepoint-site") {
    if (typeof link !== "string") throw new Error("Supply a SharePoint site URL.");
    return new URL(siteRoot(link)).href;
  }
  if (link === undefined && service !== "sharepoint") return homes[service];
  if (typeof link !== "string" || !matches(service, link)) throw new Error("Supply an HTTPS link for the requested Microsoft 365 service.");
  const url = new URL(link);
  if (service === "sharepoint" && !/\.mp4$|\/stream\.aspx$|^\/:v:\//i.test(url.pathname)) {
    throw new Error("Supply a SharePoint or Stream recording link.");
  }
  if (service === "planner" && (!/\/(?:basicplan|premiumplan|plan)\/[^/]+/i.test(url.pathname) || [...url.searchParams.keys()].some(k => /^plannerJira/i.test(k)))) {
    throw new Error("Supply a link to a Planner plan.");
  }
  if (service === "todo" && !/^\/tasks(?:\/|$)/.test(url.pathname)) throw new Error("Supply a To Do list link.");
  return url.href;
}

function resourceIdFromUrl(service: Service, href: string) {
  const path = new URL(href).pathname;
  if (service === "planner") return path.match(/\/(?:basicplan|premiumplan|plan)\/([^/]+)/i)?.[1];
  if (service === "todo") return path.match(/^\/tasks\/id\/([^/]+)/)?.[1];
}

export function rememberPage(tab: chrome.tabs.Tab, service: Service, title: string) {
  if (tab.id !== undefined && tab.url && matches(service, tab.url)) {
    const previous = pages.get(tab.id);
    const requested = previous?.service === service && previous.observed === tab.url ? previous.requested : tab.url;
    pages.set(tab.id, { service, requested, observed: tab.url, title });
  }
}

async function open(service: Service, url: string, exact: boolean, selected?: number) {
  const check = connectionCheck(owner(service));
  const tabs = await chrome.tabs.query({});
  let candidates = tabs.filter(tab => {
    const href = tab.pendingUrl || tab.url || "";
    const previous = pages.get(tab.id!);
    if (login(href)) return previous?.service === service && previous.requested === url;
    if (!matches(service, href)) return false;
    if (service === "sharepoint-site" && pageInSite(href, url)) return true;
    if (exact) return href === url || (previous?.requested === url && previous.observed === href);
    return true;
  });
  if (selected !== undefined) {
    candidates = candidates.filter(tab => tab.id === selected);
    if (!candidates.length) throw new Error("The selected tab no longer matches this destination.");
  } else if (service === "calendar") {
    // Keep an existing Teams chat intact. Only reuse a tab already on Calendar or opened for it.
    const states = await Promise.all(candidates.map(async tab => {
      const href = tab.pendingUrl || tab.url || "";
      if (login(href)) return pages.get(tab.id!)?.service === "calendar";
      return (await probe(service, tab.id!))?.calendar;
    }));
    candidates = candidates.filter((_, i) => states[i]);
  }
  check();
  if (candidates.length > 1) return { status: "choose_tab", candidates: candidates.map(t => ({ tabId: t.id, title: t.title })) };
  const reused = candidates.length > 0;
  const initial = candidates[0] ?? await chrome.tabs.create({ url, active: false });
  check();
  const id = initial.id!;
  pages.set(id, { service, requested: url, observed: initial.url || "", title: initial.title || service });
  const requestedId = exact ? resourceIdFromUrl(service, url) : undefined;
  const deadline = Date.now() + 8000;
  let calendarRequested = false;
  do {
    const tab = await chrome.tabs.get(id);
    check();
    const href = tab.pendingUrl || tab.url || "";
    if (login(href)) {
      await focusConnectedPage(id);
      return { status: "sign_in_required", tabId: id, service, reused };
    }
    if (matches(service, href) && !tab.pendingUrl) {
      if (service === "sharepoint-site" && !pageInSite(href, url)) {
        pages.delete(id);
        return { status: "destination_changed", service, tabId: id };
      }
      if (service === "outlook") {
        const origin = new URL(href).origin;
        const access = await chrome.permissions.contains({ origins: [origin + "/*"] });
        check();
        if (!access) {
          return { status: "permission_required", tabId: id, service, reused, message: "Grant access from M365 Tools → Outlook Mail." };
        }
        const [frame] = await chrome.scripting.executeScript({
          target: { tabId: id, frameIds: [0] }, world: "ISOLATED", func: inspectOutlookMail, args: [origin, 0, "snapshot"]
        });
        check();
        if (frame?.result?.ready) {
          rememberPage(tab, service, "Outlook Mail");
          return { status: "ready", tabId: id, service, reused, title: "Outlook Mail", url: origin + "/mail/" };
        }
      }
      const state = await probe(service, id);
      check();
      const observedId = state?.resourceId || resourceIdFromUrl(service, href);
      if (requestedId && observedId && requestedId !== observedId) {
        pages.delete(id);
        return { status: "destination_changed", service, tabId: id };
      }
      if (state && (!requestedId || state.resourceId) && (service !== "calendar" || state.calendar)) {
        const title = state.name || tab.title || service;
        pages.set(id, { service, requested: url, observed: href, title });
        return { status: "ready", tabId: id, service, reused, title, url: href, ...state };
      }
      if (state && service === "calendar" && !calendarRequested) {
        const r = await sendToTab<{ok: boolean}>(id, teamsMessage("meetings:calendar"), { frameId: 0, timeoutMs: 3500 });
        calendarRequested = !!(r.ok && r.response?.ok);
      }
    } else if (href && href !== "about:blank" && !matches(service, href) && tab.status === "complete") {
      pages.delete(id);
      return { status: "redirected", tabId: id, service, reused };
    }
    await new Promise(resolve => setTimeout(resolve, 200));
  } while (Date.now() < deadline);
  return { status: "loading", tabId: id, service, reused, message: "Retry with this tabId when the page has loaded." };
}

// Simultaneous requests for the same destination share the initial tab creation.
const opening = new Map<string, ReturnType<typeof open>>();
export function openServicePage(service: Service, input: Record<string, unknown>) {
  const href = destination(service, input.url);
  const tabId = typeof input.tabId === "number" ? input.tabId : undefined;
  const key = JSON.stringify([service, href, tabId]);
  const pending = opening.get(key);
  if (pending) return pending;
  const operation = open(service, href, input.url !== undefined, tabId).finally(() => opening.delete(key));
  opening.set(key, operation);
  return operation;
}
