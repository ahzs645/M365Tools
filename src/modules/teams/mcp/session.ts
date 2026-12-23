import type { BackgroundContext } from "../../../background/types.ts";
import { isTeamsHostname } from "../protocol.ts";
import { pickHeaders, retryAfterMs, serviceOf, tokenIssuedAt, tokenOid, type Service } from "../lib/teamsWebParsers.mjs";
import { matchingTabs, optionalTabId, resolveTab } from "./shared.ts";

const teamsHosts = ["https://teams.cloud.microsoft/*", "https://teams.microsoft.com/*", "https://*.teams.microsoft.com/*"];
const serviceHosts = [...teamsHosts, "https://substrate.office.com/*"];
const services: Service[] = ["csa", "chatsvc", "mt", "substrate"];
const prefix = "teams-live:";
const freshFor = 45 * 60 * 1000;

interface Capture {
  base: string;
  headers: Record<string, string>;
  at: number;
}
interface TabSession {
  origin: string;
  account: string;
  generation: string;
  issuedAt: number | null;
  captures: Partial<Record<Service, Capture>>;
}
type Request = { service: Service; path: string; body?: object };

let queue = Promise.resolve();
const cooldowns = new Map<string, number>();
const key = (tabId: number) => prefix + tabId;
const teamsOrigin = (url: string | undefined) => {
  try {
    const parsed = new URL(url ?? "");
    return parsed.protocol === "https:" && isTeamsHostname(parsed.hostname) && !parsed.port ? parsed.origin : null;
  } catch {
    return null;
  }
};

function enqueue(work: () => Promise<void>) {
  queue = queue.then(work).catch(() => {});
}

async function getSession(tabId: number): Promise<TabSession | undefined> {
  await queue;
  return (await chrome.storage.session.get(key(tabId)))[key(tabId)];
}

export function installTeamsSessions(context: BackgroundContext) {
  chrome.webRequest.onBeforeSendHeaders.addListener(details => {
    if (!context.isEnabled("teams") || details.tabId < 0) return;
    const origin = teamsOrigin(details.initiator);
    const service = serviceOf(details.url);
    const headers = pickHeaders(details.requestHeaders);
    if (!origin || !service || !headers) return;
    if (service.service !== "substrate" && !teamsOrigin(service.base)) return;
    const account = tokenOid(headers) ?? service.oid;
    // Without a named account, a captured login cannot be associated with a tab's existing account.
    if (!account) return;
    const issuedAt = tokenIssuedAt(headers);
    enqueue(async () => {
      const tab = await chrome.tabs.get(details.tabId);
      if (teamsOrigin(tab.url) !== origin || tab.pendingUrl || !context.isEnabled("teams")) return;
      const storageKey = key(details.tabId);
      const existing = (await chrome.storage.session.get(storageKey))[storageKey] as TabSession | undefined;
      const at = Date.now();
      const switched = !existing || existing.origin !== origin || existing.account !== account;
      if (existing && switched && issuedAt !== null && existing.issuedAt !== null && issuedAt < existing.issuedAt) return;
      const session: TabSession = switched
        ? { origin, account, issuedAt, generation: crypto.randomUUID(), captures: {} }
        : existing;
      if (issuedAt !== null && (session.issuedAt === null || issuedAt > session.issuedAt)) session.issuedAt = issuedAt;
      const old = session.captures[service.service];
      if (old && old.base === service.base && JSON.stringify(old.headers) === JSON.stringify(headers) && at - old.at < 60_000) return;
      session.captures[service.service] = { base: service.base, headers, at };
      await chrome.storage.session.set({ [storageKey]: session });
    });
  }, { urls: serviceHosts, types: ["xmlhttprequest"] }, ["requestHeaders", "extraHeaders"]);
  chrome.tabs.onRemoved.addListener(tabId => enqueue(() => chrome.storage.session.remove(key(tabId))));
  chrome.tabs.onUpdated.addListener((tabId, change) => {
    if (change.url && !teamsOrigin(change.url)) enqueue(() => chrome.storage.session.remove(key(tabId)));
  });
  context.onSettingsChanged((next, previous) => {
    if (!next.modules.teams && previous.modules.teams) enqueue(async () => {
      const saved = await chrome.storage.session.get(null);
      await chrome.storage.session.remove(Object.keys(saved).filter(storageKey => storageKey.startsWith(prefix)));
      cooldowns.clear();
    });
  });
}

export async function teamsSessionStatus() {
  const tabs = await matchingTabs(url => !!teamsOrigin(url));
  return {
    tabs: await Promise.all(tabs.map(async tab => {
      const session = await getSession(tab.id!);
      return {
        tabId: tab.id,
        title: tab.title,
        services: services.filter(service => {
          const capture = session?.captures[service];
          return session?.origin === teamsOrigin(tab.url) && !!capture && Date.now() - capture.at < freshFor;
        })
      };
    }))
  };
}

async function fetchInTeams(origin: string, url: string, headers: Record<string, string>, cutoff: number, body: object | null) {
  if (location.origin !== origin) return { error: "The selected tab is no longer on the expected site." };
  const remaining = cutoff - Date.now();
  if (remaining < 1) return { error: "The read deadline passed before the selected tab could answer." };
  try {
    const response = await fetch(url, {
      method: body ? "POST" : "GET",
      credentials: "include",
      redirect: "error",
      headers: body ? { ...headers, "content-type": "application/json" } : headers,
      body: body ? JSON.stringify(body) : undefined,
      signal: AbortSignal.timeout(remaining)
    });
    const retryAfter = response.headers.get("retry-after");
    if (!response.ok) return { status: response.status, retryAfter };
    return { status: response.status, data: await response.json() as unknown };
  } catch (error) {
    return { error: error instanceof Error ? error.message : "The request failed." };
  }
}

const sessionHelp = (service: Service) => service === "substrate"
  ? "Use the search box in the selected Teams tab once, then try again."
  : "Use or reload the selected Teams tab to refresh its sign-in, then try again.";

export async function selectTeamsSession(input: Record<string, unknown>, deadline = Date.now() + 26_000) {
  const tab = await resolveTab(optionalTabId(input), url => !!teamsOrigin(url), "Teams");
  const tabId = tab.id!;
  const origin = teamsOrigin(tab.url);
  const session = await getSession(tabId);
  if (!session || origin !== session.origin || tab.pendingUrl) {
    throw new Error("The selected Teams tab has no captured sign-in. Use or reload Teams, then try again.");
  }
  async function check() {
    const current = await getSession(tabId);
    if (!current || current.origin !== session!.origin || current.generation !== session!.generation || current.account !== session!.account) {
      throw new Error("The Teams sign-in changed during this read. Start again in the correct tab.");
    }
    return current;
  }
  return {
    tabId, account: session.account, generation: session.generation, deadline, check,
    async request({ service, path, body }: Request): Promise<unknown> {
      const current = await check();
      const capture = current.captures[service];
      if (!capture || Date.now() - capture.at >= freshFor) throw new Error(sessionHelp(service));
      const target = new URL(capture.base + path);
      if (target.origin !== new URL(capture.base).origin || !target.href.startsWith(capture.base + "/")) {
        throw new Error("Teams returned an invalid service address.");
      }
      const gate = [tabId, service, capture.base].join(":");
      const wait = (cooldowns.get(gate) ?? 0) - Date.now();
      if (wait > 0) throw new Error(`Teams is throttling this service. Retry in ${Math.ceil(wait / 1000)} seconds.`);
      cooldowns.delete(gate);
      const [frame] = await chrome.scripting.executeScript({
        target: { tabId, frameIds: [0] }, world: "ISOLATED", func: fetchInTeams,
        args: [session.origin, target.href, capture.headers, Math.min(deadline, Date.now() + 8_000), body ?? null]
      });
      await check();
      const result = frame?.result;
      if (result?.status === 429) {
        const retry = retryAfterMs(result.retryAfter ?? null);
        cooldowns.set(gate, Date.now() + retry);
        throw new Error(`Teams is throttling this service. Retry in ${Math.ceil(retry / 1000)} seconds.`);
      }
      if (result?.status === 401 || result?.status === 403) throw new Error(`Teams returned HTTP ${result.status}. ${sessionHelp(service)}`);
      if (result?.data === undefined) throw new Error(result?.error ?? `Teams returned HTTP ${result?.status ?? "unknown"}.`);
      return result.data;
    }
  };
}
export type TeamsSession = Awaited<ReturnType<typeof selectTeamsSession>>;

export async function fetchMeetingTranscript(url: URL, deadline: number) {
  const origin = url.origin;
  const tab = await resolveTab(undefined, href => {
    try { return new URL(href ?? "").origin === origin; } catch { return false; }
  }, `SharePoint tab on ${url.hostname}`);
  const [frame] = await chrome.scripting.executeScript({
    target: { tabId: tab.id!, frameIds: [0] }, world: "ISOLATED", func: fetchInTeams,
    args: [origin, url.href, { Accept: "application/json" }, Math.min(deadline, Date.now() + 8_000), null]
  });
  const result = frame?.result;
  if (result?.data === undefined) throw new Error(result?.error ?? `SharePoint returned HTTP ${result?.status ?? "unknown"} while reading the transcript.`);
  return result.data;
}
