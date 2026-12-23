import { autoRefreshMs, graphOrigins, type OrgStatus, type SyncState } from "../pages/org/connection.ts";
import type { Profile } from "../pages/org/directory.ts";
import { getSnapshot, replaceSnapshot, type Snapshot } from "../pages/org/snapshot.ts";
import { graphToken, orgConnection } from "./auth.ts";

export const usersUrl = "https://graph.microsoft.com/v1.0/users";
export const profileFields = "id,displayName,mail,userPrincipalName,jobTitle,department,officeLocation,companyName,userType,accountEnabled";
let controller: AbortController | undefined;
let state: SyncState = { state: "idle" };

export function graphProfile(user: Record<string, unknown>): Profile | null {
  const text = (key: string) => typeof user[key] === "string" ? user[key].trim() : "";
  const principalName = text("userPrincipalName");
  const email = text("mail") || principalName;
  const name = text("displayName") || email || text("id");
  if (!name) return null;
  return {
    ...(text("id") ? { objectId: text("id") } : {}),
    name, email, principalName, title: text("jobTitle"), department: text("department"), office: text("officeLocation"),
    company: text("companyName"), userType: text("userType"), enabled: typeof user.accountEnabled === "boolean" ? user.accountEnabled : null
  };
}

function retryDelay(response: Response, attempt: number): number {
  const value = response.headers.get("Retry-After");
  if (value && /^\d+$/.test(value)) return Number(value) * 1000;
  const date = value ? Date.parse(value) : NaN;
  return Number.isFinite(date) ? Math.max(0, date - Date.now()) : 1000 * 2 ** attempt;
}

async function waitBeforeRetry(ms: number, signal: AbortSignal): Promise<void> {
  const until = Date.now() + ms;
  while (Date.now() < until) {
    signal.throwIfAborted();
    await new Promise<void>((resolve, reject) => {
      const timer = setTimeout(() => {
        signal.removeEventListener("abort", abort);
        resolve();
      }, Math.max(0, Math.min(until - Date.now(), 10_000)));
      const abort = () => {
        clearTimeout(timer);
        reject(signal.reason);
      };
      signal.addEventListener("abort", abort, { once: true });
    });
    // A Chrome API call keeps the service worker available during Graph backoff.
    await orgConnection();
  }
}

export async function fetchUsers(url: string, tenantId: string, signal: AbortSignal, eventual = false): Promise<Record<string, unknown>> {
  let refresh = false;
  for (let attempt = 0; ; attempt++) {
    signal.throwIfAborted();
    const token = await graphToken(tenantId, refresh);
    const headers: Record<string, string> = { Authorization: `Bearer ${token}` };
    if (eventual) headers.ConsistencyLevel = "eventual";
    const response = await fetch(url, {
      headers, redirect: "error",
      signal: AbortSignal.any([signal, AbortSignal.timeout(20_000)])
    });
    if (response.ok) return await response.json() as Record<string, unknown>;
    if (response.status === 401 && attempt === 0) {
      refresh = true;
      continue;
    }
    refresh = false;
    if ([429, 503, 504].includes(response.status) && attempt < 5) {
      await response.body?.cancel();
      await waitBeforeRetry(retryDelay(response, attempt), signal);
      continue;
    }
    if (response.status === 403) throw new Error("Graph denied directory access. Check the approved app's delegated User.Read.All permission and tenant policy.");
    throw new Error(`Microsoft Graph could not read the directory (HTTP ${response.status}).`);
  }
}

async function* directoryPages(tenantId: string, signal: AbortSignal): AsyncGenerator<Profile[]> {
  const url = new URL(usersUrl);
  url.searchParams.set("$select", profileFields);
  url.searchParams.set("$top", "999");
  let next: string | undefined = url.href;
  const seenPages = new Set<string>();
  const seenUsers = new Set<string>();
  let count = 0;
  while (next) {
    const target = new URL(next);
    if (target.origin + target.pathname !== usersUrl || target.username || target.password || target.hash || seenPages.has(target.href)) {
      throw new Error("Microsoft Graph returned an invalid directory page link.");
    }
    seenPages.add(target.href);
    const page = await fetchUsers(target.href, tenantId, signal);
    if (!Array.isArray(page.value)) throw new Error("Microsoft Graph returned an invalid directory page.");
    const batch: Profile[] = [];
    for (const user of page.value) {
      if (!user || typeof user.id !== "string" || seenUsers.has(user.id)) continue;
      seenUsers.add(user.id);
      const profile = graphProfile(user);
      if (profile) batch.push(profile);
    }
    count += batch.length;
    state = { state: "running", count };
    const link = page["@odata.nextLink"];
    if (link != null && (typeof link !== "string" || !link)) throw new Error("Microsoft Graph returned an invalid directory page link.");
    next = typeof link === "string" ? link : undefined;
    signal.throwIfAborted();
    yield batch;
  }
  signal.throwIfAborted();
}

export async function orgStatus(): Promise<OrgStatus> {
  const [connection, snapshot] = await Promise.all([orgConnection(), getSnapshot()]);
  return { ...connection, snapshot, sync: state };
}

export async function startOrgSync(): Promise<SyncState> {
  if (controller) return state;
  const connection = await orgConnection();
  const tenant = connection.tenantId;
  if (!tenant) throw new Error("Connect Microsoft Graph in Org explorer before starting a directory sync.");
  if (!(await chrome.permissions.contains({ origins: graphOrigins }))) throw new Error("Grant the Microsoft Graph site permission again in Org explorer before syncing.");
  if (controller) return state;
  const run = new AbortController();
  controller = run;
  state = { state: "running", count: 0 };
  void replaceSnapshot({ type: "graph", tenantId: tenant }, directoryPages(tenant, run.signal)).then(
    () => { state = { state: "idle" }; },
    error => {
      state = run.signal.aborted ? { state: "idle" } : { state: "error", message: error instanceof Error ? error.message : "Directory sync failed." };
    }
  ).finally(() => { controller = undefined; });
  return state;
}

export async function refreshStaleGraph(snapshot: Snapshot | null): Promise<void> {
  if (state.state !== "idle" || snapshot?.source.type !== "graph" || Date.now() - Date.parse(snapshot.savedAt) < autoRefreshMs) return;
  const connection = await orgConnection();
  if (connection.tenantId === snapshot.source.tenantId) await startOrgSync().catch(() => undefined);
}

export function stopOrgSync(): void {
  if (controller) controller.abort();
  else state = { state: "idle" };
}
