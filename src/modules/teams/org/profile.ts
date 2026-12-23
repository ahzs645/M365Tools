import { formatError } from "../../../core/errors.ts";
import { groupKey, type Profile } from "../pages/org/directory.ts";
import { readSnapshot } from "../pages/org/snapshot.ts";
import { orgConnection } from "./auth.ts";
import { fetchUsers, graphProfile, profileFields, usersUrl } from "./sync.ts";

const directReportLimit = 50;
const objectIdPattern = /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i;

function listedProfile(value: unknown): Profile | null {
  if (!value || typeof value !== "object") return null;
  const user = value as Record<string, unknown>;
  if (!user.displayName && !user.mail && !user.userPrincipalName) return null;
  return graphProfile(user);
}

function managerChain(value: unknown): Profile[] {
  const managers: Profile[] = [];
  const seen = new Set<string>();
  while (value && typeof value === "object") {
    const manager = listedProfile(value);
    if (!manager) break;
    const key = manager.objectId || manager.principalName || manager.name;
    if (seen.has(key)) break;
    seen.add(key);
    managers.push(manager);
    value = (value as Record<string, unknown>).manager;
  }
  return managers;
}

export async function directoryProfile(reference: unknown, snapshotId?: unknown) {
  if (typeof reference !== "string" || !reference.trim() || reference.length > 350) throw new Error("Enter a person's full directory name, email address, or account ID.");
  const data = await readSnapshot(typeof snapshotId === "string" ? snapshotId : undefined);
  if (!data) throw new Error(snapshotId ? "The directory changed. Select the person from the current snapshot." : "Sync or import a directory in Org explorer first, or use teams_find_people for a live Teams lookup.");
  const key = groupKey(reference);
  let matches = data.profiles.filter(person => [person.objectId, person.principalName, person.email].some(value => value && groupKey(value) === key));
  if (!matches.length) matches = data.profiles.filter(person => groupKey(person.name) === key);
  if (matches.length !== 1) throw new Error(matches.length ? "Multiple directory profiles match. Use the account ID or sign-in address from the people search." : "No profile matches. Search for the person first and use their exact directory name or sign-in address.");
  const [person] = matches;
  const snapshot = data.snapshot;
  const connection = await orgConnection();
  const tenant = snapshot.source.type === "graph" ? snapshot.source.tenantId : undefined;
  const id = person.objectId && objectIdPattern.test(person.objectId) ? person.objectId : person.principalName;
  if (!tenant || connection.tenantId !== tenant || !id) {
    return { person, snapshot, reporting: null, notice: "Reporting lines are available with a connected Microsoft Graph directory." };
  }

  const user = new URL(`${usersUrl}/${encodeURIComponent(id)}`);
  user.searchParams.set("$select", profileFields);
  user.searchParams.set("$expand", `manager($levels=max;$select=${profileFields})`);
  const reports = new URL(`${usersUrl}/${encodeURIComponent(id)}/directReports`);
  reports.searchParams.set("$select", profileFields);
  reports.searchParams.set("$top", String(directReportLimit));
  const deadline = AbortSignal.timeout(24_000);
  const [expanded, reportPage] = await Promise.allSettled([
    fetchUsers(user.href, tenant, deadline, true),
    fetchUsers(reports.href, tenant, deadline)
  ]);
  const notice = [expanded, reportPage].flatMap(result => result.status === "rejected" ? [formatError(result.reason)] : []);
  const result = expanded.status === "fulfilled" ? graphProfile(expanded.value) ?? person : person;
  const managers = expanded.status === "fulfilled" ? managerChain(expanded.value.manager) : null;
  const directReports = reportPage.status === "fulfilled" && Array.isArray(reportPage.value.value)
    ? reportPage.value.value.map(listedProfile).filter((profile): profile is Profile => !!profile).slice(0, directReportLimit)
    : null;
  const moreDirectReports = reportPage.status === "fulfilled" && (typeof reportPage.value["@odata.nextLink"] === "string" ||
    (Array.isArray(reportPage.value.value) && reportPage.value.value.length > directReportLimit));
  return { person: result, snapshot, reporting: { managers, directReports, moreDirectReports }, notice: [...new Set(notice)].join(" ") };
}
