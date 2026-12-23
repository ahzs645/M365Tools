export interface Profile {
  objectId?: string;
  name: string;
  email: string;
  principalName: string;
  title: string;
  department: string;
  office: string;
  company: string;
  userType: string;
  enabled: boolean | null;
}

function* csvRecords(text: string): Generator<string[]> {
  let index = 0;
  let fields: string[] = [];
  while (index <= text.length) {
    if (text[index] === '"') {
      const start = ++index;
      let end = text.indexOf('"', index);
      while (end !== -1 && text[end + 1] === '"') end = text.indexOf('"', end + 2);
      if (end === -1) throw new Error("The CSV contains an unclosed quoted field.");
      fields.push(text.slice(start, end).replaceAll('""', '"').trim());
      index = end + 1;
      while (text[index] === " " || text[index] === "\t") index++;
      if (index < text.length && !",\r\n".includes(text[index])) {
        throw new Error("The CSV contains unexpected text after a quoted field.");
      }
    } else {
      const start = index;
      while (index < text.length && !",\r\n".includes(text[index])) index++;
      fields.push(text.slice(start, index).trim());
    }

    if (text[index] === ",") {
      index++;
      continue;
    }
    if (fields.some(Boolean)) yield fields;
    fields = [];
    if (text[index] === "\r" && text[index + 1] === "\n") index++;
    index++;
  }
}

const headerKey = (value: string): string => value.toLowerCase().replace(/[^a-z0-9]/g, "");
export const groupKey = (value: string): string => value.normalize("NFKC").replace(/\s+/g, " ").trim().toLowerCase();
export const directoryOrder = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });

export function readDirectory(text: string): { profiles: Profile[]; skipped: number } {
  const records = csvRecords(text.replace(/^\uFEFF/, ""));
  const first = records.next();
  if (first.done) throw new Error("The CSV is empty.");
  const headers = first.value.map(headerKey);
  const column = (...names: string[]) => headers.findIndex(header => names.includes(header));
  const id = column("objectid", "id");
  const name = column("displayname", "name");
  const email = column("mail", "email", "emailaddress");
  const principal = column("userprincipalname", "upn");
  const title = column("jobtitle", "title");
  const department = column("department");
  const office = column("physicaldeliveryofficename", "officelocation", "office");
  const company = column("companyname", "company", "healthauthority", "organization");
  const userType = column("usertype");
  const accountEnabled = column("accountenabled", "enabled");
  if (title === -1 || [name, email, principal].every(index => index === -1)) {
    throw new Error("The CSV needs a Job title column and at least one of Display name, Email, or User principal name.");
  }

  const profiles: Profile[] = [];
  const seen = new Set<string>();
  let recordNumber = 1;
  let skipped = 0;
  for (const row of records) {
    recordNumber++;
    if (row.length !== headers.length) throw new Error(`CSV record ${recordNumber} has a different number of columns than the header.`);
    const principalName = row[principal] ?? "";
    const mail = row[email] ?? "";
    const displayName = row[name] || mail || principalName;
    const identity = groupKey(row[id] || principalName || mail);
    if (!displayName || (identity && seen.has(identity))) {
      skipped++;
      continue;
    }
    if (identity) seen.add(identity);
    const enabled = (row[accountEnabled] ?? "").toLowerCase();
    profiles.push({
      ...(row[id] ? { objectId: row[id] } : {}),
      name: displayName,
      email: mail || principalName,
      principalName,
      title: row[title],
      department: row[department] ?? "",
      office: row[office] ?? "",
      company: row[company] ?? "",
      userType: row[userType] ?? "",
      enabled: enabled === "true" ? true : enabled === "false" ? false : null
    });
  }
  profiles.sort((a, b) => directoryOrder.compare(a.name, b.name));
  return { profiles, skipped };
}

export type GroupField = "title" | "department" | "company";
export interface DirectoryGroup {
  key: string;
  label: string;
  count: number;
}

export function groupsOf(profiles: Profile[], field: GroupField): DirectoryGroup[] {
  const groups = new Map<string, DirectoryGroup>();
  for (const profile of profiles) {
    const label = profile[field];
    const key = groupKey(label);
    const group = groups.get(key);
    if (group) group.count++;
    else groups.set(key, { key, label, count: 1 });
  }
  return [...groups.values()];
}

export type SearchField = "all" | GroupField | "person";

export interface DirectoryFilters {
  query?: string;
  field?: SearchField;
  title?: string;
  department?: string;
  company?: string;
  enabledMembers?: boolean;
}

export function searchProfiles(profiles: Profile[], filters: DirectoryFilters): Profile[] {
  const { query = "", field = "all", title, department, company, enabledMembers } = filters;
  const terms = groupKey(query).split(" ").filter(Boolean);
  if (!terms.length && title === undefined && department === undefined && company === undefined && !enabledMembers) return profiles;
  return profiles.filter(profile => {
    if (title !== undefined && groupKey(profile.title) !== title) return false;
    if (department !== undefined && groupKey(profile.department) !== department) return false;
    if (company !== undefined && groupKey(profile.company) !== company) return false;
    if (enabledMembers && (profile.enabled !== true || groupKey(profile.userType) !== "member")) return false;
    if (!terms.length) return true;
    let searchable: string;
    if (field === "title" || field === "department" || field === "company") {
      searchable = groupKey(profile[field]);
    } else {
      const values = [profile.name, profile.email, profile.principalName];
      if (field === "all") values.push(profile.title, profile.department, profile.office, profile.company);
      searchable = groupKey(values.join(" "));
    }
    return terms.every(term => searchable.includes(term));
  });
}

export function orderGroups(a: DirectoryGroup, b: DirectoryGroup): number {
  return Number(!a.key) - Number(!b.key) || b.count - a.count || directoryOrder.compare(a.label, b.label);
}

export interface AuthorityPosition {
  title: string;
  companies: Map<string, number>;
  total: number;
}

/** Rows represent normalized titles on accounts with a recorded company. */
export function authorityPositions(profiles: Profile[], companies?: Set<string>): AuthorityPosition[] {
  const titles = new Map<string, AuthorityPosition>();
  for (const profile of profiles) {
    const title = groupKey(profile.title);
    const company = groupKey(profile.company);
    if (!title || !company || (companies && !companies.has(company))) continue;
    let position = titles.get(title);
    if (!position) {
      position = { title: profile.title, companies: new Map(), total: 0 };
      titles.set(title, position);
    }
    position.companies.set(company, (position.companies.get(company) ?? 0) + 1);
    position.total++;
  }
  return [...titles.values()].sort((a, b) =>
    b.companies.size - a.companies.size || b.total - a.total || directoryOrder.compare(a.title, b.title));
}
