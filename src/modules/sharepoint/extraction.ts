import { z } from "zod";

export const fieldName = z.string().regex(/^[A-Za-z_][A-Za-z0-9_]{0,127}$/, "Use the column's internal name.");
const shortText = z.string().trim().min(1).max(100);
export const exportChoices = {
  json: "Metadata JSON", csv: "CSV", full: "JSON with file lists", photos: "Photos",
  documents: "Documents", bundle: "JSON, photos and documents", report: "Payment report"
} as const;
export type ExportAction = keyof typeof exportChoices;
export const itemExports: ExportAction[] = ["json", "csv", "report"];
export const articleViewSchema = z.strictObject({
  title: shortText, scope: z.enum(["folders", "items"]).optional(),
  statusField: fieldName.optional(), filterLabel: shortText.optional(), dateFilter: z.boolean().optional(),
  exports: z.array(z.enum(Object.keys(exportChoices) as [ExportAction, ...ExportAction[]])).min(1).max(7)
    .refine(a => new Set(a).size === a.length, "Remove duplicate exports.").optional(),
  statuses: z.array(shortText).max(50),
  cards: z.array(z.strictObject({ label: shortText, field: fieldName.optional(), value: shortText.optional() })
    .refine(c => !c.value || !!c.field, "Choose a field for the card value.")).min(1).max(8),
  paymentReport: z.strictObject({
    accepted: shortText, unpaidField: fieldName, amount: fieldName, firstName: fieldName.optional(),
    lastName: fieldName.optional(), email: fieldName.optional(), fallbackEmail: fieldName.optional(),
    tier: fieldName.optional(), autodeposit: fieldName.optional()
  }).optional()
}).refine(v => !v.paymentReport || !!v.statusField, "Choose a filter column for the payment report.")
  .refine(v => !v.exports?.includes("report") || !!v.paymentReport, "Map the payment report fields.")
  .refine(v => v.scope !== "items" || !v.exports?.some(a => !itemExports.includes(a)), "File exports require a document library folder view.");
const date = z.iso.date().optional();
export const presetSchema = z.strictObject({
  version: z.literal(1),
  name: z.string().trim().min(1).max(100),
  fieldDefaults: z.literal("ote").optional(),
  fields: z.array(fieldName).min(1).refine(a => new Set(a).size === a.length, "Remove duplicate columns."),
  view: articleViewSchema.optional(),
  fileFields: z.array(fieldName).max(100).optional(),
  equals: z.strictObject({ field: fieldName, value: z.string().max(500) }).optional(),
  createdFrom: date, createdThrough: date,
  downloadMode: z.enum(["metadata", "photos", "documents", "everything"]).optional(),
  pageSize: z.number().int().min(1).max(100).optional(),
  format: z.enum(["json", "csv"])
}).refine(p => !p.createdFrom || !p.createdThrough || p.createdFrom <= p.createdThrough, "The end date precedes the start date.");
export type Preset = z.infer<typeof presetSchema>;
// The standalone OTE extractor excludes these system columns before selecting visible fields.
const excludedOteFields = new Set([
  "ContentType", "Attachments", "_UIVersionString", "Edit", "LinkTitleNoMenu", "LinkTitle", "DocIcon",
  "AppAuthor", "AppEditor", "_ComplianceFlags", "_ComplianceTag", "_ComplianceTagWrittenTime",
  "_ComplianceTagUserId", "_ColorTag", "_ColorHex", "_Emoji", "AccessPolicy", "SharedWith", "SharingHintHash",
  "CheckoutUser", "CheckedOutTitle", "CheckedOutUserId", "LinkFilenameNoMenu", "LinkFilename", "BaseName",
  "FileSizeDisplay", "SelectTitle", "SelectFilename", "_VirusStatus", "_VirusVendorID", "_VirusInfo",
  "TaxCatchAllLabel", "TaxCatchAll", "TaxKeyword", "TaxKeywordTaxHTField", "_ModerationComments", "InstanceID",
  "Order", "GUID", "WorkflowVersion", "ParentVersionString", "ParentLeafName", "DocConcurrencyNumber",
  "ParentUniqueId", "StreamHash", "ScopeId", "VirusStatus", "_CopySource", "_HasCopyDestinations", "NoExecute",
  "ContentVersion", "ComplianceFlags", "ComplianceTag", "ComplianceTagWrittenTime", "ComplianceTagUserId"
]);

export function resolveFieldDefaults(preset: Preset, visible: Set<string>): Preset {
  if (preset.fieldDefaults !== "ote") return preset;
  const { fieldDefaults, ...selection } = preset;
  const fields = [...visible].filter(f => !excludedOteFields.has(f) && !/^(ows_|_vti_|HTML)/.test(f));
  return { ...selection, fields: [...new Set(["ID", ...fields])],
    fileFields: preset.fileFields?.filter(f => visible.has(f)) };
}

const presetKey = "sharepoint-extraction-presets";
export async function savedPresets(): Promise<Preset[]> {
  const record = await chrome.storage.local.get(presetKey);
  return z.array(presetSchema).parse(record[presetKey] ?? []);
}
let pendingSave = Promise.resolve();
export function savePreset(input: unknown, createOnly = false) {
  const preset = presetSchema.parse(input);
  const save = pendingSave.then(async () => {
    const existing = await savedPresets();
    if (createOnly && existing.some(p => p.name === preset.name)) {
      throw new Error("A saved preset already uses that name. Choose a new name or edit the saved preset.");
    }
    const all = existing.filter(p => p.name !== preset.name);
    all.push(preset);
    await chrome.storage.local.set({ [presetKey]: all.sort((a,b) => a.name.localeCompare(b.name)) });
  });
  pendingSave = save.catch(() => {});
  return save;
}
export function siteOfPage(href?: string) {
  if (!href) return null;
  try {
    const u = new URL(href);
    if (u.protocol !== "https:" || !/^[a-z0-9-]+\.sharepoint\.com$/i.test(u.hostname) || u.username || u.password || u.port) return null;
    return u.origin + (u.pathname.match(/^\/(?:sites|teams|personal)\/[^/]+/i)?.[0] || "");
  } catch { return null; }
}
export function siteRoot(href: string) {
  if (!siteOfPage(href)) throw new Error("Choose a SharePoint Online site URL.");
  const u = new URL(href);
  const path = u.pathname.replace(/\/+$/, "");
  if (u.search || u.hash || /\/(?:_api|_layouts|_vti_bin)(?:\/|$)|\.aspx$/i.test(decodeURIComponent(path)) || (path && !/^\/(?:sites|teams|personal)(?:\/[\p{L}\p{N}_. -]+)+$/iu.test(decodeURIComponent(path))) || /%2f|%5c/i.test(path)) {
    throw new Error("Enter the site address, such as https://contoso.sharepoint.com/sites/Projects.");
  }
  return u.origin + path;
}

export function pageInSite(href: string, siteUrl: string) {
  const root = siteRoot(siteUrl);
  const url = new URL(href);
  if (!siteOfPage(href) || url.origin !== new URL(root).origin) return false;
  if (root === url.origin) return siteOfPage(href) === root;
  const path = url.origin + url.pathname;
  return path === root || path.startsWith(root + "/");
}

export const catalogSchema = z.strictObject({
  tabId: z.number().int().nonnegative(), collection: z.enum(["sites", "lists", "columns"]),
  siteUrl: z.string().max(2048).optional(), listId: z.guid().optional(), search: z.string().max(200).optional(),
  cursor: z.string().max(8192).optional()
});
export const rowsSchema = z.strictObject({
  tabId: z.number().int().nonnegative(), siteUrl: z.string().max(2048), listId: z.guid(),
  presetName: z.string().max(100).optional(), preset: presetSchema.optional(),
  pageSize: z.number().int().min(1).max(100).optional(), cursor: z.string().max(8192).optional()
}).refine(v => !!v.preset !== !!v.presetName, "Supply one preset or saved preset name.");

export const folderFilesSchema = z.strictObject({
  tabId: z.number().int().nonnegative(), siteUrl: z.string().max(2048), listId: z.guid(),
  fileFields: z.array(fieldName).max(100).optional(),
  folderId: z.string().regex(/^[1-9][0-9]{0,9}$/), cursor: z.string().max(8192).optional()
});

export type Entry = { name: string; id: string; library?: boolean; webUrl?: string };
export type Row = Record<string, unknown>;
export interface Page<T> { values: T[]; nextCursor: string | null }

export function matchesValue(value: unknown, expected: string) {
  return (Array.isArray(value) ? value : [value]).some(v => v != null && String(v) === expected);
}

export function projectRow(id: string, values: Row, preset: Preset): Row | null {
  if (preset.equals) {
    const value = values[preset.equals.field];
    if (!matchesValue(value, preset.equals.value)) return null;
  }
  if (preset.createdFrom || preset.createdThrough) {
    const stamp = Date.parse(String(values.Created || ""));
    if (!Number.isFinite(stamp)) return null;
    const day = new Date(stamp).toISOString().slice(0, 10);
    if ((preset.createdFrom && day < preset.createdFrom) || (preset.createdThrough && day > preset.createdThrough)) return null;
  }
  return { ID: id, ...Object.fromEntries(preset.fields.filter(f => f !== "ID").map(f => [f, values[f] ?? null])) };
}

export function csv(rows: Row[], fields: string[]) {
  const columns = ["ID", ...fields.filter(f => f !== "ID")];
  const cell = (v: unknown) => {
    let s = typeof v === "object" && v !== null ? JSON.stringify(v) : String(v ?? "");
    if (typeof v === "string" && /^[\t\r\n]|^\s*[=+@-]/.test(s)) s = "'" + s;
    return '"' + s.replaceAll('"', '""') + '"';
  };
  return [columns, ...rows.map(row => columns.map(f => row[f]))].map(row => row.map(cell).join(",")).join("\r\n");
}
