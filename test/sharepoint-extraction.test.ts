import assert from "node:assert/strict";
import { test } from "node:test";
import { csv, pageInSite, presetSchema, projectRow, rowsSchema, siteRoot } from "../src/modules/sharepoint/extraction.ts";

const preset = presetSchema.parse({ version: 1, name: "Accepted", fields: ["Title"], format: "csv",
  equals: { field: "Status", value: "Accepted" }, createdFrom: "2026-12-01", createdThrough: "2026-12-02" });

test("portable presets project only selected columns and compare inclusive UTC dates", () => {
  const fields = { Title: "Draft report", Status: ["Accepted"], Created: "2026-12-03T01:00:00+03:00", Other: "unused" };
  assert.deepEqual(projectRow("15", fields, preset), { ID: "15", Title: "Draft report" });
  assert.equal(projectRow("16", { ...fields, Created: "2026-12-03T00:00:00Z" }, preset), null);
  assert.equal(projectRow("17", { ...fields, Status: "Draft" }, preset), null);
  assert.equal(presetSchema.safeParse({ ...preset, script: "arbitrary" }).success, false);
  assert.equal(presetSchema.safeParse({ ...preset, createdFrom: "2027-01-01" }).success, false);
  assert.equal(rowsSchema.safeParse({ tabId: 1, siteUrl: "https://example.sharepoint.com", listId: "12345678-1234-4123-8123-123456789012", preset, presetName: "other" }).success, false);
});

test("site targeting keeps list pages in their selected SharePoint site", () => {
  const site = "https://example.sharepoint.com/sites/Work";
  assert.ok(pageInSite(site + "/Lists/Decisions/AllItems.aspx", site));
  assert.equal(pageInSite(site + "shops/Lists/Decisions", site), false);
  assert.equal(pageInSite(site, "https://example.sharepoint.com"), false);
  assert.throws(() => siteRoot("https://example.sharepoint.com.example.org/sites/Work"));
  assert.throws(() => siteRoot(site + "/_layouts/15/test.aspx"));
});

test("CSV preserves field order, quotes, empty values and numeric values", () => {
  assert.equal(csv([{ ID: "9", Title: '=SUM("x")', Notes: null, Total: -5 }], ["Title", "ID", "Notes", "Total"]),
    '"ID","Title","Notes","Total"\r\n"9","\'=SUM(""x"")","","-5"');
});
