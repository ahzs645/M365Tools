import assert from "node:assert/strict";
import { test } from "node:test";
import { defaultSettings, mergeSettings } from "../src/core/featureFlags.ts";
import { MODULE_IDS, MODULES, moduleForTool } from "../src/core/modules.ts";
import { isModuleMessage } from "../src/core/messages.ts";
import { OUTLOOK_MAIL_HOME, OUTLOOK_ORIGINS, outlookMailUrl } from "../src/modules/outlook/site.ts";

test("module defaults are respected and MCP access is off by default", () => {
  const settings = defaultSettings();
  for (const id of MODULE_IDS) {
    assert.equal(settings.modules[id], MODULES[id].defaultEnabled);
    assert.deepEqual(settings.mcp[id], { enabled: false, allowWrites: false });
  }
});

test("stored settings merge over defaults and ignore junk", () => {
  const merged = mergeSettings({
    modules: { teams: false, planner: "yes", unknown: true },
    mcp: { planner: { enabled: true, allowWrites: true }, teams: { enabled: true, allowWrites: true } }
  });
  assert.equal(merged.modules.teams, false);
  assert.equal(merged.modules.planner, true);
  assert.equal(merged.mcp.planner.allowWrites, true);
  // Teams has no write tools, so writes can never be allowed for it.
  assert.equal(merged.mcp.teams.allowWrites, false);
  assert.deepEqual(mergeSettings(null), defaultSettings());
});

test("tool names map to their module by prefix", () => {
  assert.equal(moduleForTool("planner_apply_jira_sync"), "planner");
  assert.equal(moduleForTool("sharepoint_get_transcript"), "sharepoint");
  assert.equal(moduleForTool("teams_export_chat"), "teams");
  assert.equal(moduleForTool("outlook_search_mail"), "outlook");
  assert.equal(moduleForTool("github_create_issue"), undefined);
});

test("module envelopes need a known module and an action", () => {
  assert.equal(isModuleMessage({ module: "teams", action: "getState" }), true);
  assert.equal(isModuleMessage({ action: "getState" }), false);
  assert.equal(isModuleMessage({ module: "shell", action: "getSettings" }), false);
});


test("Outlook supports the Microsoft cloud mail host and keeps page access scoped to mail", () => {
  assert.equal(outlookMailUrl(OUTLOOK_MAIL_HOME)?.origin, "https://outlook.cloud.microsoft");
  assert.ok(OUTLOOK_ORIGINS.includes("https://outlook.cloud.microsoft/*"));
  assert.equal(outlookMailUrl("https://outlook.office.com/mail/0/inbox")?.hostname, "outlook.office.com");
  assert.equal(outlookMailUrl("https://outlook.cloud.microsoft/calendar/"), undefined);
  assert.equal(outlookMailUrl("https://outlook.cloud.microsoft.example.com/mail/"), undefined);
});
