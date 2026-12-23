import assert from "node:assert/strict";
import { test } from "node:test";
import { defaultSettings, mergeSettings } from "../src/core/featureFlags.ts";
import { MODULE_IDS, MODULES, moduleForTool } from "../src/core/modules.ts";
import { isModuleMessage } from "../src/core/messages.ts";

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
  assert.equal(moduleForTool("outlook_send"), undefined);
});

test("module envelopes need a known module and an action", () => {
  assert.equal(isModuleMessage({ module: "teams", action: "getState" }), true);
  assert.equal(isModuleMessage({ action: "getState" }), false);
  assert.equal(isModuleMessage({ module: "shell", action: "getSettings" }), false);
});
