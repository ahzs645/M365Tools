// Exercise the installer and SDK client using only the files in the release ZIP.
import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { once } from "node:events";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { frame, receiveFrames } from "../../src/mcp/protocol.ts";

const dir = await mkdtemp(join(tmpdir(), "m365-pkg-"));
const root = fileURLToPath(new URL("../../", import.meta.url));
const { version } = JSON.parse(await readFile(join(root, "package.json")));
const env = { ...process.env, M365_TOOLS_NATIVE_DIR: join(dir, "manifests"),
  M365_TOOLS_LAUNCH_DIR: join(dir, "launcher"), M365_TOOLS_SOCKET_DIR: join(dir, "s") };
let host;
const client = new Client({ name: "release-test", version: "1" });
try {
  execFileSync("unzip", ["-q", join(root, "releases", `m365-tools-v${version}.zip`), "-d", dir]);
  for (const file of ["README.md", "docs/planner.md", "docs/teams.md"]) {
    assert.deepEqual(await readFile(join(dir, file)), await readFile(join(root, file)));
  }
  for (const file of ["planner_xlsx.py", "AI_IMPORT_PROMPT.md"]) {
    assert.deepEqual(await readFile(join(dir, "companion/planner", file)), await readFile(join(root, "src/modules/planner/tools", file)));
  }
  const id = "a".repeat(32);
  const installer = join(dir, "companion/mcp/install-mcp-host.mjs");
  const config = JSON.parse(execFileSync(process.execPath, [installer, id], { env }));
  assert.equal(config.mcpServers.m365_tools.args.length, 1);
  const filtered = JSON.parse(execFileSync(process.execPath, [installer, id, "--modules", "planner,sharepoint"], { env }));
  const manifest = JSON.parse(await readFile(join(env.M365_TOOLS_NATIVE_DIR, "com.m365tools.bridge.json")));
  assert.deepEqual(manifest.allowed_origins, [`chrome-extension://${id}/`]);
  host = spawn(manifest.path, [], { stdio: ["pipe", "pipe", "inherit"] });
  const ready = new Promise((resolve, reject) => {
    host.once("error", reject);
    host.once("exit", code => reject(new Error(`Host exited with ${code}`)));
    receiveFrames(host.stdout, message => {
      if (message.type === "ready") resolve();
      else if (message.type === "call") {
        assert.equal(message.tool, "planner_list_tabs");
        host.stdin.write(frame({ type: "result", id: message.id, result: { ok: true, data: { tabs: [] } } }));
      }
    }, reject);
  });
  await ready;
  await client.connect(new StdioClientTransport(config.mcpServers.m365_tools));
  const { tools } = await client.listTools();
  assert.ok(tools.some(tool => tool.name === "teams_list_tabs"));
  assert.ok(tools.some(tool => tool.name === "sharepoint_read_list" && tool.inputSchema.properties.preset));
  assert.ok(tools.some(tool => tool.name === "sharepoint_search" && tool.annotations.readOnlyHint));
  assert.ok(tools.some(tool => tool.name === "planner_get_sync_plan"));
  assert.ok(tools.some(tool => tool.name === "outlook_list_messages" && tool.annotations.readOnlyHint));
  assert.ok(tools.some(tool => tool.name === "outlook_search_mail"));
  const reply = await client.callTool({ name: "planner_list_tabs", arguments: {} });
  assert.deepEqual(reply.structuredContent, { tabs: [] });
  const filteredClient = new Client({ name: "filtered-release-test", version: "1" });
  try {
    await filteredClient.connect(new StdioClientTransport(filtered.mcpServers.m365_tools));
    const filteredTools = await filteredClient.listTools();
    assert.deepEqual(filteredTools.tools.map(tool => tool.name).sort(), tools.filter(tool => /^(planner|sharepoint)_/.test(tool.name)).map(tool => tool.name).sort());
  } finally {
    await filteredClient.close();
  }
  console.log("PASS: packaged installer, all-module and filtered discovery, and native-host round trip");
} finally {
  await client.close();
  if (host && host.exitCode === null && !host.signalCode) {
    const closed = once(host, "close");
    host.stdin.end();
    await closed;
  }
  await rm(dir, { recursive: true, force: true });
}
