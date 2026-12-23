/**
 * Round trip through the real native host: a socket client (standing in for
 * the MCP server) → host → stdout frame (standing in for Chrome) → reply on
 * stdin → back to the socket client.
 */
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import { createConnection } from "node:net";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { frame, receiveFrames } from "../src/mcp/protocol.ts";
import { allTools } from "../src/mcp/tools.ts";

const hostPath = new URL("../src/mcp/host.ts", import.meta.url).pathname;

test("every tool definition has a zod object schema and a module prefix", () => {
  const tools = allTools();
  assert.ok(Object.keys(tools).length > 0);
  for (const [name, tool] of Object.entries(tools)) {
    assert.match(name, /^(teams|sharepoint|planner|outlook|windows|excel)_[a-z_]+$/);
    assert.equal(typeof tool.schema.parse, "function", name);
    assert.ok(tool.description.length > 10, name);
  }
});

test("the native host relays a validated call and its result", async (t) => {
  const tools = allTools();
  // A read-only tool that accepts an empty input.
  const tool = Object.keys(tools).find((name) => !tools[name].write && tools[name].schema.safeParse({}).success);
  if (!tool) return t.skip("no read-only tool with an empty input yet");

  const dir = await mkdtemp(join(tmpdir(), "m365-bridge-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const host = spawn(process.execPath, [hostPath], {
    env: { ...process.env, M365_TOOLS_SOCKET_DIR: join(dir, "s") },
    stdio: ["pipe", "pipe", "inherit"]
  });
  t.after(() => host.kill());

  const fromHost: Array<Record<string, unknown>> = [];
  let notify: () => void = () => undefined;
  receiveFrames(host.stdout, (message) => {
    fromHost.push(message as Record<string, unknown>);
    notify();
  }, (error) => assert.fail(error));
  const next = async () => {
    while (!fromHost.length) await new Promise<void>((resolve) => (notify = resolve));
    return fromHost.shift()!;
  };

  assert.deepEqual(await next(), { type: "ready" });

  const socket = createConnection(join(dir, "s", "bridge.sock"));
  const reply = new Promise<unknown>((resolve, reject) => receiveFrames(socket, resolve, reject));
  socket.write(frame({ tool, input: {} }));

  const call = await next();
  assert.equal(call.type, "call");
  assert.equal(call.tool, tool);
  host.stdin.write(frame({ type: "result", id: call.id, result: { ok: true, data: { hello: "world" } } }));

  assert.deepEqual(await reply, { ok: true, data: { hello: "world" } });
  socket.destroy();
});

test("the native host rejects unknown tools without reaching the browser", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "m365-bridge-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const host = spawn(process.execPath, [hostPath], {
    env: { ...process.env, M365_TOOLS_SOCKET_DIR: join(dir, "s") },
    stdio: ["pipe", "pipe", "inherit"]
  });
  t.after(() => host.kill());
  await new Promise<void>((resolve) => receiveFrames(host.stdout, () => resolve(), () => undefined));

  const socket = createConnection(join(dir, "s", "bridge.sock"));
  const reply = new Promise<unknown>((resolve, reject) => receiveFrames(socket, resolve, reject));
  socket.write(frame({ tool: "outlook_send_mail", input: {} }));
  assert.deepEqual(await reply, { ok: false, error: "Unknown M365 Tools MCP tool." });
  socket.destroy();
});
