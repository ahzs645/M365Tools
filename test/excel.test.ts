import assert from "node:assert/strict";
import { test } from "node:test";
import { createMcpBridge } from "../src/background/mcpBridge.ts";
import { defaultSettings, mergeSettings } from "../src/core/featureFlags.ts";
import { allTools, parseToolCall } from "../src/mcp/tools.ts";
import { excelBackground, trustedPane } from "../src/modules/excel/background.ts";
import { address, MAX_BYTES, ORIGIN, PANE, PORT, rectangle } from "../src/modules/excel/protocol.ts";
import { currentName, read } from "../src/modules/excel/addin/reader.ts";

const workbook = "Example.xlsx";
const input = { workbook, sheet: "Forms&Documents", range: "Z3:AA4" };

test("Excel is off by default, separately filterable and always read-only", () => {
  const settings = mergeSettings({ mcp: { excel: { allowWrites: true } } });
  assert.equal(settings.modules.excel, false);
  assert.deepEqual(settings.mcp.excel, { enabled: false, allowWrites: false });
  assert.ok(!allTools(["windows", "planner", "teams", "sharepoint"]).excel_search);
  const tools = allTools(["excel"]);
  assert.equal(Object.keys(tools).length, 6);
  assert.deepEqual(Object.keys(tools).sort(), Object.keys(excelBackground.mcp!.handlers).sort());
  assert.ok(Object.values(tools).every(t => !t.write && !t.navigation));
  assert.throws(() => parseToolCall("excel_read_range", { ...input, value: "write" }));
  assert.throws(() => parseToolCall("excel_search", { ...input, query: "  " }));
  assert.throws(() => parseToolCall("excel_list_sheets", { workbook: "https://example.org/a" }));
  assert.throws(() => parseToolCall("excel_list_workbooks", { capture: true }));
  assert.throws(() => parseToolCall("excel_list_links", { ...input, range: "A1:A101" }));
});

test("only bounded A1 references within the Excel grid are accepted", () => {
  assert.equal(address(1048576, 16384), "XFD1048576");
  assert.deepEqual(rectangle("xfd1048576"), { row: 1048576, column: 16384, rows: 1, columns: 1 });
  assert.deepEqual(rectangle("A3:F7"), { row: 3, column: 1, rows: 5, columns: 6 });
  for (const range of ["", "A1:", "Z1:A1", "A2:A1", "A:B", "1:10", "A0", "A1:A1001", "A1,B2",
    "XFE1", "A1048577", "A2:B5:C6", "Hidden!A1", "[Other]A1", "A1#", "A1\n", "=A1", "$A$1", "Table[Name]"]) {
    assert.equal(rectangle(range), undefined, range);
    assert.throws(() => parseToolCall("excel_read_range", { ...input, range }));
  }
});

function fixture() {
  const load = () => {};
  const range = {
    load, text: [["Test", "42"], ["tEst case", "=literal"]],
    values: [["Test", 42], ["tEst case", "=literal"]],
    formulas: [["Test", "=6*7"], ["tEst case", "=literal"]],
    getCell(r: number, c: number) {
      const urls = ["https://docs.example.org/a?private=1#section", "file:///private", "https://user:pass@x/", undefined];
      return { ...range, hyperlink: { address: urls[2 * r + c] } };
    }
  };
  const sheet = {
    load, name: input.sheet, visibility: "Visible",
    getRangeByIndexes(...indices: number[]) {
      assert.deepEqual(indices, [2, 25, 2, 2]);
      return range;
    }
  };
  const items = [sheet, { ...sheet, name: "Hidden", visibility: "Hidden" }, { ...sheet, name: "Private", visibility: "VeryHidden" }];
  const context = { workbook: { name: workbook, load, worksheets: { items, load } }, async sync() {} };
  return { context, sheet, range };
}

test("Office.js reads raw values, searches display text and returns cell-specific links and formulas", async () => {
  const { context, range } = fixture();
  assert.equal(await currentName(context), workbook);
  assert.deepEqual(await read(context, workbook, "excel_list_sheets", { workbook }), { data: { sheets: [input.sheet] } });
  assert.deepEqual(await read(context, workbook, "excel_read_range", input), { data: { ...input, values: range.values } });
  assert.deepEqual(await read(context, workbook, "excel_search", { ...input, query: "TEST" }), {
    data: { ...input, matches: [{ cell: "Z3", text: "Test" }, { cell: "Z4", text: "tEst case" }] }
  });
  assert.deepEqual(await read(context, workbook, "excel_get_formulas", input), {
    data: { ...input, formulas: [{ cell: "AA3", formula: "=6*7" }] }
  });
  assert.deepEqual(await read(context, workbook, "excel_list_links", input), {
    data: { ...input, links: [{ cell: "Z3", url: "https://docs.example.org/a" }] }
  });
});

test("pane independently rejects unapproved, changed, hidden or oversized reads", async () => {
  const { context, range, sheet } = fixture();
  const get = (overrides = {}) => read(context, workbook, "excel_read_range", { ...input, ...overrides });
  assert.deepEqual(await read(context, workbook, "excel_write", input), { error: "invalid" });
  assert.deepEqual(await get({ workbook: "other" }), { error: "invalid" });
  assert.deepEqual(await get({ range: "B1:B2000" }), { error: "invalid" });
  for (const name of ["Hidden", "Private", "Missing"]) assert.deepEqual(await get({ sheet: name }), { error: "sheet" });
  range.values[0][0] = "界".repeat(Math.ceil(MAX_BYTES / 3));
  assert.deepEqual(await get(), { error: "size" });
  let count = 0;
  context.sync = async () => { if (++count === 2) sheet.visibility = "Hidden"; };
  assert.deepEqual(await get(), { error: "sheet" });
  context.workbook.name = "Renamed";
  assert.deepEqual(await get(), { error: "changed" });
});

const sender = {
  url: ORIGIN + PANE + "?_host_Info=fixture", origin: ORIGIN, frameId: 3,
  tab: { url: "https://example.sharepoint.com/doc", id: 1 } as chrome.tabs.Tab
};
test("only an embedded local HTTPS pane in a supported Office tab can connect", () => {
  assert.ok(trustedPane(sender));
  for (const item of [
    { id: "another-extension" }, { frameId: 0 }, { origin: "null" }, { url: ORIGIN + PANE + ".bak" },
    { url: "https://localhost:4444" + PANE }, { url: "https://localhost.example.org" + PANE },
    { tab: { ...sender.tab, pendingUrl: "https://other.example.org" } }, { tab: { ...sender.tab, incognito: true } },
    { tab: { ...sender.tab, url: "https://example.sharepoint.com.evil.example.org" } }
  ]) assert.equal(trustedPane({ ...sender, ...item }), false);
});

function event() {
  const listeners: Array<(data: any) => unknown> = [];
  return {
    addListener(fn: typeof listeners[number]) { listeners.push(fn); },
    emit(data?: unknown) { return Promise.all(listeners.map(fn => fn(data))); }
  };
}
function port() {
  const sent: any[] = [];
  return {
    name: PORT, sender, onMessage: event(), onDisconnect: event(), sent, closed: false,
    disconnect() { this.closed = true; }, postMessage(value: unknown) { sent.push(value); }
  };
}

test("native bridge gates, correlates and revokes in-flight workbook reads", async t => {
  t.mock.timers.enable({ apis: ["setTimeout"] });
  const settings = defaultSettings();
  settings.mcp.teams.enabled = true;
  const native = port();
  const runtime = { id: "fixture", connectNative: () => native, onConnectExternal: event() };
  Object.assign(globalThis, { chrome: { runtime } });
  t.after(() => Reflect.deleteProperty(globalThis, "chrome"));
  const ctx = {
    settings: () => settings, isEnabled: () => true, onSettingsChanged() {},
    bridgeRunning: (): boolean => bridge.state().mode === "on"
  };
  const bridge = createMcpBridge(ctx, { excel: excelBackground } as Parameters<typeof createMcpBridge>[1]);
  excelBackground.install!(ctx);
  const open = async () => {
    const p = port();
    await runtime.onConnectExternal.emit(p);
    if (!p.closed) await p.onMessage.emit({ type: "share", workbook });
    return p;
  };
  const call = async (tool = "excel_list_workbooks") => {
    await native.onMessage.emit({ type: "call", id: "fixture", tool, input: tool === "excel_list_workbooks" ? {} : input });
    return native.sent.pop().result;
  };
  const start = bridge.start();
  await native.onMessage.emit({ type: "ready" });
  await start;
  assert.ok((await open()).closed);
  assert.equal((await call()).ok, false);
  settings.modules.excel = true;
  assert.ok((await open()).closed);
  assert.equal((await call()).ok, false);
  settings.mcp.excel.enabled = true;
  assert.deepEqual((await call()).data.workbooks, []);
  const p = await open();
  assert.deepEqual(p.sent.pop(), { type: "ready" });
  assert.deepEqual((await call()).data.workbooks, [workbook]);
  const duplicate = await open();
  assert.match((await call("excel_read_range")).error, /Multiple/);
  await duplicate.onDisconnect.emit();
  const first = call("excel_read_range");
  const request = p.sent.pop();
  assert.deepEqual(request.input, input);
  await p.onMessage.emit({ type: "result", id: "wrong", data: { values: [[1]] } });
  assert.match((await call("excel_read_range")).error, /progress/);
  await p.onMessage.emit({ type: "result", id: request.id, data: { values: [[42]] } });
  assert.deepEqual((await first).data, { values: [[42]] });
  const late = call("excel_read_range");
  settings.mcp.excel.enabled = false;
  bridge.onSettingsChanged();
  assert.ok(p.closed);
  assert.equal((await late).ok, false);
  settings.mcp.excel.enabled = true;
  assert.deepEqual((await call()).data.workbooks, []);
  const slow = await open();
  const timeout = call("excel_read_range");
  t.mock.timers.tick(20001);
  assert.equal((await timeout).ok, false);
  assert.ok(slow.closed);
  const last = await open();
  bridge.stop();
  assert.ok(last.closed);
  assert.ok((await open()).closed);
});
