import assert from "node:assert/strict";
import { PassThrough } from "node:stream";
import { frame, receiveFrames } from "../src/mcp/protocol.ts";
import { test } from "node:test";
import { createMcpBridge } from "../src/background/mcpBridge.ts";
import { defaultSettings, mergeSettings } from "../src/core/featureFlags.ts";
import { allTools, parseToolCall } from "../src/mcp/tools.ts";
import { windowsPanel } from "../src/modules/windows/panel/index.ts";
import type { PanelContext } from "../src/sidepanel/types.ts";
import { windowsBackground } from "../src/modules/windows/background.ts";
import { eligible, imageResult, LIFETIME, MAX_IMAGE, PORT, SESSION_MS } from "../src/modules/windows/protocol.ts";

const tab = {
  id: 12, windowId: 5, active: true, status: "complete",
  url: "https://windows.cloud.microsoft/client?private=1#secret", title: "private"
} as chrome.tabs.Tab;
const jpeg = "/9j/2Q==";

test("Windows defaults off, never persists input grants and is discoverable and filterable", () => {
  assert.equal(mergeSettings({ modules: { teams: true } }).modules.windows, false);
  assert.deepEqual(defaultSettings().mcp.windows, { enabled: false, allowWrites: false });
  assert.equal(mergeSettings({ mcp: { windows: { allowWrites: true } } }).mcp.windows.allowWrites, false);
  assert.deepEqual(Object.keys(allTools(["windows"])), ["windows_list_tabs", "windows_request_session_frame", "windows_send_input", "windows_take_shared_frame"]);
  assert.ok(!allTools(["teams", "sharepoint", "planner"]).windows_list_tabs);
  assert.equal(allTools().windows_send_input.write, true);
  for (const action of [{ kind: "click", x: 1.01, y: 0 }, { kind: "key", key: "Ctrl+v" },
    { kind: "type", text: "x\n" }, { kind: "type", text: "x".repeat(121) },
    { kind: "click", x: 0, y: 0, method: "Runtime.evaluate" }]) {
    assert.throws(() => parseToolCall("windows_send_input", { tabId: 12, action }));
  }
  assert.throws(() => parseToolCall("windows_take_shared_frame", {}));
  assert.throws(() => parseToolCall("windows_request_session_frame", { tabId: 12, autoApprove: true }));
  assert.throws(() => parseToolCall("windows_list_tabs", { capture: true }));
  assert.deepEqual(imageResult(jpeg), { content: [{ type: "image", mimeType: "image/jpeg", data: jpeg }] });
  assert.throws(() => imageResult(jpeg + "a".repeat(MAX_IMAGE)));
  assert.throws(() => imageResult("data:image/jpeg;base64," + jpeg));
});

test("Windows tabs require the exact HTTPS origin and no pending navigation", () => {
  assert.ok(eligible(tab));
  for (const url of ["", "bad", "http://windows.cloud.microsoft", "https://windows.cloud.microsoft:8443/",
    "https://windows.cloud.microsoft.example", "https://x.windows.cloud.microsoft", "https://windows.cloud.microsoft@evil.example/",
    "https://user:pass@windows.cloud.microsoft", "blob:https://windows.cloud.microsoft/id", "https://windows.cloud.microsoft./"]) {
    assert.equal(eligible({ ...tab, url }), false);
  }
  assert.equal(eligible({ ...tab, pendingUrl: tab.url }), false);
  assert.equal(eligible({ ...tab, incognito: true }), false);
});

function event() {
  const listeners: Array<(...args: any[]) => unknown> = [];
  return {
    addListener(listener: typeof listeners[number]) { listeners.push(listener); },
    emit: (...args: unknown[]) => Promise.all(listeners.map(fn => fn(...args)))
  };
}

test("mock bridge and review port enforce gates, invalidation and atomic consumption", async t => {
  t.mock.timers.enable({ apis: ["Date", "setTimeout"] });
  const settings = defaultSettings();
  settings.mcp.teams.enabled = true;
  let current = { ...tab };
  let focused = true;
  const responses: any[] = [];
  const nativePort = () => ({
    onMessage: event(), onDisconnect: event(), disconnect() {},
    postMessage(message: any) { responses.push(message.result); }
  });
  let native = nativePort();
  const runtime = { id: "fixture", getURL: (path: string) => "chrome-extension://fixture/" + path,
    onConnect: event(), connectNative: () => (native = nativePort()) };
  const tabs = {
    onUpdated: event(), onActivated: event(), onDetached: event(), onRemoved: event(), onReplaced: event(),
    get: async () => current,
    query: async () => [tab, { ...tab, id: 13, windowId: 6, active: false }, { ...tab, url: "https://example.org" }]
  };
  let lastWindow = 5;
  const windows = { WINDOW_ID_NONE: -1, onFocusChanged: event(), getLastFocused: async () => ({ id: lastWindow, focused }) };
  async function switchToCodex() {
    focused = false;
    await windows.onFocusChanged.emit(windows.WINDOW_ID_NONE);
  }
  let attached = false;
  const commands: string[] = [];
  const debug = {
    onDetach: event(),
    attach: async () => { attached = true; },
    detach: async () => { attached = false; },
    sendCommand: async (_target: unknown, method: string) => {
      if (method === "Page.getLayoutMetrics") return { cssVisualViewport: { clientWidth: 800, clientHeight: 600, scale: 1 } };
      commands.push(method);
    }
  };
  Object.assign(globalThis, { chrome: { runtime, tabs, windows, debugger: debug } });
  t.after(() => Reflect.deleteProperty(globalThis, "chrome"));
  const context = {
    settings: () => settings, isEnabled: () => true, onSettingsChanged() {},
    bridgeRunning: (): boolean => bridge.state().mode === "on"
  };
  const bridge = createMcpBridge(context, { windows: windowsBackground } as Parameters<typeof createMcpBridge>[1]);
  windowsBackground.install!(context);
  const start = async () => {
    const starting = bridge.start();
    await native.onMessage.emit({ type: "ready" });
    await starting;
  };
  await start();
  async function call(tool = "windows_take_shared_frame", tabId = 12, action?: unknown) {
    await native.onMessage.emit({ type: "call", id: "mock", tool, input: { tabId, action } });
    return responses.shift();
  }
  assert.match((await call("windows_list_tabs")).error, /Modules/);
  settings.modules.windows = true;
  assert.match((await call("windows_list_tabs")).error, /MCP bridge/);
  settings.mcp.windows.enabled = true;
  assert.deepEqual(await call("windows_list_tabs"), { ok: true, data: { tabs: [
    { tabId: 12, windowId: 5, active: true }, { tabId: 13, windowId: 6, active: false }
  ] } });
  async function panel(url = runtime.getURL("sidepanel.html"), restore = false, tabId = 12) {
    const steps: any[] = [];
    const port = {
      name: PORT, sender: { id: runtime.id, url }, onMessage: event(), onDisconnect: event(),
      disconnect() { steps.push("ended"); }, postMessage(step: string) { steps.push(step); }
    };
    await runtime.onConnect.emit(port);
    const send = async (action: string, duration?: string, control = false, requestId = steps.at(-1)?.requestId) => {
      if (action === "frame" && steps.at(-1)?.reconnect) await port.onMessage.emit({ action: "reattach", requestId });
      await port.onMessage.emit({ action, control, duration, tabId, windowId: 5, data: jpeg, requestId });
    };
    await send(restore ? "restore" : "begin");
    return { steps, send, close: () => port.onDisconnect.emit() };
  }
  assert.deepEqual((await panel(tab.url)).steps, ["ended"]);
  const premature = await panel();
  await premature.send("share");
  assert.equal((await call()).ok, false);
  async function approve(url?: string) {
    const p = await panel(url);
    await p.send("previewed");
    assert.equal((await call()).ok, false);
    await p.send("share");
    assert.deepEqual(p.steps, ["ready", "review", "shared"]);
    return p;
  }
  const popup = runtime.getURL("sidepanel.html?surface=popup");
  const request = "windows_request_session_frame";
  const popupSession = await panel(popup);
  await popupSession.send("previewed");
  await popupSession.send("startSession");
  assert.equal(popupSession.steps.at(-1), "ended");
  assert.equal((await call(request)).ok, false);
  async function startSession(duration?: string) {
    const p = await panel();
    await p.send("previewed");
    assert.equal((await call(request)).ok, false);
    await p.send("startSession", duration);
    assert.equal(p.steps.at(-1), duration === "unlimited" ? "unlimited" : "session");
    return p;
  }
  const click = (id = 12) => call("windows_send_input", id, { kind: "doubleClick", x: .4, y: .3 });
  const session = await startSession();
  assert.equal((await click()).ok, false);
  assert.equal(attached, false);
  assert.equal((await call(request, 99)).ok, false);
  assert.equal((await call()).ok, false);
  for (let i = 0; i < 2; i++) {
    await switchToCodex();
    const read = call(request);
    assert.ok(session.steps.at(-1).requestId);
    assert.equal((await call(request)).ok, false);
    focused = true;
    await session.send("frame");
    assert.deepEqual(await read, { ok: true, data: jpeg });
  }
  t.mock.timers.tick(SESSION_MS);
  assert.equal((await call(request)).ok, false);
  const extended = await startSession("unlimited");
  t.mock.timers.tick(24 * 60 * 60_000);
  const nextDay = call(request);
  assert.ok(extended.steps.at(-1).requestId);
  await extended.send("frame");
  assert.deepEqual(await nextDay, { ok: true, data: jpeg });
  await extended.send("cancel");
  assert.equal((await call(request)).ok, false);
  await startSession("unknown");
  t.mock.timers.tick(SESSION_MS);
  assert.equal((await call(request)).ok, false);
  for (const reason of ["cancel", "navigate", "disable", "close", "stop", "timeout", "unfocused"]) {
    const live = await startSession("unlimited");
    const read = call(request);
    if (reason === "cancel") await live.send("cancel");
    if (reason === "navigate") await tabs.onUpdated.emit(12, { status: "loading" });
    if (reason === "disable") {
      settings.mcp.windows.enabled = false;
      bridge.onSettingsChanged();
      settings.mcp.windows.enabled = true;
    }
    if (reason === "close") await live.close();
    if (reason === "timeout") t.mock.timers.tick(27_000);
    if (reason === "unfocused") {
      await switchToCodex();
      await live.send("frame");
      focused = true;
    }
    if (reason === "stop") {
      bridge.stop();
      await read;
      await start();
    } else {
      assert.equal((await read).ok, false);
    }
    if (["timeout", "unfocused", "close"].includes(reason)) {
      const restored = reason === "close" ? await panel(undefined, true) : live;
      const resumed = call(request);
      await restored.send("frame");
      assert.equal((await resumed).ok, true, reason);
      await restored.send("cancel");
    }
    assert.equal((await call(request)).ok, false);
  }
  async function interactive() {
    const p = await panel();
    await p.send("previewed");
    await p.send("startSession", "timed", true);
    assert.equal(attached, true);
    assert.match((await click()).error, /fresh/);
    const frame = call(request);
    await p.send("frame");
    assert.equal((await frame).ok, true);
    return p;
  }
  const controlled = await interactive();
  assert.equal((await click(99)).ok, false);
  assert.equal((await call("windows_send_input", 12, { kind: "rawCommand" })).ok, false);
  const input = click();
  assert.equal((await click()).ok, false);
  assert.deepEqual(commands, []);
  await controlled.send("inputReady");
  assert.deepEqual((await input).data, { sent: true, verified: false });
  assert.deepEqual(commands.splice(0), Array(5).fill("Input.dispatchMouseEvent"));
  t.mock.timers.tick(91_000);
  assert.match((await click()).error, /fresh/);
  await controlled.send("cancel");
  assert.equal(attached, false);
  for (const reason of ["focus", "navigation", "resize", "detach", "stop", "cancel", "disable"]) {
    const active = await interactive();
    const pendingClick = click();
    if (reason === "focus") focused = false;
    if (reason === "navigation") await tabs.onUpdated.emit(12, { status: "loading" });
    if (reason === "resize") current.width = 250;
    if (reason === "detach") {
      attached = false;
      await debug.onDetach.emit({ tabId: 12 });
    }
    if (reason === "cancel") await active.send("cancel");
    if (reason === "disable") {
      settings.mcp.windows.enabled = false;
      bridge.onSettingsChanged();
      settings.mcp.windows.enabled = true;
    }
    if (reason === "stop") bridge.stop();
    await active.send("inputReady");
    assert.ok(!(await pendingClick)?.ok);
    assert.equal(attached, false);
    assert.deepEqual(commands, []);
    if (reason === "stop") await start();
    focused = true;
    current = { ...tab };
    if (["focus", "resize", "detach"].includes(reason)) {
      assert.match((await click()).error, /fresh/);
      const resumed = call(request);
      await active.send("frame");
      assert.equal((await resumed).ok, true);
      assert.equal(attached, true);
      await active.send("cancel");
    }
  }

  const paused = await interactive();
  const staleAction = click();
  const staleId = paused.steps.at(-1).requestId;
  await tabs.onActivated.emit({ windowId: 5, tabId: 42 });
  await tabs.onActivated.emit({ windowId: 5, tabId: 12 });
  assert.equal((await staleAction).ok, false);
  assert.match((await click()).error, /fresh/);
  const staleFrame = call(request);
  const oldId = paused.steps.at(-1).requestId;
  await windows.onFocusChanged.emit(7);
  assert.equal((await staleFrame).ok, false);
  await windows.onFocusChanged.emit(5);
  const renewed = call(request);
  await paused.send("frame", undefined, false, oldId);
  assert.equal((await call(request)).ok, false);
  await paused.send("frame");
  assert.equal((await renewed).ok, true);
  const newAction = click();
  await paused.send("inputReady", undefined, false, staleId);
  assert.deepEqual(commands, []);
  await paused.close();
  assert.equal((await newAction).ok, false);
  assert.equal(attached, false);
  assert.match((await call(request)).error, /paused/);
  assert.equal((await panel(undefined, true, 77)).steps.at(-1), "none");
  t.mock.timers.tick(SESSION_MS - 100);
  const restored = await panel(undefined, true);
  assert.equal(restored.steps.at(-1).interactive, true);
  assert.equal(restored.steps.at(-1).expires, Date.now() + 100);
  assert.equal(attached, false);
  const recovered = call(request);
  await restored.send("frame");
  assert.equal((await recovered).ok, true);
  assert.equal(attached, true);
  t.mock.timers.tick(101);
  assert.equal(attached, false);
  assert.equal((await call(request)).ok, false);

  const lost = await interactive();
  await native.onDisconnect.emit();
  assert.equal(bridge.state().mode, "off");
  assert.equal(attached, false);
  t.mock.timers.tick(1001);
  assert.equal(bridge.state().mode, "starting");
  await native.onMessage.emit({ type: "ready" });
  assert.equal(bridge.state().mode, "on");
  assert.match((await click()).error, /fresh/);
  const afterReconnect = call(request);
  await lost.send("frame");
  assert.equal((await afterReconnect).ok, true);
  await debug.onDetach.emit({ tabId: 12 }, "canceled_by_user");
  assert.equal((await call(request)).ok, false);
  attached = false;
  // Interrupt right after a mouse command was accepted. No remaining event or replay.
  const partial = await interactive();
  const original = debug.sendCommand;
  debug.sendCommand = async (target, method) => {
    const result = await original(target, method);
    if (commands.length === 2) await switchToCodex();
    return result;
  };
  const uncertain = click();
  await partial.send("inputReady");
  assert.match((await uncertain).error, /partially/);
  assert.equal(commands.length, 2);
  focused = true;
  debug.sendCommand = original;
  const retryFrame = call(request);
  await partial.send("frame");
  assert.equal((await retryFrame).ok, true);
  assert.equal(commands.splice(0).length, 2);
  t.mock.timers.tick(30001);
  await native.onDisconnect.emit();
  t.mock.timers.tick(1001);
  assert.equal(bridge.state().mode, "starting");
  await native.onDisconnect.emit();
  await Promise.resolve();
  t.mock.timers.tick(2001);
  assert.equal(bridge.state().mode, "starting");
  await native.onMessage.emit({ type: "ready" });
  assert.equal(bridge.state().mode, "on");
  await native.onDisconnect.emit();
  bridge.stop();
  t.mock.timers.tick(8000);
  assert.equal(bridge.state().mode, "off");
  await start();
  assert.equal((await call(request)).ok, false);
  const pending = await panel();
  await pending.send("previewed");
  await switchToCodex();
  assert.equal(pending.steps.at(-1), "ended");
  assert.equal((await call()).ok, false);
  focused = true;

  const unfocused = await panel();
  await unfocused.send("previewed");
  focused = false;
  await unfocused.send("share");
  assert.equal(unfocused.steps.at(-1), "ended");
  focused = true;

  // The popup closes automatically on app switch. An explicit cancel still wins.
  const canceled = await approve(popup);
  await canceled.send("cancel");
  await canceled.close();
  assert.equal((await call()).ok, false);
  const approvedPopup = await approve(popup);
  await switchToCodex();
  await approvedPopup.close();
  assert.deepEqual(await call(), { ok: true, data: jpeg });
  assert.equal((await call()).ok, false);
  focused = true;

  await approve();
  await switchToCodex();
  assert.equal((await call(undefined, 99)).ok, false);
  const concurrent = await Promise.all([call(), call()]);
  assert.deepEqual(concurrent.filter(r => r.ok), [{ ok: true, data: jpeg }]);
  assert.equal((await call()).ok, false);
  focused = true;
  await (await approve(popup)).close();
  await switchToCodex();
  t.mock.timers.tick(LIFETIME);
  assert.equal((await call()).ok, false);
  focused = true;
  await (await approve()).close();
  assert.equal((await call()).ok, false);
  for (const invalidate of [
    () => tabs.onUpdated.emit(12, { status: "loading" }),
    () => tabs.onActivated.emit({ windowId: 5, tabId: 4 }),
    () => windows.onFocusChanged.emit(9),
    () => { current.url = tab.url + "changed"; },
    () => { current.pendingUrl = "https://evil.example"; },
    () => { current.active = false; },
    () => { lastWindow = 9; }
  ]) {
    await approve();
    await switchToCodex();
    await invalidate();
    assert.equal((await call()).ok, false);
    focused = true;
    lastWindow = 5;
    current = { ...tab };
  }
  for (const gate of ["module", "mcp"]) {
    await approve();
    if (gate === "module") settings.modules.windows = false;
    else settings.mcp.windows.enabled = false;
    bridge.onSettingsChanged();
    settings.modules.windows = settings.mcp.windows.enabled = true;
    bridge.onSettingsChanged();
    assert.equal((await call()).ok, false);
  }
  await approve();
  bridge.stop();
  await start();
  assert.equal((await call()).ok, false);
  bridge.stop();
});

test("the panel captures only on request and sends only the reviewed bytes after Share once", async t => {
  const controls: Record<string, any> = {};
  const sent: unknown[] = [];
  const session = {
    onMessage: event(), onDisconnect: event(), disconnect() {},
    postMessage(message: unknown) { sent.push(message); }
  };
  let captures = 0;
  let protectedTab = false;
  let visibilityChanged = () => {};
  const url = "data:image/jpeg;base64," + jpeg;
  Object.assign(globalThis, {
    chrome: {
      runtime: { connect: () => Object.assign(session, { onMessage: event(), onDisconnect: event() }) },
      tabs: { captureVisibleTab: async () => {
        captures++;
        if (protectedTab) throw new Error("blocked");
        return url;
      } }
    },
    document: {
      hasFocus: () => true, hidden: false,
      addEventListener(name: string, listener: () => void) {
        if (name === "visibilitychange") visibilityChanged = listener;
      },
      querySelector: (selector: string) => controls[selector.slice(9)] = {
        style: {}, async decode() {}, removeAttribute() { this.src = ""; }, src: ""
      },
      createElement: () => ({ getContext: () => ({ drawImage() {} }), toDataURL: () => url })
    },
    window: { addEventListener() {} },
    Image: class { naturalWidth = 1000; naturalHeight = 800; async decode() {} }
  });
  t.after(() => {
    for (const key of ["chrome", "document", "window", "Image"]) Reflect.deleteProperty(globalThis, key);
  });
  windowsPanel.mount({ settings: defaultSettings, currentTool: () => "windows-frame", activeTab: async () => tab } as PanelContext);
  const click = { isTrusted: true };
  await controls.preview.onclick({ isTrusted: false });
  assert.equal(sent.length, 0);
  await controls.preview.onclick(click);
  assert.equal(captures, 0);
  await session.onMessage.emit("ready");
  await session.onMessage.emit("ready");
  assert.equal(captures, 1);
  assert.equal(controls.review.hidden, true);
  await session.onMessage.emit("review");
  assert.equal(controls.review.hidden, false);
  assert.equal(controls.image.src, url);
  controls.share.onclick(click);
  assert.deepEqual(sent, [{ action: "begin", tabId: 12, windowId: 5 }, { action: "previewed" }]);
  controls.reviewed.checked = true;
  controls.reviewed.onchange();
  controls.share.onclick(click);
  assert.deepEqual(sent.at(-1), { action: "share", data: jpeg });
  await session.onMessage.emit("shared");
  assert.equal(controls.image.src, "");
  Object.assign(document, { hidden: true });
  visibilityChanged();
  assert.match(controls.status.textContent, /Switch to Codex.*tab 12/);
  assert.equal(captures, 1);
  Object.assign(document, { hidden: false });
  controls.cancel.onclick();
  assert.deepEqual(sent.at(-1), { action: "cancel" });
  protectedTab = true;
  await controls.preview.onclick(click);
  await session.onMessage.emit("ready");
  assert.equal(captures, 2);
  assert.equal(controls.review.hidden, true);
  assert.equal(controls.share.disabled, true);
  assert.match(controls.status.textContent, /blocked capture/);
  assert.equal(sent.length, 5);
});

test("a bounded Windows image fits the native bridge alongside split and adjacent messages", () => {
  const stream = new PassThrough();
  const received: unknown[] = [];
  receiveFrames(stream, value => received.push(value), error => assert.fail(error));
  const data = "/9j/" + "A".repeat(MAX_IMAGE - 4);
  const reply = { type: "result", id: "fixture", result: { ok: true, data } };
  const bytes = frame(reply);
  stream.write(bytes.subarray(0, 17));
  stream.end(Buffer.concat([bytes.subarray(17), frame({ ok: true })]));
  assert.deepEqual(received, [reply, { ok: true }]);
});
