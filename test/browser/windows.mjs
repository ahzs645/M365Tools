// Standalone, offline UI fixture. No installed extension, profile, host or live tabs.
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { build } from "esbuild";
import { chromium } from "playwright";

const bundle = await build({
  stdin: {
    contents: `
      export { windowsPanel } from "./src/modules/windows/panel/index.ts";
      export { windowsBackground } from "./src/modules/windows/background.ts";
    `,
    resolveDir: process.cwd()
  },
  bundle: true, write: false, format: "iife", globalName: "fixture"
});
const browser = await chromium.launch({ channel: "chrome", headless: true,
  args: ["--disable-background-networking", "--host-resolver-rules=MAP * ~NOTFOUND"] });
try {
  // Exercise real Chrome input dispatch on an isolated local page, never a signed-in profile.
  const desktop = await browser.newPage({ viewport: { width: 1280, height: 720 } });
  await desktop.route("**/*", route => route.abort());
  await desktop.setContent(`<button style="position:absolute;top:320px;left:590px;width:100px;height:80px"
    ondblclick="this.textContent='Opened'">MOIS - Dev</button>
    <input style="position:absolute;top:35px;left:80px;width:120px;height:45px">`);
  const cdp = await desktop.context().newCDPSession(desktop);
  const page = await browser.newPage({ viewport: { width: 380, height: 650 } });
  await page.route("**/*", route => route.abort());
  page.setDefaultTimeout(8000);
  await page.exposeFunction("dispatchFixtureCommand", (method, params) => {
    assert.ok(["Page.getLayoutMetrics", "Input.dispatchKeyEvent", "Input.dispatchMouseEvent"].includes(method));
    return cdp.send(method, params);
  });
  await page.setContent(await readFile("src/modules/windows/panel/panels.html", "utf8"));
  await page.addScriptTag({ content: bundle.outputFiles[0].text });
  await page.evaluate(() => {
    function event() {
      const listeners = [];
      return { addListener: fn => listeners.push(fn), emit: data => listeners.forEach(fn => fn(data)) };
    }
    const tab = { width: 1280, height: 720, id: 4, windowId: 2, url: "https://windows.cloud.microsoft/", active: true, status: "complete" };
    window.captures = 0;
    window.focused = true;
    window.denied = true;
    const runtime = {
      id: "fixture", getURL: path => "chrome-extension://fixture/" + path, onConnect: event(),
      connect({ name }) {
        const panel = { onMessage: event(), onDisconnect: event() };
        const worker = { name, sender: { id: runtime.id, url: runtime.getURL("sidepanel.html") },
          onMessage: event(), onDisconnect: event() };
        for (const [from, to] of [[panel, worker], [worker, panel]]) {
          from.postMessage = msg => queueMicrotask(() => to.onMessage.emit(msg));
          from.disconnect = () => queueMicrotask(() => to.onDisconnect.emit());
        }
        runtime.onConnect.emit(worker);
        return panel;
      }
    };
    Object.assign(window.chrome, {
      runtime,
      debugger: {
        onDetach: event(),
        attach: async () => { window.attached = true; },
        detach: async () => { window.attached = false; },
        sendCommand: (_, method, params) => window.dispatchFixtureCommand(method, params)
      },
      windows: { getLastFocused: async () => ({ id: 2, focused: window.focused }), onFocusChanged: event() },
      tabs: {
        get: async () => tab, onUpdated: event(), onActivated: event(), onDetached: event(),
        onRemoved: event(), onReplaced: event(),
        captureVisibleTab: async () => {
          if (window.denied) throw new Error("Either the '<all_urls>' or 'activeTab' permission is required. private-details");
          const canvas = document.createElement("canvas");
          canvas.width = 2560;
          canvas.height = 1440;
          const ctx = canvas.getContext("2d");
          ctx.fillStyle = ++window.captures % 2 ? "blue" : "green";
          ctx.fillRect(0, 0, 2560, 1440);
          return canvas.toDataURL("image/jpeg");
        }
      }
    });
    fixture.windowsBackground.install({
      settings: () => ({ modules: { windows: true }, mcp: { windows: { enabled: true } } }),
      bridgeRunning: () => true
    });
    window.mountPanel = (current = null) => {
      const tool = fixture.windowsPanel.tools[0];
      fixture.windowsPanel.mount({
        activeTab: async () => tab, currentTool: () => current,
        settings: () => ({ modules: { windows: true }, mcp: { windows: { enabled: true } } }),
        openTool: id => { current = id; tool.onOpen(); }
      });
    };
    window.mountPanel("windows-frame");
    document.querySelector(".tool-panel").hidden = false;
    const tools = fixture.windowsBackground.mcp.handlers;
    window.input = action => tools.windows_send_input({ tabId: 4, action }, { writesAllowed: true });
    window.requestFrame = async () => {
      try {
        const data = await tools.windows_request_session_frame({ tabId: 4 });
        return data.startsWith("/9j/") && data.length < 900 * 1024;
      } catch { return false; }
    };
  });
  const button = id => page.locator("#windows-" + id);
  const status = text => page.waitForFunction(t => document.querySelector("#windows-status").textContent.includes(t), text);
  await button("preview").click();
  await status("Chrome needs access");
  assert.ok(!(await button("status").innerText()).includes("private-details"));
  await page.evaluate(() => { window.denied = false; });
  await button("preview").click();
  await button("review").waitFor();
  assert.equal(await button("image").evaluate(img => img.naturalWidth), 1920);
  assert.equal(await page.evaluate(() => window.requestFrame()), false);
  await button("reviewed").check();
  assert.ok(await button("start").isDisabled());
  await button("share").click();
  await status("Ready.");
  assert.equal(await page.evaluate(async () =>
    (await fixture.windowsBackground.mcp.handlers.windows_take_shared_frame({ tabId: 4 })).startsWith("/9j/")), true);
  await button("preview").click();
  await button("reviewed").check();
  assert.equal(await button("duration").inputValue(), "timed");
  await button("consent").check();
  assert.ok(await button("control").isChecked());
  await button("control").uncheck();
  assert.ok(await button("start").isDisabled());
  await button("duration").selectOption("unlimited");
  assert.ok(await button("start").isDisabled());
  await button("consent").check();
  await button("start").click();
  await status("until stopped (no time limit)");
  assert.equal(await button("mode").innerText(), "Read-only session");
  assert.ok(!(await page.evaluate(() => window.attached)));
  assert.equal(await page.evaluate(() => window.captures), 2);
  await page.evaluate(() => { window.focused = false; });
  const first = page.evaluate(() => window.requestFrame());
  await status("within 20 seconds");
  assert.equal(await page.evaluate(() => window.captures), 2);
  await page.evaluate(() => { window.focused = true; });
  await status("Capturing in 2 seconds");
  assert.equal(await first, true);
  assert.equal(await page.evaluate(() => window.requestFrame()), true);
  await status("Images sent: 2");
  const canceled = page.evaluate(() => window.requestFrame());
  await status("Capturing in 2 seconds");
  await button("cancel").click();
  assert.equal(await canceled, false);
  await page.waitForTimeout(2200);
  assert.equal(await page.evaluate(() => window.captures), 4);
  assert.equal(await page.evaluate(() => window.requestFrame()), false);
  await button("preview").click();
  await button("review").waitFor();
  assert.equal(await button("duration").inputValue(), "timed");
  assert.ok(!(await button("consent").isChecked()));
  assert.ok(await button("control").isChecked());
  assert.equal(await button("start").innerText(), "Start interactive session");
  await button("reviewed").check();
  await button("consent").check();
  await button("start").click();
  await status("Session active");
  assert.ok(!(await button("status").innerText()).includes("no time limit"));
  assert.equal(await button("mode").innerText(), "Mouse and keyboard control active");
  assert.equal(await page.evaluate(() => window.requestFrame()), true);
  const input = action => page.evaluate(a => window.input(a), action);
  await input({ kind: "doubleClick", x: .5, y: .5 });
  assert.equal(await desktop.locator("button").innerText(), "Opened");
  await input({ kind: "click", x: .1, y: .08 });
  await input({ kind: "type", text: "MOIS Dev" });
  assert.equal(await desktop.locator("input").inputValue(), "MOIS Dev");
  const paused = input({ kind: "key", key: "Backspace" }).catch(() => "paused");
  await status("Sending key in 2 seconds");
  await page.evaluate(() => chrome.tabs.onActivated.emit({ windowId: 2, tabId: 9 }));
  assert.equal(await paused, "paused");
  await status("Tab changed");
  await page.evaluate(() => chrome.tabs.onActivated.emit({ windowId: 2, tabId: 4 }));
  assert.equal(await page.evaluate(() => window.requestFrame()), true);
  assert.equal(await desktop.locator("input").inputValue(), "MOIS Dev");

  const previous = await page.evaluate(() => {
    fixture.windowsPanel.tools[0].onClose();
    return window.captures;
  });
  assert.equal(await page.evaluate(() => window.attached), false);
  assert.equal(await page.evaluate(() => window.requestFrame()), false);
  await page.evaluate(() => window.mountPanel());
  await status("Session restored");
  assert.equal(await page.evaluate(() => window.captures), previous);
  assert.equal(await page.evaluate(() => window.attached), false);
  assert.equal(await page.evaluate(() => window.requestFrame()), true);
  assert.equal(await page.evaluate(() => window.attached), true);
  await page.evaluate(() => {
    window.attached = false;
    chrome.debugger.onDetach.emit({ tabId: 4 });
  });
  await status("Debugger disconnected");
  assert.equal(await page.evaluate(() => window.requestFrame()), true);
  assert.equal(await page.evaluate(() => window.attached), true);
  const interrupted = input({ kind: "key", key: "Backspace" }).catch(() => "canceled");
  await status("Sending key in 2 seconds");
  await button("cancel").click();
  assert.equal(await interrupted, "canceled");
  await page.waitForTimeout(2100);
  assert.equal(await desktop.locator("input").inputValue(), "MOIS Dev");
  assert.equal(await page.evaluate(() => window.attached), false);
  console.log("Chrome fixture passed: pause, panel restore, debugger retry, local CDP double-click, typing, canceled input, read-only mode, both durations, reset to timed, permission error, preview, Share once, session focus, two reads, stop during warning.");
} finally {
  await browser.close();
}
