import { checkOutlook } from "./outlook.mjs";
import { checkLiveTeams } from "./teams-live.mjs";
import { checkArticleView } from "./article-view.mjs";
import { startFileFixture } from "./sharepoint-files.mjs";
import { checkSharePointLists } from "./sharepoint-lists.mjs";
import { checkServicePages } from "./service-pages.mjs";
import assert from "node:assert/strict";
import { mkdtemp, rm, readFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright";
import { fixture, fixtureScript } from "./chat-fixture.mjs";

const extension = fileURLToPath(new URL("../../dist", import.meta.url));
const profile = await mkdtemp(join(tmpdir(), "m365-launcher-"));
const fileFixture = await startFileFixture(profile);
const browser = await chromium.launchPersistentContext(profile, {
  channel: "chromium", downloadsPath: join(profile, "test-downloads"), args: ["--no-proxy-server", ...fileFixture.args, `--disable-extensions-except=${extension}`, `--load-extension=${extension}`]
});

try {
  const worker = browser.serviceWorkers()[0] ?? await browser.waitForEvent("serviceworker");
  await worker.evaluate(async () => {
    const deadline = Date.now() + 5000;
    while (!(await chrome.scripting.getRegisteredContentScripts({ ids: ["teams:content"] })).length) {
      if (Date.now() > deadline) throw new Error("Chat content script registration timed out");
      await new Promise(r => setTimeout(r, 50));
    }
  });
  await browser.route("https://teams.cloud.microsoft/**", route => {
    const path = new URL(route.request().url()).pathname;
    if (path === "/fixture.js") return route.fulfill({ contentType: "text/javascript", body: fixtureScript });
    const url = new URL(route.request().url());
    if (path.startsWith("/api/chatsvc/ca/") && url.searchParams.get("pageSize") === "200") {
      const older = url.searchParams.has("syncState");
      const day = older ? 1 : 2;
      const timestamp = new Date(Date.UTC(2026, 0, day));
      url.searchParams.set("syncState", "fixture-older");
      return route.fulfill({ json: {
        messages: [{ id: String(+timestamp), content: `API fixture ${day}`, imdisplayname: "Sam",
          originalarrivaltime: timestamp.toISOString(), messagetype: "Text" }],
        _metadata: older ? {} : { backwardLink: url.href }
      } });
    }
    if (path.includes("/api/")) return route.fulfill({ status: 404 });
    return route.fulfill({ contentType: "text/html", body: path === "/api-export" ? fixture.replaceAll("Fixture chat", "API conversation") : fixture });
  });
  await browser.route("https://contoso.sharepoint.com/**", route => route.fulfill({
    contentType: "text/html",
    body: `<!doctype html><title>Weekly demo</title><video width="480" height="270"></video>
      <div id="teams-chat-exporter-transcript-data" hidden data-vtt="WEBVTT&#10;&#10;1&#10;00:00:00.000 --> 00:00:01.000&#10;&lt;v Sam&gt;Hello&lt;/v&gt;"></div>`
  }));
  await browser.route("https://planner.cloud.microsoft/**", route => route.fulfill({ contentType: "text/html", body: "<h1>Release work</h1>" }));
  await browser.route("https://to-do.office.com/**", route => route.fulfill({ contentType: "text/html", body: "<title>Errands</title><h1 class='listTitle'>Errands</h1>" }));

  const target = await browser.newPage();
  await target.goto("https://teams.cloud.microsoft/");
  const [id] = await worker.evaluate(async () => (await chrome.tabs.query({ url: "https://teams.cloud.microsoft/*" })).map(t => t.id));
  // A standalone extension page normally sees itself as active. Supply the fixture tab
  // as the panel's window target, leaving content scripts, storage and messages real.
  const panel = await browser.newPage();
  await panel.addInitScript(tabId => {
    if (!location.href.startsWith("chrome-extension:")) return;
    const query = chrome.tabs.query.bind(chrome.tabs);
    chrome.tabs.query = async options => options.active ? [await chrome.tabs.get(tabId)] : query(options);
  }, id);
  await panel.goto(new URL("sidepanel.html", worker.url()).href);
  const home = panel.locator("#this-page");
  const action = name => home.getByRole("button", { name, exact: true });
  await home.getByText("Fixture chat", { exact: true }).waitFor();
  await action("History limits").click();
  await panel.waitForFunction(() => document.getElementById("teams-advanced").open);
  await target.evaluate(() => {
    document.body.innerHTML = '<h2>Weekly demo</h2><div id="intelligent-recap-focus-container"><button data-testid="intelligent-recap-instance-select-dropdown">Meeting date</button></div><iframe src="https://contoso.sharepoint.com/stream.aspx"></iframe>';
  });
  await target.waitForSelector("iframe");
  assert.equal(await panel.locator("#teams-advanced").isVisible(), true);
  await panel.locator("#detail-back").click();
  await action("Copy transcript").waitFor();
  await action("Download recording").waitFor();
  await action("Series transcripts").waitFor();
  assert.equal(await action("Extract this chat").count(), 0);
  const pendingDownload = panel.waitForEvent("download");
  await action("Download subtitles").click();
  const download = await pendingDownload;
  assert.match(await readFile(await download.path(), "utf8"), /<v Sam>Hello/);

  // Change the DOM in place, without navigating or emitting a tabs.onUpdated event.
  await target.evaluate(() => { document.body.innerHTML = '<header id="chat-header-weekly"><h2>Follow-up</h2></header>'; });
  await home.getByText("Follow-up", { exact: true }).waitFor();
  assert.equal(await action("Series transcripts").count(), 0);
  await target.reload();
  await home.getByText("Fixture chat", { exact: true }).waitFor();
  const opened = browser.waitForEvent("page");
  await action("Extract this chat").click();
  const viewer = await opened;
  await viewer.waitForURL("**/teams/pages/results/index.html?*");
  const saved = await worker.evaluate(() => chrome.storage.local.get("teamsChatData"));
  assert.deepEqual(saved.teamsChatData["Fixture chat"].map(message => message.id),
    Array.from({ length: 24 }, (_, i) => String(Date.UTC(2026, 0, i + 1))));
  await viewer.close();
  await panel.bringToFront();
  await panel.locator("#detail-back").click();

  await target.goto("https://teams.cloud.microsoft/api-export");
  await home.getByText("API conversation", { exact: true }).waitFor();
  const apiViewer = browser.waitForEvent("page");
  await action("Extract this chat").click();
  const apiResult = await apiViewer;
  await apiResult.waitForURL("**/teams/pages/results/index.html?*");
  const history = await worker.evaluate(() => chrome.storage.local.get("teamsChatData"));
  assert.deepEqual(history.teamsChatData["API conversation"].map(message => message.message), ["API fixture 1", "API fixture 2"]);
  await apiResult.close();
  await panel.bringToFront();
  await panel.locator("#detail-back").click();
  await target.goto("https://teams.cloud.microsoft/#/calendar");
  await home.getByText("Teams Calendar").waitFor();
  const libraryOpened = browser.waitForEvent("page");
  await action("My meetings").click();
  const library = await libraryOpened;
  await library.waitForURL(`**/teams/pages/meetings/index.html?tab=${id}`);
  await library.close();
  await panel.bringToFront();
  await target.goto("https://planner.cloud.microsoft/webui/basicplan/fixture/view/grid");
  await action("Add task").waitFor();
  await home.getByText("Release work", { exact: true }).waitFor();
  await target.goto("https://planner.cloud.microsoft/webui/premiumplan/00000000-1111-2222-3333-444444444441/view/grid");
  await action("Export plan for Jira").waitFor();
  await action("Leadership view").waitFor();
  await action("Review a Jira export").waitFor();
  await target.goto("https://to-do.office.com/tasks/id/fixture");
  await action("Export tasks").waitFor();
  await home.getByText("Errands", { exact: true }).waitFor();
  // Exercise the extension half of MCP against a real To Do tab. Only the
  // native port is simulated here; test:package covers the actual host.
  await worker.evaluate(() => {
    chrome.runtime.connectNative = () => {
      const listeners = [];
      const calls = new Map();
      const emit = message => listeners.forEach(fn => fn(message));
      globalThis.fixtureMcpCall = (tool, input = {}) => new Promise(resolve => {
        const id = crypto.randomUUID();
        calls.set(id, resolve);
        emit({ type: "call", id, tool, input });
      });
      setTimeout(() => emit({ type: "ready" }), 0);
      return {
        onMessage: { addListener: fn => listeners.push(fn) },
        onDisconnect: { addListener() {} }, disconnect() {},
        postMessage: message => { calls.get(message.id)(message.result); calls.delete(message.id); }
      };
    };
  });
  const start = await panel.evaluate(async () => {
    const { data } = await chrome.runtime.sendMessage({ module: "shell", action: "getSettings" });
    data.mcp.planner.enabled = true;
    await chrome.runtime.sendMessage({ module: "shell", action: "saveSettings", settings: data });
    return chrome.runtime.sendMessage({ module: "shell", action: "mcpStart" });
  });
  assert.equal(start.data?.mode, "on");
  const found = await worker.evaluate(() => globalThis.fixtureMcpCall("planner_list_tabs"));
  assert.deepEqual(found.data.tabs.map(tab => [tab.tabId, tab.service, tab.name]), [[id, "todo", "Errands"]]);
  const blocked = await worker.evaluate(() => globalThis.fixtureMcpCall("planner_apply_jira_sync", { previewId: "fixture", issueIds: ["DEMO-1"] }));
  assert.equal(blocked.ok, false);
  assert.match(blocked.error, /Allow reviewed writes/);
  const disabled = await worker.evaluate(() => globalThis.fixtureMcpCall("teams_list_tabs"));
  assert.equal(disabled.ok, false);
  assert.match(disabled.error, /MCP access.*turned off/);
  await checkOutlook(browser, worker, panel, target, id);
  await panel.locator("#settings-button").click();
  await panel.getByRole("button", { name: "Enable all available MCP tools" }).click();
  await panel.waitForFunction(() => Array.from(document.querySelectorAll("#settings-mcp input")).filter(input => input.checked).length === 4);
  assert.equal(await panel.getByRole("checkbox", { name: /Allow reviewed writes/ }).isChecked(), false);
  assert.equal(await panel.getByRole("button", { name: "Enable all available MCP tools" }).isDisabled(), true);
  await panel.locator("#detail-back").click();
  await target.goto("https://to-do.office.com/tasks/id/fixture");
  await checkServicePages(browser, worker, panel, target, id);
  await checkLiveTeams(browser, worker, panel, target, id);
  await checkSharePointLists(browser, worker, panel, target, id);
  await checkArticleView(browser, panel, target);
  await target.goto("about:blank");
  await action("Chat viewer").waitFor();
  await action("Recent Planner exports").waitFor();
  await panel.locator('[data-tool-id="teams-meetings"]').click();
  await panel.waitForFunction(() => document.getElementById("teams-open-meetings").disabled);
  await panel.locator("#detail-back").click();
  await worker.evaluate(() => chrome.storage.local.set({ "m365-tools-settings": { modules: { teams: false } } }));
  await action("Chat viewer").waitFor({ state: "hidden" });
  await action("Recent Planner exports").waitFor();
  console.log("PASS: contextual actions, frame transcript download, chat extraction, Planner, To Do and unrelated tabs");
} finally {
  await browser.close();
  fileFixture.server.close();
  await rm(profile, { recursive: true, force: true });
}
