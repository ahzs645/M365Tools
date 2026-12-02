import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright";

const extension = fileURLToPath(new URL("../../dist", import.meta.url));
const listId = "00000000-1111-4222-8333-444444444444";
const name = "Request queue";
const columns = [{ name: "Title", displayName: "Request title" }, { name: "Stage", displayName: "Request stage" },
  { name: "Created", displayName: "Created" }];

async function inProfile(host, run) {
  const profile = await mkdtemp(join(tmpdir(), "m365-preset-"));
  const browser = await chromium.launchPersistentContext(profile, { channel: "chromium", args: ["--no-proxy-server",
    "--host-resolver-rules=MAP * ~NOTFOUND", "--disable-extensions-except=" + extension, "--load-extension=" + extension] });
  try {
    const site = "https://" + host + ".sharepoint.com/sites/Support";
    const url = site + "/Lists/Requests";
    await browser.route("https://" + host + ".sharepoint.com/**", route => {
      const u = new URL(route.request().url());
      if (u.pathname.endsWith("/columns")) return route.fulfill({ json: { value: columns } });
      if (u.pathname.endsWith("/lists")) return route.fulfill({ json: { value: [{ id: listId,
        displayName: "Requests", webUrl: url, list: { template: "genericList" } }] } });
      if (u.pathname.endsWith("/items")) {
        const second = u.searchParams.has("cursor"); u.searchParams.set("cursor", "2");
        return route.fulfill({ json: { value: [{ id: second ? "2" : "1", fields: {
          Title: second ? host + " follow-up" : "Closed request", Stage: second ? "Open" : "Closed", Created: "2026-11-01" } }],
          ...(!second && { "@odata.nextLink": u.href }) } });
      }
      return route.fulfill({ contentType: "text/html", body: "<title>Requests</title>" });
    });
    const worker = browser.serviceWorkers()[0] ?? await browser.waitForEvent("serviceworker");
    const target = await browser.newPage(); await target.goto(url);
    const [tabId] = await worker.evaluate(async () => (await chrome.tabs.query({ url: "https://*.sharepoint.com/*" })).map(t => t.id));
    const panel = await browser.newPage();
    await panel.addInitScript(id => {
      const query = chrome.tabs.query.bind(chrome.tabs);
      chrome.tabs.query = async options => options.active ? [await chrome.tabs.get(id)] : query(options);
    }, tabId);
    await panel.setViewportSize({ width: 368, height: 740 });
    await panel.goto(new URL("sidepanel.html", worker.url()).href);
    await panel.locator("#this-page").getByRole("button", { name: "Browse lists & libraries" }).click();
    await panel.locator("#sp-new").waitFor();
    return await run(panel);
  } finally { await browser.close(); await rm(profile, { recursive: true, force: true }); }
}

async function downloaded(panel, button) {
  const pending = panel.waitForEvent("download");
  await button.click();
  const download = await pending;
  return { name: download.suggestedFilename(), mimeType: "application/json", buffer: await readFile(await download.path()) };
}
async function checkDashboard(panel) {
  await panel.waitForFunction(() => document.querySelector("#sp-count").textContent === "1");
  assert.deepEqual(await panel.locator("#sp-stats dt").allTextContents(), ["Total items", "Open requests"]);
  assert.deepEqual(await panel.locator("#sp-stats dd").allTextContents(), ["2","1"]);
  assert.equal(await panel.locator("#sp-filter-label").textContent(), "Workflow stage");
  assert.equal(await panel.locator("#sp-filter-dates").isVisible(), false);
  assert.deepEqual(await panel.locator("[data-article-export]:visible").evaluateAll(nodes => nodes.map(n => n.dataset.articleExport)), ["csv"]);
  assert.equal(await panel.locator("#sp-article-status").inputValue(), "Open");
}
const file = await inProfile("author", async panel => {
  await panel.locator("#sp-new").click();
  const form = panel.locator("#sp-builder");
  await form.getByLabel("Preset name").fill(name);
  await form.getByLabel("Dashboard title").fill("Requests overview");
  await form.locator("summary", { hasText: "Item fields" }).click();
  await form.getByRole("checkbox", { name: "Request stage", exact: true }).check();
  await form.getByLabel("Filter column").selectOption({ label: "Request stage" });
  await form.getByLabel("Filter label").fill("Workflow stage");
  await form.getByLabel("Default value").fill("Open");
  await form.getByLabel("Filter by creation date").uncheck();
  await form.getByRole("button", { name: "Add statistic" }).click();
  await form.getByLabel("Statistic label").last().fill("Open requests");
  await form.getByLabel("Calculation").last().selectOption("equals");
  await form.getByLabel("Statistic column").last().selectOption("Stage");
  await form.getByLabel("Value to count").last().fill("Open");
  await form.getByLabel("Metadata JSON", { exact: true }).uncheck();
  assert.equal(await form.getByLabel("Photos", { exact: true }).isVisible(), false);
  assert.ok(await panel.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  const shared = await downloaded(panel, form.getByRole("button", { name: "Download preset file" }));
  assert.equal(shared.name, name + ".preset.json");
  await form.getByRole("button", { name: "Save and open preset" }).click();
  await checkDashboard(panel);
  await panel.locator("#sp-dashboard-edit").click();
  await form.getByLabel("Statistic label").last().fill("Discard me");
  await form.getByRole("button", { name: "Cancel", exact: true }).click();
  await checkDashboard(panel);
  return shared;
});
await inProfile("recipient", async panel => {
  assert.deepEqual(await panel.locator("#sp-saved option").allTextContents(), ["Custom selection"]);
  const bad = JSON.parse(file.buffer);
  bad.fields.push("AbsentColumn");
  await panel.locator("#sp-import").setInputFiles({ ...file, buffer: Buffer.from(JSON.stringify(bad)) });
  await panel.getByRole("heading", { name: "Match imported columns" }).waitFor();
  await panel.locator("#sp-builder").getByRole("button", { name: "Cancel" }).click();
  await panel.locator("#sp-import").setInputFiles(file);
  await checkDashboard(panel);
  const csv = await downloaded(panel, panel.getByRole("button", { name: "Export CSV", exact: true }));
  assert.equal(csv.buffer.toString(), '"ID","Title","Stage"\r\n"2","recipient follow-up","Open"');
  await panel.locator("#sp-keep").click();
  await panel.locator("#sp-keep").waitFor({ state: "hidden" });
  await panel.locator("#sp-view-browse").click();
  assert.equal(await panel.locator("#sp-saved").inputValue(), name);
  await panel.locator("#sp-saved").selectOption("");
  await panel.locator("#sp-saved").selectOption(name);
  await checkDashboard(panel);
});
await inProfile("mapped", async panel => {
  // Change an internal column name as if the preset came from a differently provisioned site.
  const shared = JSON.parse(file.buffer);
  shared.fields = shared.fields.map(f => f === "Stage" ? "OldStage" : f);
  shared.view.statusField = shared.equals.field = shared.view.cards[1].field = "OldStage";
  await panel.locator("#sp-import").setInputFiles({ ...file, buffer: Buffer.from(JSON.stringify(shared)) });
  await panel.locator("#sp-builder").getByLabel("OldStage").selectOption("Stage");
  await panel.getByRole("button", { name: "Open mapped preset" }).click();
  await checkDashboard(panel);
});
console.log("PASS: SharePoint preset builder, edit cancellation, cross-profile import, column validation and filtered CSV.");
