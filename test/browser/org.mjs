import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright";

const extension = fileURLToPath(new URL("../../dist", import.meta.url));
const profile = await mkdtemp(join(tmpdir(), "m365-org-"));
const context = await chromium.launchPersistentContext(profile, {
  channel: "chromium", viewport: { width: 1280, height: 950 },
  downloadsPath: join(profile, "test-downloads"),
  args: [`--disable-extensions-except=${extension}`, `--load-extension=${extension}`]
});

try {
  const worker = context.serviceWorkers()[0] ?? await context.waitForEvent("serviceworker");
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

    const titles = ["Registered Nurse", "Clinical Informatics Specialist", "Health Records Clerk", "Dietitian", "Director, Digital Health", "Medical Imaging Technologist"];
    const companies = [
      ["Northern Health", [18, 5, 7, 3, 2, 0]],
      ["Interior Health", [12, 4, 5, 0, 1, 8]],
      ["Fraser Health", [25, 8, 14, 10, 0, 9]]
    ];
    const profiles = [];
    for (const [company, counts] of companies) {
      for (const [titleIndex, total] of counts.entries()) {
        for (let index = 0; index < total; index++) {
          const id = String(profiles.length + 1);
          profiles.push({
            id, displayName: `Sample Person ${id}`, jobTitle: index === 1 ? titles[titleIndex].toLowerCase() : titles[titleIndex],
            companyName: index === 1 ? ` ${company.toLowerCase()} ` : company, userPrincipalName: `sample${id}@example.test`,
            accountEnabled: true, userType: "Member", department: "Sample Patient Services"
          });
        }
      }
    }
    profiles.push({ id: "missing", displayName: "=1+1", userType: "Guest", accountEnabled: false });
    globalThis.orgFixture = { pageCalls: 0, refreshCalls: 0, rejectPageLink: false, total: profiles.length };
    const expected = "https://graph.microsoft.com/v1.0/users";
    const next = expected + "?$skiptoken=two";
    const actualFetch = globalThis.fetch;
    const json = (data, init) => Response.json(data, init);
    chrome.permissions.contains = async () => true;
    globalThis.fetch = async (url, init) => {
      const target = new URL(url);
      if (target.origin === "https://login.microsoftonline.com") {
        if (target.pathname.endsWith("/devicecode")) {
          return json({ device_code: "private-device-code", user_code: "SAMPLE-CODE", expires_in: 900, interval: 5 });
        }
        const params = init.body;
        if (params.get("grant_type") === "refresh_token") {
          globalThis.orgFixture.refreshCalls++;
          return json({ access_token: "fixture-refreshed-token", refresh_token: "fixture-refresh", expires_in: 3600, scope: "User.Read.All" });
        }
        if (params.get("device_code") !== "private-device-code") return json({ error: "invalid_grant" }, { status: 400 });
        return json({ access_token: "fixture-original-token", refresh_token: "fixture-refresh", expires_in: 30, scope: "User.Read.All" });
      }
      if (target.origin + target.pathname === expected) {
        if (init.headers.Authorization !== "Bearer fixture-refreshed-token") return json({}, { status: 401 });
        const fixture = globalThis.orgFixture;
        fixture.pageCalls++;
        if (fixture.pageCalls === 1) return json({}, { status: 429, headers: { "Retry-After": "0" } });
        if (fixture.rejectPageLink) return json({ value: profiles.slice(0, 1), "@odata.nextLink": "https://wrong.example.test/v1.0/users" });
        if (target.searchParams.has("$skiptoken")) return json({ value: profiles.slice(60) });
        if (!target.searchParams.get("$select")?.includes("companyName")) return json({}, { status: 400 });
        return json({ value: profiles.slice(0, 61), "@odata.nextLink": next });
      }
      if (target.origin + decodeURIComponent(target.pathname) === expected + "/sample1@example.test") {
        if (init.headers.ConsistencyLevel !== "eventual" || !target.searchParams.get("$expand")?.includes("$levels=max")) return json({}, { status: 400 });
        return json({ ...profiles[0], manager: { ...profiles[18], manager: profiles[32] } });
      }
      if (target.origin + decodeURIComponent(target.pathname) === expected + "/sample1@example.test/directReports") {
        return json({ value: [profiles[2]] });
      }
      return actualFetch(url, init);
    };
  });

  const panel = await context.newPage();
  await panel.goto(new URL("sidepanel.html", worker.url()).href);
  const [org] = await Promise.all([
    context.waitForEvent("page"), panel.getByRole("button", { name: "Org explorer", exact: true }).click()
  ]);
  await org.getByRole("heading", { name: "Org explorer" }).waitFor();
  await org.locator("#csv").setInputFiles({
    name: "scoped-directory.csv", mimeType: "text/csv",
    buffer: Buffer.from("Display name,Job title,Department,Company name\nTaylor,Advisor,Digital,Sample Company")
  });
  await org.locator("#filename").getByText(/scoped-directory.csv/).waitFor();
  await org.reload();
  await org.locator("#filename").getByText(/scoped-directory.csv/).waitFor();

  const bridge = await panel.evaluate(async () => {
    const { data } = await chrome.runtime.sendMessage({ module: "shell", action: "getSettings" });
    data.mcp.teams.enabled = true;
    await chrome.runtime.sendMessage({ module: "shell", action: "saveSettings", settings: data });
    return chrome.runtime.sendMessage({ module: "shell", action: "mcpStart" });
  });
  assert.equal(bridge.data?.mode, "on");
  const call = (tool, input = {}) => worker.evaluate(([name, args]) => globalThis.fixtureMcpCall(name, args), [tool, input]);
  const imported = await call("teams_org_search", { view: "companies" });
  assert.equal(imported.data.items[0].label, "Sample Company");

  await org.evaluate(() => { chrome.permissions.request = async () => true; });
  await org.getByText("Connect Microsoft Graph", { exact: true }).click();
  await org.getByLabel("Directory (tenant) ID").fill("11111111-1111-4111-8111-111111111111");
  await org.getByLabel("Application (client) ID").fill("22222222-2222-4222-8222-222222222222");
  await org.getByRole("button", { name: "Get sign-in code" }).click();
  await org.getByText("SAMPLE-CODE").waitFor();
  await org.locator("#filename").getByText(/Microsoft Graph/).waitFor();
  const status = await call("teams_org_status");
  const graph = await worker.evaluate(() => globalThis.orgFixture);
  assert.equal(status.data.snapshot.count, graph.total);
  assert.equal(graph.pageCalls, 3);
  assert.equal(graph.refreshCalls, 1);
  assert.doesNotMatch(JSON.stringify(status), /private-device-code|fixture-refresh/);

  const result = await call("teams_org_search", { view: "people", company: "Northern Health", field: "title", query: "registered nurse", limit: 1 });
  assert.equal(result.data.total, 18);
  assert.equal(result.data.nextOffset, 1);
  const continuation = await call("teams_org_search", { view: "people", company: "Northern Health", field: "title", query: "registered nurse", limit: 1, offset: 1, snapshotId: result.data.snapshot.id });
  assert.notEqual(continuation.data.items[0].name, result.data.items[0].name);
  const person = await call("teams_org_profile", { person: "sample1@example.test", snapshotId: status.data.snapshot.id });
  assert.equal(person.data.person.title, "Registered Nurse");
  assert.deepEqual(person.data.reporting.managers.map(manager => manager.name), ["Sample Person 19", "Sample Person 33"]);
  assert.deepEqual(person.data.reporting.directReports.map(report => report.name), ["Sample Person 3"]);
  const compare = await call("teams_org_compare", { companies: ["Northern Health", "Interior Health"], sharedOnly: true });
  const nurses = compare.data.items.find(item => item.title.toLowerCase() === "registered nurse");
  assert.equal(nurses.companyCount, 2);
  assert.deepEqual(Object.fromEntries(nurses.counts.map(item => [item.company.toLowerCase(), item.count])), { "northern health": 18, "interior health": 12 });

  await org.getByRole("button", { name: "Compare authorities" }).click();
  const rnCell = org.getByRole("button", { name: /18 matching accounts for registered nurse at northern health/i });
  await rnCell.waitFor();
  await org.getByRole("heading", { name: "Matching accounts by company" }).waitFor();
  await org.locator("#graph-status").getByText(/connected for this Chrome session/).waitFor();
  if (process.env.M365_ORG_SCREENSHOT) await org.screenshot({ path: process.env.M365_ORG_SCREENSHOT, fullPage: true });
  await rnCell.click();
  await org.getByRole("table", { name: "People" }).waitFor();
  assert.equal(await org.locator("#rows tr").count(), 18);
  await org.getByRole("button", { name: "Sample Person 1", exact: true }).click();
  const personDialog = org.getByRole("dialog", { name: "Sample Person 1" });
  await personDialog.getByRole("list", { name: "" }).first().getByText("Sample Person 19").waitFor();
  await personDialog.getByRole("button", { name: "Close" }).click();

  await org.getByText("Download full CSV", { exact: true }).click();
  const pendingDownload = org.waitForEvent("download");
  await org.getByRole("button", { name: "Position counts" }).click();
  const positionCsv = await pendingDownload;
  assert.match(await readFile(await positionCsv.path(), "utf8"), /medical imaging technologist,17/i);

  const exportPageEvent = context.waitForEvent("page");
  const requested = call("teams_org_download", { kind: "accounts" });
  const exportPage = await exportPageEvent;
  const exported = await exportPage.waitForEvent("download");
  const downloadResult = await requested;
  assert.equal(downloadResult.data.status, "started");
  assert.equal(typeof downloadResult.data.downloadId, "number");
  const csv = await readFile(await exported.path(), "utf8");
  assert.equal(csv.trim().split(/\r?\n/).length, graph.total + 1);
  assert.match(csv, /'=1\+1/);

  await worker.evaluate(() => { globalThis.orgFixture.rejectPageLink = true; });
  assert.equal((await call("teams_org_refresh")).data.sync.state, "running");
  await org.locator("#graph-status").getByText(/invalid directory page link/).waitFor();
  assert.equal((await call("teams_org_status")).data.snapshot.id, status.data.snapshot.id);
  await org.getByRole("button", { name: "Disconnect Graph" }).click();
  await org.getByText("Connect Microsoft Graph", { exact: true }).waitFor();
  await org.getByRole("button", { name: "Clear directory" }).click();
  await org.locator("#directory").waitFor({ state: "hidden" });
  assert.equal((await call("teams_org_status")).data.snapshot, null);
  console.log("PASS: persistent CSV, OAuth simulation, Graph paging/throttling/refresh, MCP search and export, comparison charts, drill-down and atomic sync failure");
} finally {
  await context.close();
  await rm(profile, { recursive: true, force: true });
}
