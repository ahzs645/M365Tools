import assert from "node:assert/strict";

// Called from the launcher fixture with its real extension worker and isolated Chrome profile.
export async function checkServicePages(browser, worker, panel, target, id) {
  const call = (tool, input) => worker.evaluate(([name, args]) => globalThis.fixtureMcpCall(name, args), [tool, input]);
  // Chrome starts extension-created navigations before Playwright attaches network
  // routing. Stage each new fixture tab at about:blank until Playwright sees it.
  const onPage = () => worker.evaluate(() => { globalThis.fixtureAttached++; }).catch(() => {});
  browser.on("page", onPage);
  await worker.evaluate(() => {
    const create = chrome.tabs.create.bind(chrome.tabs);
    globalThis.fixtureCreate = create;
    globalThis.fixtureAttached = 0;
    chrome.tabs.create = async options => {
      const previous = globalThis.fixtureAttached;
      const tab = await create({ ...options, url: "about:blank" });
      const deadline = Date.now() + 5000;
      while (globalThis.fixtureAttached <= previous) {
        if (Date.now() > deadline) throw new Error("Fixture tab did not attach");
        await new Promise(resolve => setTimeout(resolve, 20));
      }
      return chrome.tabs.update(tab.id, { url: options.url });
    };
  });
  const opened = await call("planner_open_page", { service: "todo" });
  assert.equal(opened.data.tabId, id);
  assert.equal(opened.data.reused, true);
  assert.equal(opened.data.name, "Errands");

  const todoOrigin = "https://substrate.office.com";
  await browser.route(todoOrigin + "/**", route => {
    const url = new URL(route.request().url());
    const headers = { "access-control-allow-origin": "https://to-do.office.com", "access-control-allow-headers": "*" };
    if (route.request().method() === "OPTIONS") return route.fulfill({ status: 204, headers });
    if (url.pathname.endsWith("/taskfolders")) return route.fulfill({ headers, json: {
      Value: [{ Id: "first", Name: "Errands" }, { Id: "second", Name: "Errands" }]
    } });
    assert.ok(url.pathname.endsWith("/taskfolders/second/tasks"));
    return route.fulfill({ headers, json: url.searchParams.has("next")
      ? { Value: [{ Id: "b", Subject: "Pick up parcel", Status: "Completed" }] }
      : { Value: [{ Id: "a", Subject: "Pick up keys" }], "@odata.nextLink": "?next=1" } });
  });
  await target.evaluate(() => { window.__todoToken = "fixture-only"; });
  const choices = await call("planner_read_tasks", { tabId: id, name: "Errands" });
  assert.equal(choices.data?.status, "choose_list", JSON.stringify(choices));
  assert.deepEqual(choices.data.candidates.map(v => v.resourceId), ["first", "second"]);
  const first = await call("planner_read_tasks", { tabId: id, resourceId: "second", limit: 1 });
  assert.equal(first.data?.tasks[0].title, "Pick up keys", JSON.stringify(first));
  assert.equal(first.data.nextOffset, 1);
  const second = await call("planner_read_tasks", { tabId: id, resourceId: "second", offset: 1 });
  assert.equal(second.data.tasks[0].completed, true);
  assert.equal(second.data.nextOffset, null);

  const movedList = "https://to-do.office.com/tasks/id/moved";
  await browser.route(movedList, route => route.fulfill({
    status: 302, headers: { location: "https://to-do.office.com/tasks/id/replacement" }
  }));
  const moved = await call("planner_open_page", { service: "todo", url: movedList });
  assert.equal(moved.data?.status, "destination_changed", JSON.stringify(moved));

  const planUrl = "https://planner.cloud.microsoft/webui/basicplan/fixture/view/grid";
  await browser.route(planUrl, route => route.fulfill({ contentType: "text/html",
    body: "<h1>Release work</h1>" }));
  const [a, b] = await Promise.all([call("planner_open_page", { service: "planner", url: planUrl }),
    call("planner_open_page", { service: "planner", url: planUrl })]);
  assert.equal(a.data?.status, "ready", JSON.stringify(a));
  assert.equal(a.data.tabId, b.data.tabId);
  assert.equal(a.data.reused, false);
  const reused = await call("planner_open_page", { service: "planner", url: planUrl });
  assert.equal(reused.data.tabId, a.data.tabId);
  assert.equal(reused.data.reused, true);
  assert.equal(await worker.evaluate(tabId => chrome.tabs.get(tabId).then(t => t.active), a.data.tabId), false);
  const content = await worker.evaluate(async tabId => (await chrome.scripting.executeScript({
    target: { tabId }, func: () => ({ url: location.href, title: document.title, h1: document.querySelector("h1")?.textContent })
  }))[0]?.result, a.data.tabId);
  assert.equal(content.h1, "Release work", JSON.stringify({ content, open: a.data, tabs: browser.pages().map(p => p.url()) }));
  const badPlan = await call("planner_read_tasks", { tabId: a.data.tabId, resourceId: "other-plan" });
  assert.match(badPlan.error, /different plan/);
  await worker.evaluate(() => {
    const original = globalThis.fetch;
    globalThis.fetch = (url, options) => {
      if (String(url) === "https://graph.microsoft.com/v1.0/planner/plans/fixture/tasks") {
        return Promise.resolve(Response.json({ value: [{ id: "task-1", title: "Ship", percentComplete: 100 }] }));
      }
      return original(url, options);
    };
  });
  const planPage = browser.pages().find(page => page.url() === planUrl);
  await planPage.evaluate(() => { window.__plannerGraphToken = "fixture-only"; });
  await planPage.waitForFunction(() => {
    const value = document.getElementById("planner-exporter-bridge")?.getAttribute("data-planner-context");
    return value && JSON.parse(value).token === "fixture-only";
  });
  const tasks = await call("planner_read_tasks", { tabId: a.data.tabId, resourceId: "fixture" });
  assert.deepEqual(tasks.data?.tasks, [{ id: "task-1", title: "Ship", due: null, completed: true }], JSON.stringify(tasks));

  await panel.evaluate(async () => {
    const { data } = await chrome.runtime.sendMessage({ module: "shell", action: "getSettings" });
    data.mcp.sharepoint.enabled = true;
    data.mcp.teams.enabled = true;
    await chrome.runtime.sendMessage({ module: "shell", action: "saveSettings", settings: data });
  });
  const badLink = await call("sharepoint_open_recording", { url: "https://example.org/stream.aspx" });
  assert.equal(badLink.ok, false);
  const player = await call("sharepoint_open_recording", { url: "https://contoso.sharepoint.com/stream.aspx?id=fixture" });
  assert.equal(player.data?.status, "ready", JSON.stringify(player));
  const status = await call("sharepoint_get_transcript_status", { tabId: player.data.tabId });
  assert.equal(status.data.available, true);

  await browser.route("https://teams.cloud.microsoft/", route => route.fulfill({ contentType: "text/html",
    body: '<button aria-label="Calendar" aria-pressed="false" onclick="this.setAttribute(\'aria-pressed\', \'true\')">Calendar</button>' }));
  const calendar = await call("teams_open_page", { view: "calendar" });
  assert.equal(calendar.data?.calendar, true, JSON.stringify(calendar));
  const sameCalendar = await call("teams_open_page", { view: "calendar" });
  assert.equal(sameCalendar.data.tabId, calendar.data.tabId);

  const login = "https://login.microsoftonline.com/fixture";
  await browser.route(login, route => route.fulfill({ contentType: "text/html", body: "<title>Sign in</title>" }));
  const loginLink = "https://contoso.sharepoint.com/stream.aspx?id=signin";
  await browser.route(loginLink, route => route.fulfill({ status: 302, headers: { location: login } }));
  const signIn = await call("sharepoint_open_recording", { url: loginLink });
  assert.equal(signIn.data?.status, "sign_in_required", JSON.stringify(signIn));
  assert.equal(await worker.evaluate(tabId => chrome.tabs.get(tabId).then(t => t.active), signIn.data.tabId), true);
  const sameSignIn = await call("sharepoint_open_recording", { url: loginLink });
  assert.equal(sameSignIn.data.tabId, signIn.data.tabId);

  await panel.bringToFront();
  await panel.locator("#settings-button").click();
  await panel.locator("#connected-pages summary").click();
  const planButton = panel.locator("#connected-page-list button").filter({ hasText: "Release work" });
  await planButton.click();
  assert.equal(await worker.evaluate(tabId => chrome.tabs.get(tabId).then(t => t.active), a.data.tabId), true);
  await worker.evaluate(tabId => chrome.tabs.remove(tabId), a.data.tabId);
  await panel.bringToFront();
  await planButton.waitFor({ state: "detached" });
  await panel.locator("#detail-back").click();
  await worker.evaluate(() => { chrome.tabs.create = globalThis.fixtureCreate; });
  browser.off("page", onPage);
  console.log("PASS: service tab reuse, sign-in handoff, Calendar, recording, Basic and paged To Do reads, duplicate names and Connected pages");
}
