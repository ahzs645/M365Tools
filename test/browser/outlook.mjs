import assert from "node:assert/strict";

export async function checkOutlook(browser, worker, panel, target, tabId) {
  const origin = "https://outlook.office.com";
  const mailbox = `<!doctype html><title>Outlook Mail</title>
    <div id="searchBoxId-Mail"><form role="search"><input id="topSearchInput" role="combobox" aria-label="Search for email, meetings, files and more."><button type="submit">Search</button></form></div>
    <h1 data-testid="folder-title">Inbox</h1>
    <div role="listbox" aria-label="Message list">
      <div role="option" aria-label="Release planning from Example Sender">
        <span data-testid="message-subject">Release planning</span>
        <span data-testid="message-sender">Example Sender</span>
        <time datetime="2026-12-03T18:00:00Z">3 December</time>
      </div>
      <div role="option" aria-label="Another visible email">Another visible email</div>
    </div>
    <section aria-label="Reading pane"><h2 class="allowTextSelection">Already open</h2><div role="document">Fixture body</div></section>
    <section hidden aria-label="Reading pane"><div role="document">Hidden body</div></section>
    <script>
      document.querySelector("form").addEventListener("submit", event => {
        event.preventDefault();
        const query = event.currentTarget.elements[0].value;
        if (query === "stale") return;
        event.currentTarget.elements[0].value = "";
        const list = document.querySelector('[role="listbox"]');
        list.innerHTML = '<h2 role="heading">Results</h2>' + (query === "missing" ? "<p>No results</p>" :
          '<div role="option" aria-label="Release search hit"><span data-testid="message-subject">Release search hit</span></div>');
      });
    </script>`;
  await browser.route(origin + "/mail/**", route => route.fulfill({ contentType: "text/html", body: mailbox }));
  await target.goto(origin + "/mail/");
  await panel.locator("#this-page").getByRole("button", { name: "Outlook Mail tools" }).waitFor();
  const call = (name, input = {}) => worker.evaluate(([tool,args]) => globalThis.fixtureMcpCall(tool,args), [name,input]);
  const disabled = await call("outlook_list_tabs");
  assert.match(disabled.error, /MCP access for Outlook/);
  await panel.evaluate(async () => {
    const { data } = await chrome.runtime.sendMessage({ module: "shell", action: "getSettings" });
    data.mcp.outlook.enabled = true;
    await chrome.runtime.sendMessage({ module: "shell", action: "saveSettings", settings: data });
  });

  await worker.evaluate(() => {
    const contains = chrome.permissions.contains.bind(chrome.permissions);
    globalThis.fixtureOutlookPermission = false;
    chrome.permissions.contains = args => args.origins?.includes("https://outlook.office.com/*")
      ? Promise.resolve(globalThis.fixtureOutlookPermission) : contains(args);
  });
  const denied = await call("outlook_list_messages", { tabId });
  assert.match(denied.error, /Grant Outlook access/);
  const openDenied = await call("outlook_open_page", { tabId });
  assert.equal(openDenied.data?.status, "permission_required", JSON.stringify(openDenied));
  await worker.evaluate(() => { globalThis.fixtureOutlookPermission = true; });

  const listTabs = await call("outlook_list_tabs");
  assert.ok(listTabs.data?.tabs.some(tab => tab.tabId === tabId && tab.access));
  const opened = await call("outlook_open_page", { tabId });
  assert.equal(opened.data?.status, "ready", JSON.stringify(opened));
  assert.equal(opened.data?.reused, true);
  const inbox = await call("outlook_list_messages", { tabId, limit: 1 });
  assert.equal(inbox.data?.messages[0].subject, "Release planning", JSON.stringify(inbox));
  assert.equal(inbox.data?.messages[0].sender, "Example Sender");
  assert.equal(inbox.data?.truncated, true);
  const openMessage = await call("outlook_read_open_message", { tabId });
  assert.equal(openMessage.data?.text, "Fixture body", JSON.stringify(openMessage));
  const search = await call("outlook_search_mail", { tabId, query: "release" });
  assert.equal(search.data?.status, "ready", JSON.stringify(search));
  assert.equal(search.data?.messages[0].subject, "Release search hit");
  assert.equal(search.data?.displayedQuery, null);
  assert.equal(search.data?.query, "release");
  const stale = await call("outlook_search_mail", { tabId, query: "stale" });
  assert.equal(stale.data?.status, "search_unverified", JSON.stringify(stale));
  assert.equal(stale.data?.messages, undefined);
  const noResults = await call("outlook_search_mail", { tabId, query: "missing" });
  assert.equal(noResults.data?.status, "ready", JSON.stringify(noResults));
  assert.equal(noResults.data?.noMatches, true);
  assert.deepEqual(noResults.data?.messages, []);
  console.log("PASS: Outlook module, browser permission gate, tab reuse, visible mail, reading pane and verified search");
}
