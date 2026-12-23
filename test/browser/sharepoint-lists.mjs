import { checkArticleFiles } from "./sharepoint-files.mjs";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";

export async function checkSharePointLists(browser, worker, panel, target, tabId) {
  const site = "https://contoso.sharepoint.com/sites/Editorial";
  const listId = "00000000-1111-4222-8333-444444444444";
  const preset = JSON.parse(await readFile(new URL("../../src/modules/sharepoint/static/presets/accepted-articles.json", import.meta.url)));
  const call = (name, args) => worker.evaluate(([n,a]) => globalThis.fixtureMcpCall(n,a), [name,args]);
  await browser.route(site + "/**", r => r.fulfill({ contentType: "text/html", body: "<title>Editorial</title><h1>Articles</h1>" }));
  await browser.route("https://contoso.sharepoint.com/_api/v2.0/**", route => {
    assert.equal(route.request().method(), "GET");
    const u = new URL(route.request().url());
    const next = new URL(u); next.searchParams.set("$skiptoken", "next");
    let data;
    if (u.pathname.endsWith("/sites")) data = { value: [{ displayName: "Editorial", webUrl: site }] };
    else if (u.pathname.endsWith("/lists")) data = { value: [{ id: listId, displayName: "Articles", list: { template: "documentLibrary" } }] };
    else if (u.pathname.endsWith("/columns")) data = { value: preset.fields.map(name => ({ name, displayName: name })) };
    else if (u.pathname.endsWith("/items")) {
      assert.ok(u.searchParams.get("expand").includes("Internal_x0020_Status"));
      data = u.searchParams.has("$skiptoken")
        ? { value: [{ id: "2", fields: { Title: 'Two, "quoted"', Internal_x0020_Status: "Accepted", Created: "2026-11-01T12:00:00Z" } }] }
        : { value: [{ id: "1", fields: { Title: "Draft", Internal_x0020_Status: "Draft" } }], "@odata.nextLink": next.href };
    } else throw new Error("Unexpected fixture endpoint " + u.pathname);
    return route.fulfill({ json: data });
  });
  await target.goto(site + "/Lists/Articles/AllItems.aspx");
  await panel.locator("#this-page").getByRole("button", { name: "Browse lists & libraries" }).click();
  await panel.locator("#sp-list option").filter({ hasText: "Articles" }).waitFor({ state: "attached" });
  await panel.locator("#sp-list").selectOption(listId);
  await panel.locator("#sp-import").setInputFiles({ name: "preset.json", mimeType: "application/json", buffer: Buffer.from(JSON.stringify(preset)) });
  await panel.waitForFunction(() => document.querySelector("#sp-name").value === "Accepted articles");
  await panel.locator("#sp-save").click();
  await panel.getByText("Saved Accepted articles.").waitFor();
  await panel.locator("#sp-preview").click();
  await panel.getByText("0 matching items on this page. More pages are available.").waitFor();
  const file = panel.waitForEvent("download");
  await panel.locator("#sp-export").click();
  const download = await file;
  assert.equal(download.suggestedFilename(), "Accepted articles.csv");
  const output = await readFile(await download.path(), "utf8");
  assert.match(output, /"Two, ""quoted"""/); assert.doesNotMatch(output, /Draft/);
  await panel.getByText("Exported 1 items.").waitFor();
  const shared = panel.waitForEvent("download");
  await panel.locator("#sp-share").click();
  assert.deepEqual(JSON.parse(await readFile(await (await shared).path(), "utf8")), preset);
  await checkArticleFiles(browser, panel, site, listId, { tabId, siteUrl: site, listId, presetName: preset.name }, call);
  await panel.locator("#detail-back").click();
  assert.ok((await call("sharepoint_list_site_tabs", {})).data.tabs.some(t => t.tabId === tabId && t.siteUrl === site));
  const opened = await call("sharepoint_open_site", { url: site });
  assert.equal(opened.data?.tabId, tabId, JSON.stringify(opened));
  assert.equal(opened.data.status, "ready");
  assert.equal((await call("sharepoint_list_presets", {})).data.presets[0].name, preset.name);
  const search = await call("sharepoint_browse_lists", { tabId, collection: "sites", search: "editorial" });
  assert.deepEqual(search.data.values, [{ id: site, name: "Editorial" }]);

  const origin = new URL(site).origin;
  const documentUrl = site + "/Shared%20Documents/Issue%201.pdf";
  await browser.route(`${origin}/**/_api/search/query?*`, route => {
    const url = new URL(route.request().url());
    const tenant = url.pathname === "/_api/search/query";
    assert.equal(route.request().method(), "GET");
    assert.equal(url.searchParams.get("querytext"), `'"editor''s" AND "issue" AND Path:"${tenant ? origin + "/" : site}"'`);
    assert.equal(url.searchParams.get("rowlimit"), "1");
    const row = (title, path) => ({ Cells: [{ Key: "Title", Value: title }, { Key: "Path", Value: path }] });
    const offset = Number(url.searchParams.get("startrow"));
    if (offset === 3) return route.fulfill({ status: 403 });
    const rows = offset === 0 ? [row("Other site", site + "-Archive/Index.aspx")] : [row("Issue 1", documentUrl)];
    const relevant = { TotalRows: 2, Table: { Rows: rows } };
    const result = { PrimaryQueryResult: { RelevantResults: relevant } };
    return route.fulfill({ json: tenant ? { d: { query: result } } : result });
  });
  const keywords = { tabId, query: "editor's issue", pageSize: 1 };
  const firstSearch = await call("sharepoint_search", keywords);
  assert.equal(firstSearch.data?.scopeUrl, site, JSON.stringify(firstSearch));
  assert.deepEqual(firstSearch.data.matches, []);
  assert.equal(firstSearch.data.nextOffset, 1);
  const nextSearch = await call("sharepoint_search", { ...keywords, offset: firstSearch.data.nextOffset });
  assert.equal(nextSearch.data.matches[0].url, documentUrl);
  assert.equal(nextSearch.data.nextOffset, null);
  const tenantSearch = await call("sharepoint_search", { ...keywords, scope: "tenant" });
  assert.equal(tenantSearch.data?.matches[0].title, "Other site", JSON.stringify(tenantSearch));
  const forbidden = await call("sharepoint_search", { ...keywords, offset: 3 });
  assert.match(forbidden.error, /HTTP 403/);
  const otherHost = await call("sharepoint_search", { ...keywords, siteUrl: "https://example.sharepoint.com/sites/Editorial" });
  assert.match(otherHost.error, /same host/);

  const args = { tabId, siteUrl: site, listId, presetName: preset.name };
  const first = await call("sharepoint_read_list", args);
  assert.ok(first.data.nextCursor);
  const second = await call("sharepoint_read_list", { ...args, cursor: first.data.nextCursor });
  assert.equal(second.data.csv, output);
  assert.equal(second.data.nextCursor, null);
  const bad = await call("sharepoint_read_list", { ...args, cursor: "https://example.org/list" });
  assert.equal(bad.ok, false);
  console.log("PASS: SharePoint site reuse, scoped indexed search, catalog, portable presets and matching list reads");
}
