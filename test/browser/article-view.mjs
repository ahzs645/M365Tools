import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";

export async function checkArticleView(browser, panel, target) {
  const site = "https://contoso.sharepoint.com/sites/Editorial";
  const id = "00000000-1111-4222-8333-444444444444";
  const preset = JSON.parse(await readFile(new URL("../../src/modules/sharepoint/static/presets/ote-articles.json", import.meta.url)));
  const pay = preset.view.paymentReport;
  const fileDefaults = ["Title", "Caption", "_Author", "Keywords", "ImageWidth", "ImageHeight", "Created", "Modified"];
  const fields = [...new Set([...preset.fields, ...fileDefaults, "Issue", "Editor", "EditorialDesk", "Edit", "_ColorTag",
    "HTMLPreview", ...Object.values(pay).filter(v => v !== "Accepted")])];
  const articleDefaults = fields.filter(f => !["Edit", "_ColorTag", "HTMLPreview"].includes(f));
  await browser.route("https://contoso.sharepoint.com/_api/v2.0/**", route => {
    const columns = new URL(route.request().url()).pathname.endsWith("/columns");
    return route.fulfill({ json: { value: columns ? [...fields.map(name => ({ name, displayName: name })), { name: "HiddenField", hidden: true }] : [{
      id, displayName: "Articles", webUrl: site + "/Lists/Articles", list: { template: "documentLibrary" }
    }] } });
  });
  const articles = [
    { Id: 1, Title: "Draft", FileLeafRef: "Draft", Created: "2026-11-03", Internal_x0020_Status: "Draft" },
    { Id: 7, Title: "Winter", Issue: 4, OData__Author: "Photo desk", FieldValuesAsText: { Editor: "Sam" }, FileLeafRef: "Winter", Created: "2026-11-11", Internal_x0020_Status: "Accepted", [pay.amount]: "12.55", [pay.firstName]: "Sam" },
    { Id: 8, Title: "Autumn", FileLeafRef: "Autumn", Created: "2026-10-10", Internal_x0020_Status: "Accepted", [pay.unpaidField]: "Paid" }
  ];
  await browser.route(site + "/_api/web/**", route => {
    const u = new URL(route.request().url());
    const next = new URL(u); next.searchParams.set("$skiptoken", "more");
    next.pathname = next.pathname.replaceAll("'", "%27");
    if (u.searchParams.get("$select")?.split(",").includes("Editor")) return route.fulfill({ status: 400 });
    if (u.pathname.endsWith("/items")) return route.fulfill({ json: u.searchParams.has("$skiptoken") ?
      { value: articles.slice(1) } : { value: articles.slice(0,1), "odata.nextLink": next.href } });
    assert.ok(u.pathname.endsWith("/items(7)/Folder/Files"), u.pathname);
    assert.match(u.searchParams.get("$select"), /ListItemAllFields\/Caption/);
    return route.fulfill({ json: { value: [
      { Name: "cover.jpg", UniqueId: "eeeeeeee-0000-4000-8000-000000000001", Length: "24", ServerRelativeUrl: "/sites/Editorial/Winter/cover.jpg", ListItemAllFields: { Caption: "Snow" } },
      { Name: "manuscript.pdf", UniqueId: "eeeeeeee-0000-4000-8000-000000000002", ListItemAllFields: {} }
    ] } });
  });
  await panel.setViewportSize({ width: 368, height: 740 });
  await target.bringToFront(); await panel.bringToFront();
  await panel.locator("#this-page").getByRole("button", { name: "Browse lists & libraries" }).click();
  await panel.waitForFunction(() => document.querySelector("#sp-count").textContent === "3");
  const stats = panel.locator("#sp-stats");
  assert.equal(await stats.evaluate(el => getComputedStyle(el).gridTemplateColumns.split(" ").length), 2);
  assert.ok(await panel.evaluate(() => document.documentElement.scrollWidth <= innerWidth), "Narrow panel must fit the viewport");
  assert.deepEqual(await panel.locator("#sp-stats dd").allTextContents(), ["3","1","2","2"]);
  await panel.locator("#sp-article-status").selectOption("Accepted");
  assert.equal(await panel.locator("#sp-count").textContent(), "2");
  await panel.locator("#sp-start").fill("2026-11-01");
  assert.equal(await panel.locator("#sp-count").textContent(), "1");
  await panel.locator("#sp-dash-fields summary").click();
  const selected = group => panel.locator(group + " input:checked").evaluateAll(boxes => boxes.map(b => b.value).sort());
  for (const [group, action, defaults] of [["#sp-fields", "article", articleDefaults], ["#sp-file-fields", "file", fileDefaults]]) {
    assert.deepEqual(await selected(group), [...defaults].sort());
    await panel.locator("#sp-all-" + action + "-fields").click();
    assert.deepEqual(await selected(group), [...fields].sort());
    await panel.locator("#sp-default-" + action + "-fields").click();
    assert.deepEqual(await selected(group), [...defaults].sort());
  }
  await panel.locator("#sp-dash-fields summary").click();
  const button = action => panel.locator('[data-article-export="' + action + '"]');
  async function contents(action) {
    const pending = panel.waitForEvent("download"); await button(action).click();
    return readFile(await (await pending).path(), "utf8");
  }
  const exported = JSON.parse(await contents("json"));
  assert.deepEqual(exported.map(a => a.Title), ["Winter"]);
  assert.equal(exported[0].Issue, 4);
  assert.equal(exported[0]._Author, "Photo desk");
  assert.equal(exported[0].Editor, "Sam");
  assert.ok(!("Edit" in exported[0]));
  assert.match(await contents("csv"), /"Winter"/);
  const [full] = JSON.parse(await contents("full"));
  assert.equal(full._files.length, 2); assert.equal(full._images[0].metadata.Caption, "Snow");
  assert.equal(full._images[0].size, 24); assert.equal(full._documents[0].name, "manuscript.pdf");
  for (const action of ["photos", "documents", "bundle"]) {
    await button(action).click();
    await panel.waitForFunction(() => !document.querySelector("#sp-extract-controls").disabled);
    assert.match(await panel.locator("#sp-status").textContent(), /complete in Downloads/);
  }
  // Report covers the whole library even when the active filters match only a draft.
  await panel.locator("#sp-article-status").selectOption("Draft");
  const report = JSON.parse(await contents("report"));
  assert.deepEqual(report.summary, { totalArticles: 3, unpaidAccepted: 1, totalOwed: 12.55 });
  assert.equal(report.unpaidArticles[0].author, "Sam");
  await panel.locator("#sp-view-browse").click();
  assert.equal(await panel.locator("#sp-value").inputValue(), "Draft");
  const pending = panel.waitForEvent("download"); await panel.locator("#sp-share").click();
  const shared = JSON.parse(await readFile(await (await pending).path(), "utf8"));
  assert.deepEqual(shared.view, preset.view);
  assert.deepEqual(shared.fields.toSorted(), articleDefaults.toSorted());
  assert.deepEqual(shared.fileFields.toSorted(), fileDefaults.toSorted());
  assert.ok(!("fieldDefaults" in shared));
  await panel.locator("#sp-import").setInputFiles({ name: "ote-articles.json", mimeType: "application/json",
    buffer: Buffer.from(JSON.stringify(preset)) });
  await panel.getByText("Preset loaded. Choose Save preset locally to use it again.").waitFor();
  assert.deepEqual(await selected("#sp-fields"), articleDefaults.toSorted());
  await panel.locator("#sp-view-browse").click();
  await panel.locator("#sp-edit").click();
  const editor = panel.locator("#sp-builder");
  await editor.getByLabel("Preset name").fill("Editorial files");
  await editor.getByLabel("Dashboard title").fill("Editorial downloads");
  assert.equal(await editor.getByLabel("Amount owed").inputValue(), pay.amount);
  for (const option of ["Metadata JSON", "CSV", "JSON with file lists", "Photos", "JSON, photos and documents", "Payment report"]) {
    await editor.getByRole("checkbox", { name: option, exact: true }).uncheck();
  }
  await editor.getByRole("button", { name: "Save and open preset" }).click();
  await panel.waitForFunction(() => document.querySelector("#sp-status").textContent === "Saved Editorial files.");
  assert.deepEqual(await panel.locator("[data-article-export]:visible").evaluateAll(bs => bs.map(b => b.dataset.articleExport)), ["documents"]);
  assert.deepEqual(await stats.locator("dd").allTextContents(), ["3","1","2","2"]);
  await panel.locator("#sp-view-browse").click();
  await panel.locator("#sp-name").fill("OTE Articles");
  await panel.locator('#sp-fields input[value="Issue"]').uncheck();
  await panel.locator("#sp-save").click();
  await panel.getByText("Saved OTE Articles.", { exact: true }).waitFor();
  await panel.locator("#sp-saved").selectOption({ label: "OTE Articles (original defaults)" });
  await panel.waitForFunction(() => document.querySelector('#sp-fields input[value="Issue"]').checked);
  await panel.locator("#sp-view-browse").click();
  await panel.locator("#sp-saved").selectOption({ label: "OTE Articles" });
  await panel.waitForFunction(() => !document.querySelector('#sp-fields input[value="Issue"]').checked);
  await panel.locator("#detail-back").click();
  console.log("PASS: matching-library dashboard, card rules, date/status filters, all seven article exports and portable view settings");
}
