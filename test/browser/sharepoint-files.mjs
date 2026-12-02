import { execFileSync } from "node:child_process";
import { createHash, X509Certificate } from "node:crypto";
import { once } from "node:events";
import { createServer } from "node:https";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import assert from "node:assert/strict";

const folderId = "7";
const files = [
  { Name: "cover.jpg", UniqueId: "eeeeeeee-0000-4000-8000-000000000001" },
  { Name: "manuscript.pdf", UniqueId: "eeeeeeee-0000-4000-8000-000000000002" },
  { Name: "interview.wav", UniqueId: "eeeeeeee-0000-4000-8000-000000000003" }
];
const calls = [];
let interruptNextDocument = true;
let slowAudio = true;

// Chrome's download manager has its own network stack. Serve actual file responses
// over loopback HTTPS and trust only the ephemeral fixture certificate.
export async function startFileFixture(profile) {
  const keyPath = join(profile, "fixture.key"), certPath = join(profile, "fixture.crt");
  execFileSync("openssl", ["req", "-x509", "-newkey", "rsa:2048", "-nodes", "-days", "1", "-subj", "/CN=contoso.sharepoint.com",
    "-keyout", keyPath, "-out", certPath], { stdio: "ignore" });
  const cert = await readFile(certPath), key = await readFile(keyPath);
  const fingerprint = createHash("sha256").update(new X509Certificate(cert).publicKey.export({ type: "spki", format: "der" })).digest("base64");
  const server = createServer({ cert, key }, (req, res) => {
    const file = files.find(f => req.url === "/sites/Editorial/_api/web/GetFileById('" + f.UniqueId + "')/$value");
    if (!file || !req.headers.cookie?.includes("fixture_session=editorial")) { res.writeHead(403).end(); return; }
    calls.push(file.Name);
    if (file === files[1] && interruptNextDocument) {
      interruptNextDocument = false; res.writeHead(403).end(); return;
    }
    res.writeHead(200, { "content-type": "application/octet-stream", "content-disposition": "attachment; filename=" + file.Name });
    if (file === files[2] && slowAudio) {
      slowAudio = false;
      res.write("Partial fixture");
      return;
    }
    res.end("Fixture file " + file.Name);
  });
  server.listen(0, "127.0.0.1"); await once(server, "listening");
  return { server, args: ["--ignore-certificate-errors-spki-list=" + fingerprint,
    "--host-resolver-rules=MAP contoso.sharepoint.com 127.0.0.1:" + server.address().port + ", MAP * ~NOTFOUND"] };
}

export async function checkArticleFiles(browser, panel, site, listId, args, call) {
  const base = site + "/_api/web/lists(guid'" + listId + "')";
  await browser.addCookies([{ name: "fixture_session", value: "editorial", url: site, secure: true, sameSite: "None" }]);
  await browser.route(site + "/_api/web/**", route => {
    const url = new URL(route.request().url()), path = url.origin + url.pathname;
    const next = new URL(url); next.searchParams.set("$skiptoken", "more");
    const hasNext = url.searchParams.has("$skiptoken");
    let data;
    if (path === base + "/items") {
      assert.equal(url.searchParams.get("$filter"), "FSObjType eq 1");
      data = hasNext ? { value: [
        { Id: 7, FileLeafRef: "Winter issue", Title: "Winter", Internal_x0020_Status: "Accepted" },
        { Id: 8, FileLeafRef: "Empty folder", Title: "Empty", Internal_x0020_Status: "Accepted" }
      ] } : { value: [{ Id: 4, FileLeafRef: "Draft", Internal_x0020_Status: "Draft" }], "odata.nextLink": next.href };
    } else if (path === base + "/items(7)/Folder/Files") {
      data = hasNext ? { value: files.slice(1) } : { value: files.slice(0,1), "odata.nextLink": next.href };
    } else if (path === base + "/items(8)/Folder/Files") data = { value: [] };
    else throw new Error("Unexpected library request " + path);
    return route.fulfill({ json: data });
  });
  await panel.locator("#sp-folders summary").click();
  await panel.locator("#sp-folder-preview").click();
  await panel.getByText("2 matching folders · 1 photo, 1 document, 1 other file").waitFor();
  await panel.getByText("Winter issue · 1 photo, 1 document, 1 other file").waitFor();
  await panel.getByText("Empty folder · 0 photos, 0 documents, 0 other files").waitFor();
  assert.deepEqual(calls, []);
  const save = panel.locator("#sp-folder-download"), mode = panel.locator("#sp-mode"), status = panel.locator("#sp-status");
  const waitStatus = async pattern => {
    await panel.waitForFunction(pattern => new RegExp(pattern).test(document.querySelector("#sp-status").textContent), pattern, { timeout: 10000 })
      .catch(async e => { throw new Error((await status.textContent()) + " / " + e.message); });
  };
  const previousIds = await panel.evaluate(async () => (await chrome.downloads.search({})).map(item => item.id));
  await save.click();
  await waitStatus("1 of 1 complete in Downloads");
  assert.deepEqual(calls, []);
  const metadata = await panel.evaluate(async ids => (await chrome.downloads.search({ state: "complete" })).find(item => !ids.includes(item.id)), previousIds);
  assert.ok(metadata?.url.startsWith("blob:"));
  const metadataText = await readFile(metadata.filename, "utf8");
  assert.match(metadataText, /"Winter"/);
  assert.match(metadataText, /"Empty"/);
  assert.doesNotMatch(metadataText, /Draft/);
  await mode.selectOption("photos"); await save.click();
  await waitStatus("1 of 1 complete in Downloads");
  assert.deepEqual(calls, ["cover.jpg"]);
  await mode.selectOption("documents"); await save.click();
  await waitStatus("Download interrupted");
  await save.click(); await waitStatus("1 of 1 complete in Downloads");
  await mode.selectOption("everything"); await save.click();
  const deadline = Date.now() + 10000;
  while (!calls.includes("interview.wav")) {
    if (Date.now() > deadline) throw new Error("The audio download did not start");
    await new Promise(resolve => setTimeout(resolve, 25));
  }
  await panel.locator("#sp-cancel").click(); await waitStatus("3 of 4 complete[.]");
  await save.click(); await waitStatus("4 of 4 complete in Downloads");
  assert.deepEqual(calls, ["cover.jpg", "manuscript.pdf", "manuscript.pdf", "interview.wav", "interview.wav"]);
  const completed = await panel.evaluate(() => chrome.downloads.search({ state: "complete" }));
  for (const file of files) {
    const entry = completed.find(item => item.url.includes(file.UniqueId));
    assert.ok(entry, file.Name);
    assert.equal(await readFile(entry.filename, "utf8"), "Fixture file " + file.Name);
  }
  await panel.locator("#sp-save").click(); await panel.getByText("Saved Accepted articles.").waitFor();
  assert.equal((await call("sharepoint_list_presets", {})).data.presets[0].downloadMode, "everything");
  await panel.locator("#sp-value").fill("Published");
  assert.equal(await save.isDisabled(), true);
  const first = await call("sharepoint_preview_folders", args);
  assert.deepEqual(first.data.values, []);
  const second = await call("sharepoint_preview_folders", { ...args, cursor: first.data.nextCursor });
  assert.equal(second.data.values[0].name, "Winter issue");
  const { presetName, ...target } = args;
  const inventory = await call("sharepoint_list_folder_files", { ...target, folderId });
  assert.equal(inventory.data.values[0].kind, "photo");
  console.log("PASS: paginated article preview, empty folders, signed-in file downloads, four modes, retry, preset persistence and MCP inventory");
}
