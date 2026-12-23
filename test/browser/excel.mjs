// Offline fixture. Only a throwaway profile and an Excel-only test extension.
// All pages, including Microsoft's Office.js URL, are fulfilled locally.
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { build } from "esbuild";
import { chromium } from "playwright";
import { ORIGIN, PANE } from "../../src/modules/excel/protocol.ts";

const folder = await mkdtemp(join(tmpdir(), "m365-excel-"));
const manifest = JSON.parse(await readFile("src/manifest.base.json", "utf8"));
const html = await readFile("src/modules/excel/addin/taskpane.html", "utf8");
const office = `
  window.Office = {
    HostType: { Excel: "Excel" }, PlatformType: { OfficeOnline: "OfficeOnline" },
    onReady: async () => ({ host: "Excel", platform: "OfficeOnline" })
  };
  const sheet = { name: "Forms&Documents", visibility: "Visible", load() {},
    getRangeByIndexes(row, col, rows, cols) {
      if ([row, col, rows, cols].join() !== "2,0,1,2") throw Error();
      return { load() {}, values: [["Letter template", 42]] };
    }
  };
  const workbook = { name: "Test.xlsx", load() {}, worksheets: { load() {}, items: [sheet] } };
  window.Excel = { run: fn => fn({ workbook, sync: async () => {} }) };
`;
let browser;
try {
  await writeFile(join(folder, "manifest.json"), JSON.stringify({
    name: "Excel fixture", version: "1.0", manifest_version: 3, permissions: ["tabs"],
    externally_connectable: manifest.externally_connectable, background: { service_worker: "background.js" }
  }));
  await build({
    stdin: { resolveDir: process.cwd(), contents: `
      import { excelBackground } from "./src/modules/excel/background.ts";
      excelBackground.install({
        settings: () => ({ modules: { excel: true }, mcp: { excel: { enabled: true } } }),
        bridgeRunning: () => true
      });
      chrome.runtime.onMessage.addListener((msg, sender, reply) => {
        reply(excelBackground.onMessage(msg, sender));
      });
      self.mcp = excelBackground.mcp;` },
    bundle: true, outfile: join(folder, "background.js")
  });
  await writeFile(join(folder, "sidepanel.html"),
    '<meta charset="utf-8">' + (await readFile("src/modules/excel/panel/panels.html", "utf8")).replace(" hidden>", ">") +
    '<script src="panel.js"></script>');
  await build({
    stdin: { resolveDir: process.cwd(), contents: `
      import { excelPanel } from "./src/modules/excel/panel/index.ts";
      excelPanel.mount({ sendToBackground: msg => chrome.runtime.sendMessage(msg) });
      excelPanel.tools[0].onOpen();` },
    bundle: true, outfile: join(folder, "panel.js")
  });
  browser = await chromium.launchPersistentContext("", {
    channel: "chrome", headless: true, ignoreDefaultArgs: ["--disable-extensions"],
    args: ["--disable-background-networking", "--host-resolver-rules=MAP * ~NOTFOUND", "--enable-unsafe-extension-debugging"]
  });
  const cdp = await browser.browser().newBrowserCDPSession();
  const { id } = await cdp.send("Extensions.loadUnpacked", { path: folder });
  const worker = browser.serviceWorkers().find(w => w.url().startsWith("chrome-extension://" + id))
    ?? await browser.waitForEvent("serviceworker", { predicate: w => w.url().startsWith("chrome-extension://" + id), timeout: 5000 });
  const script = await build({
    entryPoints: ["src/modules/excel/addin/taskpane.ts"], bundle: true, write: false,
    define: { M365_EXTENSION_ID: JSON.stringify(id) }
  });
  const top = "https://fixture.sharepoint.com/";
  await browser.route("**/*", route => {
    const url = route.request().url();
    if (url === "chrome-extension://" + id + "/panel.js") return route.continue();
    if (url === top) return route.fulfill({ contentType: "text/html", body: '<iframe src="' + ORIGIN + PANE + '?_host_Info=fixture"></iframe>' });
    if (url === ORIGIN + PANE + "?_host_Info=fixture") return route.fulfill({ contentType: "text/html", body: html });
    if (url === ORIGIN + "/m365-excel/taskpane.js") return route.fulfill({ contentType: "text/javascript", body: script.outputFiles[0].text });
    if (url === "https://appsforoffice.microsoft.com/lib/1/hosted/office.js") return route.fulfill({ contentType: "text/javascript", body: office });
    return route.abort();
  });
  const page = await browser.newPage();
  page.setDefaultTimeout(5000);
  await page.goto(top);
  const pane = page.frameLocator("iframe");
  const list = () => worker.evaluate(() => self.mcp.handlers.excel_list_workbooks({}));
  const waitForStop = async () => {
    await worker.evaluate(async () => {
      for (let i = 0; i < 50 && (await self.mcp.handlers.excel_list_workbooks({})).workbooks.length; i++) {
        await new Promise(resolve => setTimeout(resolve, 20));
      }
    });
    assert.deepEqual(await list(), { workbooks: [] });
  };
  const share = async () => {
    await pane.locator("#share").click();
    await pane.getByText("Sharing with the local MCP bridge.", { exact: false }).waitFor();
    assert.deepEqual(await list(), { workbooks: ["Test.xlsx"] });
  };
  await pane.getByText("Test.xlsx").waitFor();
  assert.deepEqual(await list(), { workbooks: [] });
  await share();
  const source = { workbook: "Test.xlsx", sheet: "Forms&Documents", range: "A3:B3" };
  const result = await worker.evaluate(input => self.mcp.handlers.excel_read_range(input), source);
  assert.deepEqual(result, { ...source, values: [["Letter template", 42]] });
  await pane.locator("#stop").click();
  await waitForStop();
  await share();
  const panel = await browser.newPage();
  panel.setDefaultTimeout(5000);
  await panel.goto("chrome-extension://" + id + "/sidepanel.html");
  await panel.getByText("Test.xlsx").waitFor();
  await panel.locator("#excel-stop").click();
  await panel.getByText("No workbooks shared.").waitFor();
  await pane.getByText("Sharing stopped.").waitFor();
  assert.deepEqual(await list(), { workbooks: [] });
  await share();
  await page.close();
  await waitForStop();
  console.log("Passed offline Excel pane, Chrome external port, range read, stop, revoke and tab close.");
} finally {
  await browser?.close();
  await rm(folder, { recursive: true, force: true });
}
