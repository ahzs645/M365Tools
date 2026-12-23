// Source-only development server. Serves static Office add-in assets, never workbook data.
import { createServer } from "node:https";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import { ORIGIN, PANE } from "../src/modules/excel/protocol.ts";

const [id, cert, key] = process.argv.slice(2);
if (!/^[a-p]{32}$/.test(id) || !cert || !key) {
  throw new Error("Usage: npm run excel:serve -- <extension-id> <localhost-cert.pem> <localhost-key.pem>");
}
const folder = new URL("../src/modules/excel/addin/", import.meta.url);
const { outputFiles } = await build({
  entryPoints: [fileURLToPath(new URL("taskpane.ts", folder))],
  define: { M365_EXTENSION_ID: JSON.stringify(id) },
  bundle: true, write: false, format: "iife", target: "chrome120"
});
const files = new Map([
  [PANE, ["text/html; charset=utf-8", await readFile(new URL("taskpane.html", folder))]],
  ["/m365-excel/taskpane.js", ["text/javascript; charset=utf-8", outputFiles[0].contents]],
  ["/m365-excel/icon.png", ["image/png", await readFile(new URL("../public/assets/icon48.png", import.meta.url))]]
]);
const origin = new URL(ORIGIN);
const server = createServer({ cert: await readFile(cert), key: await readFile(key) }, (req, res) => {
  const file = files.get(req.url.split("?")[0]);
  if (req.headers.host !== origin.host || req.method !== "GET" || !file) {
    res.writeHead(404).end();
    return;
  }
  res.writeHead(200, {
    "Content-Type": file[0], "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff",
    "Referrer-Policy": "no-referrer",
    "Content-Security-Policy": "frame-ancestors https://*.sharepoint.com https://*.officeapps.live.com https://excel.cloud.microsoft"
  }).end(file[1]);
});
server.listen(Number(origin.port), "127.0.0.1", () => console.log("Serving Excel task pane at " + ORIGIN + PANE));
