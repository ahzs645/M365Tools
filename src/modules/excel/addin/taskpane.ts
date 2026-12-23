import { PORT } from "../protocol.ts";
import { currentName, read, type Context } from "./reader.ts";

// Provided by the local server at bundle time and Microsoft's hosted Office.js.
declare const M365_EXTENSION_ID: string;
declare const Office: {
  onReady(): Promise<{ host: string; platform: string }>;
  HostType: { Excel: string };
  PlatformType: { OfficeOnline: string };
};
declare const Excel: { run<T>(callback: (context: Context) => Promise<T>): Promise<T> };

const book = document.querySelector<HTMLElement>("#book")!;
const status = document.querySelector<HTMLElement>("#status")!;
const share = document.querySelector<HTMLButtonElement>("#share")!;
const stop = document.querySelector<HTMLButtonElement>("#stop")!;
let connection: chrome.runtime.Port | undefined;

function end(message: string) {
  const port = connection;
  connection = undefined;
  port?.disconnect();
  stop.hidden = true;
  share.hidden = false;
  share.disabled = false;
  status.textContent = message;
}

function connect(approved: string) {
  const port = chrome.runtime.connect(M365_EXTENSION_ID, { name: PORT });
  connection = port;
  share.hidden = true;
  stop.hidden = false;
  let ready = false;
  port.onDisconnect.addListener(() => {
    void chrome.runtime.lastError;
    if (connection === port) end(ready ? "Sharing stopped." : "Check the extension ID, Excel switches and bridge, then try again.");
  });
  port.onMessage.addListener(async message => {
    if (port !== connection) return;
    if (message?.type === "ready") {
      ready = true;
      status.textContent = "Sharing with the local MCP bridge. Leave this pane open.";
    } else if (ready && message?.type === "read") {
      const result = await Excel.run(ctx => read(ctx, approved, message.tool, message.input))
        .catch(() => ({ error: "unavailable" }));
      if (port !== connection) return;
      port.postMessage({ type: "result", id: message.id, ...result });
      if ("error" in result && result.error === "changed") {
        end("Workbook changed. Reopen this pane.");
        share.disabled = true;
      }
    }
  });
  port.postMessage({ type: "share", workbook: approved });
}

async function initialize() {
  const { host, platform } = await Office.onReady();
  if (host !== Office.HostType.Excel || platform !== Office.PlatformType.OfficeOnline || !globalThis.chrome?.runtime?.connect) {
    status.textContent = "Open this add-in in Excel for the web in Chrome with M365 Tools installed.";
    return;
  }
  const name = await Excel.run(currentName);
  book.textContent = name;
  status.textContent = "Private. Start the bridge and enable Excel in M365 Tools before sharing.";
  share.disabled = false;
  share.onclick = async () => {
    share.disabled = true;
    status.textContent = "Connecting…";
    try {
      if (await Excel.run(currentName) !== name) {
        status.textContent = "Workbook changed. Reopen this pane.";
        return;
      }
      connect(name);
    } catch { end("Could not connect. Check the workbook and M365 Tools."); }
  };
  stop.onclick = () => end("Sharing stopped.");
  window.addEventListener("pagehide", () => end("Sharing stopped."));
}

void initialize().catch(() => { status.textContent = "Excel is unavailable. Check Office.js and your add-in policy."; });
