import type { BackgroundContext, BackgroundModule, McpToolHandler } from "../../background/types.ts";
import { isFromExtensionPage } from "../../shared/chrome.ts";
import { errors, fits, ORIGIN, PANE, PORT, READS, workbookName, type Read } from "./protocol.ts";

export function trustedPane(sender?: chrome.runtime.MessageSender) {
  if (!sender?.url || sender.id || sender.origin !== ORIGIN || !sender.tab?.url ||
      sender.tab.incognito || sender.tab.pendingUrl || !sender.frameId) return false;
  try {
    // Office appends host parameters to the task pane URL.
    const pane = new URL(sender.url);
    const top = new URL(sender.tab.url);
    return pane.origin === ORIGIN && pane.pathname === PANE && !pane.username && !pane.password &&
      top.protocol === "https:" && !top.port && !top.username && !top.password &&
      (top.hostname.endsWith(".sharepoint.com") || top.hostname.endsWith(".officeapps.live.com") ||
       top.hostname === "excel.cloud.microsoft");
  } catch { return false; }
}

interface Connection {
  workbook?: string;
  pending?: { id: string; resolve(data: unknown): void; reject(error: Error): void };
  close(): void;
}

const sessions = new Map<chrome.runtime.Port, Connection>();
let context: BackgroundContext;
function enabled() {
  const settings = context.settings();
  return settings.modules.excel && settings.mcp.excel.enabled && context.bridgeRunning();
}

function connect(port: chrome.runtime.Port) {
  if (port.name !== PORT || !trustedPane(port.sender) || !enabled() || sessions.size >= 16) {
    port.disconnect();
    return;
  }
  const timeout = setTimeout(() => session.close(), 5000);
  function clear() {
    clearTimeout(timeout);
    sessions.delete(port);
    session.pending?.reject(new Error("Excel sharing stopped."));
    session.pending = undefined;
  }
  const session: Connection = { close() { clear(); port.disconnect(); } };
  sessions.set(port, session);
  port.onDisconnect.addListener(clear);
  port.onMessage.addListener(message => {
    if (!sessions.has(port) || !enabled()) return session.close();
    if (!session.workbook) {
      if (message?.type !== "share" || !workbookName(message.workbook)) return session.close();
      clearTimeout(timeout);
      session.workbook = message.workbook;
      port.postMessage({ type: "ready" });
      return;
    }
    const pending = session.pending;
    if (!pending || message?.type !== "result" || message.id !== pending.id) return;
    session.pending = undefined;
    if (message.error === "changed") session.close();
    if (message.error || !fits(message.data)) {
      const key = Object.hasOwn(errors, message.error) ? message.error as keyof typeof errors : "unavailable";
      pending.reject(new Error(errors[key]));
    } else {
      pending.resolve(message.data);
    }
  });
}

function list() {
  return { workbooks: Array.from(sessions.values()).flatMap(s => s.workbook ? [s.workbook] : []) };
}

async function request(tool: Read, input: Record<string, unknown>) {
  if (!enabled() || !workbookName(input.workbook)) throw new Error("Excel sharing is unavailable.");
  const matches = Array.from(sessions).filter(([, s]) => s.workbook === input.workbook);
  if (!matches.length) throw new Error("Open the workbook in Excel for the web and share it in the M365 Tools add-in.");
  if (matches.length > 1) throw new Error("Multiple workbooks share this name. Stop sharing the others first.");
  const [port, session] = matches[0];
  if (session.pending) throw new Error("An Excel read is already in progress. Try again shortly.");
  const id = crypto.randomUUID();
  const timeout = setTimeout(() => session.close(), 20000);
  try {
    return await new Promise((resolve, reject) => {
      session.pending = { id, resolve, reject };
      try { port.postMessage({ type: "read", id, tool, input }); }
      catch { session.close(); }
    });
  } finally {
    clearTimeout(timeout);
  }
}

function revoke() {
  for (const session of sessions.values()) session.close();
}

const handlers: Record<string, McpToolHandler> = { excel_list_workbooks: async () => list() };
for (const tool of READS) handlers[tool] = input => request(tool, input);

export const excelBackground: BackgroundModule = {
  id: "excel",
  contentScripts: [],
  install(ctx) {
    context = ctx;
    chrome.runtime.onConnectExternal.addListener(connect);
  },
  onMessage(message, sender) {
    if (!isFromExtensionPage(sender, "sidepanel.html")) throw new Error("Open the M365 Tools panel.");
    if (message.action === "stopSharing") revoke();
    else if (message.action !== "list") throw new Error("Unknown Excel action.");
    return { ok: true, data: list() };
  },
  mcp: { handlers, isWrite: () => false, revoke }
};
