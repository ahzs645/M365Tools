import type { BackgroundContext, BackgroundModule } from "../../background/types.ts";
import { eligible, imageResult, LIFETIME, PORT, SESSION_MS } from "./protocol.ts";
import { validAction, type DesktopAction } from "./controls.ts";
import { sendInput, viewport, type Viewport } from "./input.ts";

interface Review {
  port?: chrome.runtime.Port;
  tabId: number;
  windowId: number;
  url?: string;
  expires: number;
  phase: "checking" | "ready" | "review" | "shared" | "session";
  images: number;
  inputs: number;
  interactive?: boolean;
  attached?: boolean;
  attaching?: boolean;
  view?: Viewport & { at: number; tabWidth?: number; tabHeight?: number };
  pending?: {
    id: number;
    action?: DesktopAction;
    running?: boolean;
    resolve(data: string): void;
    reject(error: Error): void;
    timeout: ReturnType<typeof setTimeout>;
  };
  image?: string;
}

let review: Review | undefined;
let nextRequest = 0;
let timer: ReturnType<typeof setTimeout>;
let context: BackgroundContext;

function enabled() {
  const settings = context.settings();
  return settings.modules.windows && settings.mcp.windows.enabled && context.bridgeRunning();
}

function detach(item: Review) {
  if (!item.attached) return;
  item.attached = false;
  void chrome.debugger.detach({ tabId: item.tabId }).catch(() => undefined);
}

// An interruption invalidates the coordinates and any pending command, never the
// original deadline. A partially dispatched sequence must never be replayed.
function interrupt(item: Review) {
  item.view = undefined;
  const pending = item.pending;
  if (!pending) return;
  item.pending = undefined;
  clearTimeout(pending.timeout);
  pending.reject(new Error(pending.action
    ? "Input interrupted. It may have partially completed. Check a fresh image before retrying."
    : "Image request interrupted. Return to the original Windows App tab and check the side panel."));
}

function revoke() {
  const old = review;
  review = undefined;
  clearTimeout(timer);
  if (!old) return;
  interrupt(old);
  detach(old);
  old.image = undefined;
  old.port?.disconnect();
}

function pause(reason: string, release = false) {
  const item = review;
  if (!item || item.phase !== "session" || Date.now() >= item.expires) return revoke();
  if (release || item.pending?.running) detach(item);
  interrupt(item);
  try {
    item.port?.postMessage({ paused: reason });
  } catch {
    item.port = undefined;
    detach(item);
  }
}

async function attach(item: Review, port: chrome.runtime.Port) {
  if (item.attached || item.attaching) throw new Error();
  item.attaching = true;
  const pending = item.pending;
  try {
    await chrome.debugger.attach({ tabId: item.tabId }, "1.3");
    item.attached = true;
    await check(item);
    if (item.port !== port || item.pending !== pending || !item.attached) throw new Error();
  } catch {
    detach(item);
    throw new Error("Debugger unavailable.");
  } finally {
    item.attaching = false;
  }
}

async function check(item: Review) {
  const [win, tab] = await Promise.all([
    chrome.windows.getLastFocused(),
    chrome.tabs.get(item.tabId)
  ]);
  if (review !== item || !enabled() || Date.now() >= item.expires ||
      (item.phase !== "shared" && !win.focused) || win.id !== item.windowId || win.state === "minimized" ||
      !eligible(tab) || !tab.active || tab.windowId !== item.windowId || tab.status !== "complete" ||
      (item.url !== undefined && tab.url !== item.url)) throw new Error("Review ended.");
  item.url = tab.url;
  return tab;
}

function queueRequest(tabId: unknown, action?: DesktopAction) {
  const item = review;
  if (!item || item.phase !== "session" || item.tabId !== tabId || !enabled() || Date.now() >= item.expires) {
    throw new Error("Start a session for this tab in the Windows App side panel first.");
  }
  if (!item.port) throw new Error("Session paused. Reopen Share a visible tab on the original Windows App tab.");
  if (item.pending) throw new Error("A session request is already pending.");
  if (action && (!item.attached || !item.view || Date.now() - item.view.at > 90_000)) {
    throw new Error("Request a fresh interactive session image before sending input.");
  }
  const port = item.port;
  return new Promise<string>((resolve, reject) => {
    const id = ++nextRequest;
    item.pending = { id, action, resolve, reject, timeout: setTimeout(() => {
      if (review === item && item.pending?.id === id) pause("Request timed out.");
    }, 26_000) };
    try {
      port.postMessage({ requestId: id, input: action?.kind, reconnect: item.interactive && !item.attached });
    } catch {
      item.port = undefined;
      pause("Panel disconnected.", true);
    }
  });
}

async function dispatchInput(item: Review) {
  const pending = item.pending;
  const view = item.view;
  if (!pending?.action || pending.running || !item.attached || !view) throw new Error();
  pending.running = true;
  const current = await viewport(item.tabId);
  if (view.width !== current.width || view.height !== current.height) throw new Error();
  await sendInput(item.tabId, pending.action, view, async () => {
    const tab = await check(item);
    if (!item.attached || item.pending !== pending || Date.now() - view.at > 90_000 ||
        tab.width !== view.tabWidth || tab.height !== view.tabHeight) throw new Error();
  });
  if (item.pending !== pending) return;
  clearTimeout(pending.timeout);
  item.pending = undefined;
  item.inputs++;
  pending.resolve("sent");
  item.port?.postMessage("sent");
}

function connect(port: chrome.runtime.Port) {
  if (port.name !== PORT) return;
  const sender = port.sender;
  const panel = chrome.runtime.getURL("sidepanel.html");
  if (!enabled() || sender?.id !== chrome.runtime.id ||
      (sender.url !== panel && sender.url !== panel + "?surface=popup")) {
    port.disconnect();
    return;
  }

  const popup = sender.url === panel + "?surface=popup";
  port.onDisconnect.addListener(() => {
    if (review?.port !== port) return;
    // Chrome closes its toolbar popup when the user switches to Codex.
    if (popup && review.phase === "shared") review.port = undefined;
    else if (review.phase === "session") {
      review.port = undefined;
      pause("Panel closed.", true);
    } else revoke();
  });
  port.onMessage.addListener(async message => {
    const pending = review?.pending;
    try {
      if (message.action === "restore" && !popup) {
        const item = review;
        if (!item || item.phase !== "session" || item.port || item.tabId !== message.tabId ||
            item.windowId !== message.windowId || !enabled() || Date.now() >= item.expires) {
          port.postMessage("none");
          return;
        }
        await check(item);
        if (item.port) return port.disconnect();
        item.port = port;
        port.postMessage({
          restored: true, interactive: item.interactive, images: item.images, inputs: item.inputs,
          expires: Number.isFinite(item.expires) ? item.expires : null
        });
        return;
      }
      if (message.action === "begin" && enabled() && Number.isInteger(message.tabId) && Number.isInteger(message.windowId)) {
        revoke();
        const item: Review = {
          port, phase: "checking", tabId: message.tabId, windowId: message.windowId,
          expires: Date.now() + LIFETIME, images: 0, inputs: 0
        };
        review = item;
        timer = setTimeout(revoke, LIFETIME);
        await check(item);
        item.phase = "ready";
        port.postMessage("ready");
        return;
      }
      const item = review;
      if (!item || item.port !== port) throw new Error();
      if (message.action === "cancel") return revoke();
      if (item.image) throw new Error();
      if (item.phase === "session") {
        if (message.action === "pause") return pause("Panel hidden.", true);
        if (!pending || message.requestId !== pending.id) return;
        if (message.action === "interrupted") return pause("Request interrupted.");
      }
      const tab = await check(item);
      if (item.port !== port || item.pending !== pending) return;
      if (message.action === "startSession" && item.phase === "review" && !popup) {
        if (message.control === true) {
          item.phase = "checking";
          try {
            await attach(item, port);
          } catch {
            port.postMessage("attachFailed");
            throw new Error();
          }
        }
        item.interactive = !!item.attached;
        item.phase = "session";
        const unlimited = message.duration === "unlimited";
        item.expires = unlimited ? Infinity : Date.now() + SESSION_MS;
        clearTimeout(timer);
        if (!unlimited) timer = setTimeout(revoke, SESSION_MS);
        port.postMessage(item.attached ? { interactive: true, unlimited } : unlimited ? "unlimited" : "session");
      } else if (message.action === "reattach" && item.phase === "session" && item.interactive && pending && !pending.action) {
        // Restore before the panel's countdown: Chrome's debugger notice can resize the viewport.
        await attach(item, port);
        port.postMessage({ requestId: pending.id });
      } else if (message.action === "inputReady" && item.phase === "session") {
        await dispatchInput(item);
      } else if (message.action === "frame" && item.phase === "session" && item.pending && !item.pending.action) {
        if (item.interactive) {
          if (!item.attached) throw new Error();
          const size = await viewport(item.tabId);
          await check(item);
          if (item.pending !== pending || item.port !== port) return;
          if (tab.width !== message.width || tab.height !== message.height) throw new Error();
          item.view = { ...size, at: Date.now(), tabWidth: tab.width, tabHeight: tab.height };
        }
        const data = imageResult(message.data).content[0].data;
        clearTimeout(item.pending.timeout);
        item.images++;
        item.pending.resolve(data);
        item.pending = undefined;
        port.postMessage("delivered");
      } else if (message.action === "previewed" && item.phase === "ready") {
        item.phase = "review";
        port.postMessage("review");
      } else if (message.action === "share" && item.phase === "review") {
        item.phase = "shared";
        item.image = imageResult(message.data).content[0].data;
        port.postMessage("shared");
      } else throw new Error();
    } catch {
      if (review?.port !== port) port.disconnect();
      else if (review.phase !== "session") revoke();
      else if (review.pending === pending) pause(message.action === "reattach"
        ? "Debugger unavailable. The next image request will retry."
        : "Request interrupted. Check the tab and window.", true);
    }
  });
}

export const windowsBackground: BackgroundModule = {
  id: "windows",
  contentScripts: [],
  install(ctx) {
    context = ctx;
    chrome.runtime.onConnect.addListener(connect);
    chrome.debugger?.onDetach.addListener((target, reason) => {
      if (review?.attached && target.tabId === review.tabId) {
        review.attached = false;
        // Chrome's explicit Cancel command is a user revocation.
        if (reason === "canceled_by_user") return revoke();
        pause("Debugger disconnected.");
      }
    });
    chrome.tabs.onUpdated.addListener((id, change) => {
      if (id === review?.tabId && (change.url !== undefined || change.status === "loading" || change.discarded)) revoke();
    });
    chrome.tabs.onActivated.addListener(({ windowId, tabId }) => {
      if (review && windowId === review.windowId && tabId !== review.tabId) pause("Tab changed.");
    });
    chrome.windows.onFocusChanged.addListener(id => {
      if (!review || id === review.windowId) return;
      if (id === chrome.windows.WINDOW_ID_NONE && review.phase === "shared") return;
      pause("Window lost focus.");
    });
    const removed = (id: number) => { if (review?.tabId === id) revoke(); };
    chrome.tabs.onRemoved.addListener(removed);
    chrome.tabs.onDetached.addListener(removed);
    chrome.tabs.onReplaced.addListener((_added, removedId) => removed(removedId));
  },
  mcp: {
    revoke,
    onBridgeDisconnect() {
      pause("Bridge disconnected. Check Settings if it does not reconnect.", true);
    },
    needsReconnect: () => review?.phase === "session" && Date.now() < review.expires,
    isWrite: tool => tool === "windows_send_input",
    sessionWritesAllowed: ({ tabId }) => !!review?.interactive && review.phase === "session" && review.tabId === tabId,
    handlers: {
      async windows_list_tabs() {
        const tabs = await chrome.tabs.query({ url: "https://windows.cloud.microsoft/*" });
        return { tabs: tabs.filter(eligible).map(({ id, windowId, active }) => ({ tabId: id, windowId, active })) };
      },
      async windows_request_session_frame({ tabId }) {
        return queueRequest(tabId);
      },
      async windows_send_input({ tabId, action }, { writesAllowed }) {
        if (!writesAllowed || !validAction(action)) throw new Error("Invalid or unauthorized Windows App input.");
        await queueRequest(tabId, action);
        return { sent: true, verified: false };
      },
      async windows_take_shared_frame({ tabId }) {
        const item = review;
        const unavailable = new Error("No approved image available for this tab. Use Preview and Share once in M365 Tools.");
        if (!item?.image || item.tabId !== tabId) throw unavailable;
        try {
          await check(item);
          // Another reader may have consumed it while the Chrome checks were pending.
          if (review !== item || !item.image) throw unavailable;
          return item.image;
        } catch {
          throw unavailable;
        } finally {
          if (review === item) revoke();
        }
      }
    }
  }
};
