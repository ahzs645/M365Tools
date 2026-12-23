/**
 * M365 Tools service worker.
 *
 * Owns the one runtime message listener and routes `{ module, action }`
 * envelopes to the enabled module (see ./types.ts). Registers each enabled
 * module's content scripts dynamically, so a module that is off never runs on
 * a page. Also manages the side panel / popup surface and the MCP bridge.
 */
import { formatError } from "../core/errors.ts";
import {
  SETTINGS_STORAGE_KEY,
  defaultSettings,
  disabledModuleMessage,
  loadSettings,
  saveSettings,
  type M365Settings
} from "../core/featureFlags.ts";
import {
  SURFACE_STORAGE_KEY,
  isModuleMessage,
  isShellMessage,
  type SettingsChangedBroadcast,
  type ShellMessage,
  type Surface
} from "../core/messages.ts";
import { MODULE_IDS, type ModuleId } from "../core/modules.ts";
import { chromeStore } from "../shared/chrome.ts";
import { connectedPages, focusConnectedPage } from "./servicePages.ts";
import { createMcpBridge } from "./mcpBridge.ts";
import { BACKGROUND_MODULES } from "./modules.ts";
import { NOT_HANDLED, type BackgroundContext } from "./types.ts";

const SIDE_PANEL_PATH = "sidepanel.html";
const POPUP_PATH = "sidepanel.html?surface=popup";
const store = chromeStore(chrome.storage.local);

let settings: M365Settings = defaultSettings();
const settingsListeners: Array<(next: M365Settings, previous: M365Settings) => void> = [];

const context: BackgroundContext = {
  settings: () => settings,
  bridgeRunning: () => mcpBridge.state().mode === "on",
  isEnabled: (id) => settings.modules[id],
  onSettingsChanged: (listener) => {
    settingsListeners.push(listener);
  }
};

const ready = (async () => {
  settings = await loadSettings(store);
})();

const mcpBridge = createMcpBridge(context, BACKGROUND_MODULES);

for (const module of Object.values(BACKGROUND_MODULES)) {
  try {
    module.install?.(context);
  } catch (error) {
    console.error(`[M365 Tools] ${module.id} failed to install`, error);
  }
}

// ---------------------------------------------------------------------------
// Messages
// ---------------------------------------------------------------------------

chrome.runtime.onMessage.addListener((message: unknown, sender, sendResponse) => {
  if (isShellMessage(message)) {
    // Extension pages only (side panel, popup, module pages — also when opened in a tab).
    // Content scripts report the web page's URL, so they never match.
    if (sender.id !== chrome.runtime.id || !sender.url?.startsWith(chrome.runtime.getURL(""))) return false;
    void handleShell(message as ShellMessage).then(sendResponse, (error: unknown) =>
      sendResponse({ ok: false, error: formatError(error) })
    );
    return true;
  }
  if (!isModuleMessage(message)) return false;
  const module = BACKGROUND_MODULES[message.module];
  if (!module?.onMessage) return false;

  void (async () => {
    await ready;
    if (!settings.modules[message.module]) {
      return { ok: false, error: disabledModuleMessage(message.module), disabled: true };
    }
    return module.onMessage!(message, sender, context);
  })().then(
    (response) => {
      if (response !== NOT_HANDLED) sendResponse(response);
    },
    (error: unknown) => sendResponse({ ok: false, error: formatError(error) })
  );
  // Keep the channel open; a NOT_HANDLED reply simply never answers.
  return true;
});

async function handleShell(message: ShellMessage): Promise<unknown> {
  await ready;
  switch (message.action) {
    case "getSettings":
      return { ok: true, data: settings };
    case "saveSettings": {
      const saved = await saveSettings(store, message.settings);
      await applySettings(saved);
      return { ok: true, data: saved };
    }
    case "setSurface":
      await chrome.storage.local.set({ [SURFACE_STORAGE_KEY]: message.surface });
      await applySurface(message.surface);
      return { ok: true, data: message.surface };
    case "connectedPages":
      return { ok: true, data: await connectedPages() };
    case "focusConnectedPage":
      await focusConnectedPage(message.tabId);
      return { ok: true };
    case "mcpState":
      return { ok: true, data: mcpBridge.state() };
    case "mcpStart":
      return { ok: true, data: await mcpBridge.start() };
    case "mcpStop":
      return { ok: true, data: mcpBridge.stop() };
    default:
      throw new Error("Unknown shell action.");
  }
}

// Settings written directly to storage (e.g. by a module page) are applied too.
chrome.storage.onChanged.addListener((changes, area) => {
  if (area !== "local" || !(SETTINGS_STORAGE_KEY in changes)) return;
  void loadSettings(store).then((next) => {
    if (JSON.stringify(next) !== JSON.stringify(settings)) void applySettings(next);
  });
});

async function applySettings(next: M365Settings): Promise<void> {
  const previous = settings;
  settings = next;
  mcpBridge.onSettingsChanged();
  await syncContentScripts().catch((error) => console.error("[M365 Tools] content script sync failed", error));
  for (const listener of settingsListeners) {
    try {
      listener(next, previous);
    } catch (error) {
      console.error(error);
    }
  }
  const broadcast: SettingsChangedBroadcast = { module: "shell", action: "settingsChanged", settings: next };
  chrome.runtime.sendMessage(broadcast).catch(() => undefined);
}

// ---------------------------------------------------------------------------
// Content scripts: registered only for enabled modules
// ---------------------------------------------------------------------------

// Install, start-up and settings changes can all ask for a sync at once;
// run them one after another so the same id is never registered twice.
let syncQueue: Promise<void> = Promise.resolve();

function syncContentScripts(forceReregister = false): Promise<void> {
  const run = syncQueue.then(() => syncContentScriptsNow(forceReregister));
  syncQueue = run.catch(() => undefined);
  return run;
}

async function syncContentScriptsNow(forceReregister: boolean): Promise<void> {
  const registered = await chrome.scripting.getRegisteredContentScripts();
  const registeredIds = new Set(registered.map((script) => script.id));
  const remove: string[] = [];
  const add: chrome.scripting.RegisteredContentScript[] = [];

  for (const id of MODULE_IDS) {
    const module = BACKGROUND_MODULES[id];
    const wanted = settings.modules[id] ? module.contentScripts : [];
    const wantedIds = new Set(wanted.map((script) => script.id));
    for (const script of registered) {
      if (!script.id.startsWith(`${id}:`)) continue;
      if (forceReregister || !wantedIds.has(script.id)) remove.push(script.id);
    }
    for (const script of wanted) {
      if (forceReregister || !registeredIds.has(script.id)) add.push(script);
    }
  }
  // Scripts from a module that no longer exists.
  for (const script of registered) {
    const owner = script.id.split(":")[0] as ModuleId;
    if (!MODULE_IDS.includes(owner)) remove.push(script.id);
  }

  if (remove.length) await chrome.scripting.unregisterContentScripts({ ids: [...new Set(remove)] });
  if (add.length) await chrome.scripting.registerContentScripts(add);
}

chrome.runtime.onInstalled.addListener(({ reason }) => {
  // Only extension updates can change an already registered definition.
  void ready.then(() => syncContentScripts(reason === "update")).catch((error) => console.error(error));
});
void ready.then(() => syncContentScripts()).catch((error) => console.error(error));

// ---------------------------------------------------------------------------
// Surface: side panel (default) or popup
// ---------------------------------------------------------------------------

async function loadSurface(): Promise<Surface> {
  try {
    const stored = await chrome.storage.local.get(SURFACE_STORAGE_KEY);
    return stored[SURFACE_STORAGE_KEY] === "popup" ? "popup" : "sidepanel";
  } catch {
    return "sidepanel";
  }
}

async function applySurface(surface: Surface): Promise<void> {
  try {
    await chrome.action.setPopup({ popup: surface === "popup" ? POPUP_PATH : "" });
  } catch (error) {
    console.warn("Unable to set action popup.", error);
  }
  if (!("sidePanel" in chrome)) return;
  try {
    // Route the icon through the extension action for an explicit activeTab grant.
    const windowsAccess = settings.modules.windows && settings.mcp.windows.enabled;
    await chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: surface === "sidepanel" && !windowsAccess });
    await chrome.sidePanel.setOptions({ path: SIDE_PANEL_PATH, enabled: surface === "sidepanel" });
  } catch (error) {
    console.warn("Unable to set side panel behavior.", error);
  }
}

chrome.action.onClicked.addListener(tab => {
  // Must run synchronously in the toolbar gesture, before awaiting storage.
  if (chrome.sidePanel?.open) void chrome.sidePanel.open({ windowId: tab.windowId }).catch(() => undefined);
});

context.onSettingsChanged((next, previous) => {
  if (next.modules.windows !== previous.modules.windows || next.mcp.windows.enabled !== previous.mcp.windows.enabled) {
    void loadSurface().then(applySurface);
  }
});
void ready.then(loadSurface).then(applySurface);
