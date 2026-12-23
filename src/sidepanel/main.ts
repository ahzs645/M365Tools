import { outlookPanel } from "../modules/outlook/panel/index.ts";
/**
 * Side panel shell: launcher grouped by module, the detail view that hosts
 * each module's tool panels, and Settings (surface, theme, modules, MCP).
 */
import "./styles.css";
import type { ConnectedPage } from "../background/servicePages.ts";
import { mountThisPage } from "./thisPage.ts";
import { classifyUrl } from "../modules/teams/protocol.ts";

import { formatError } from "../core/errors.ts";
import { defaultSettings, type M365Settings } from "../core/featureFlags.ts";
import {
  THEME_STORAGE_KEY,
  isShellMessage,
  type McpBridgeState,
  type ModuleMessage,
  type Result,
  type SettingsChangedBroadcast,
  type ShellMessage,
  type Surface,
  SURFACE_STORAGE_KEY
} from "../core/messages.ts";
import { MODULE_IDS, MODULES, type ModuleId } from "../core/modules.ts";
import { getActiveTab, pageUrl, sendToBackground, sendToTab } from "../shared/chrome.ts";
import { plannerPanel } from "../modules/planner/panel/index.ts";
import { excelPanel } from "../modules/excel/panel/index.ts";
import { windowsPanel } from "../modules/windows/panel/index.ts";
import { sharepointPanel } from "../modules/sharepoint/panel/index.ts";
import { teamsPanel } from "../modules/teams/panel/index.ts";
import { showToast } from "./ui/toasts.ts";
import { installTooltips } from "./ui/tooltips.ts";
import type { PanelContext, PanelModule, PanelTool } from "./types.ts";

const PANELS: Record<ModuleId, PanelModule> = {
  teams: teamsPanel,
  sharepoint: sharepointPanel,
  windows: windowsPanel,
  excel: excelPanel,
  planner: plannerPanel,
  outlook: outlookPanel
};

type Theme = "system" | "light" | "dark";

function $(selector: string): HTMLElement {
  const element = document.querySelector<HTMLElement>(selector);
  if (!element) throw new Error(`Side panel element ${selector} is missing.`);
  return element;
}

const el = {
  home: $("#home-button"),
  themeToggle: $("#theme-toggle"),
  settingsButton: $("#settings-button"),
  launcher: $("#view-launcher"),
  sections: $("#launcher-sections"),
  launcherEmpty: $("#launcher-empty"),
  search: $("#tool-search") as HTMLInputElement,
  detail: $("#view-detail"),
  back: $("#detail-back"),
  title: $("#detail-title"),
  subtitle: $("#detail-subtitle"),
  settingsModules: $("#settings-modules"),
  settingsMcp: $("#settings-mcp"),
  mcpStatus: $("#mcp-status"),
  mcpEnableAll: $("#mcp-enable-all") as HTMLButtonElement,
  mcpStart: $("#mcp-start") as HTMLButtonElement,
  mcpStop: $("#mcp-stop") as HTMLButtonElement,
  mcpInstall: $("#mcp-install-command"),
  version: $("#about-version")
};

let settings: M365Settings = defaultSettings();
const settingsListeners: Array<(settings: M365Settings) => void> = [];
const tabListeners: Array<(tab: chrome.tabs.Tab | undefined) => void> = [];
const toolsById = new Map<string, { tool: PanelTool; module: ModuleId }>();
let refreshThisPage: (() => void) | undefined;
let currentTool: string | null = null;
let windowId: number | undefined;

// ---------------------------------------------------------------------------
// Context handed to every module panel
// ---------------------------------------------------------------------------

async function activeTab(): Promise<chrome.tabs.Tab | undefined> {
  if (windowId !== undefined) {
    const [tab] = await chrome.tabs.query({ active: true, windowId });
    return tab;
  }
  return getActiveTab();
}

const context: PanelContext = {
  settings: () => settings,
  onSettingsChanged: (listener) => {
    settingsListeners.push(listener);
  },
  activeTab,
  onActiveTabChanged: (listener) => {
    tabListeners.push(listener);
  },
  sendToBackground: <T>(message: ModuleMessage) => sendToBackground<T>(message),
  sendToTab: (tabId, message, options) => sendToTab(tabId, message, options),
  toast: (tone, title, message) => showToast(tone, title, message),
  setSubtitle: (text) => {
    el.subtitle.textContent = text;
  },
  openTool: (id) => openTool(id),
  currentTool: () => currentTool,
  openPage: async (module, page, query) => {
    const tab = await activeTab();
    await chrome.tabs.create({
      url: pageUrl(module, page, query),
      windowId: tab?.windowId,
      index: tab ? tab.index + 1 : undefined
    });
  }
};

function notifyTabChange(): void {
  void activeTab().then((tab) => {
    for (const listener of tabListeners) {
      try {
        listener(tab);
      } catch (error) {
        console.error(error);
      }
    }
  });
}

chrome.tabs.onActivated.addListener((info) => {
  if (windowId === undefined || info.windowId === windowId) notifyTabChange();
});
chrome.tabs.onUpdated.addListener((_tabId, change, tab) => {
  if (!tab.active || (windowId !== undefined && tab.windowId !== windowId)) return;
  if (change.url || change.status === "complete") notifyTabChange();
});

// ---------------------------------------------------------------------------
// Launcher and navigation
// ---------------------------------------------------------------------------

function renderLauncher(): void {
  el.sections.replaceChildren();
  let visible = 0;
  for (const id of MODULE_IDS) {
    if (!settings.modules[id]) continue;
    const panel = PANELS[id];
    const section = document.createElement("section");
    section.className = "launcher-section";
    section.dataset.module = id;
    const label = document.createElement("span");
    label.className = "section-label";
    label.textContent = MODULES[id].label;
    const grid = document.createElement("div");
    grid.className = "app-grid";
    grid.setAttribute("role", "group");
    grid.setAttribute("aria-label", `${MODULES[id].label} tools`);
    for (const tool of panel.tools) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "app-tile";
      button.dataset.toolId = tool.id;
      button.dataset.searchTerms = `${tool.title} ${tool.subtitle} ${tool.searchTerms ?? ""} ${MODULES[id].label}`.toLowerCase();
      button.dataset.status = "ready";
      button.title = tool.subtitle;
      const icon = document.createElement("span");
      icon.className = "app-tile__icon";
      icon.setAttribute("aria-hidden", "true");
      icon.innerHTML = tool.icon; // static markup from module source
      const name = document.createElement("span");
      name.className = "app-tile__label";
      name.textContent = tool.title;
      button.append(icon, name);
      if (tool.badge) {
        const badge = document.createElement("span");
        badge.className = "app-tile__badge";
        badge.textContent = tool.badge;
        button.append(badge);
      }
      button.addEventListener("click", async () => {
        if (tool.id === "teams-chat-viewer") {
          await context.openPage("teams", "results");
          return;
        }
        if (tool.id === "teams-meetings") {
          const tab = await activeTab();
          if (tab?.id !== undefined && classifyUrl(tab.url).site === "teams") {
            await context.openPage("teams", "meetings", { tab: String(tab.id) });
            return;
          }
        }
        openTool(tool.id);
      });
      grid.append(button);
      visible += 1;
    }
    section.append(label, grid);
    el.sections.append(section);
  }
  el.launcherEmpty.hidden = visible > 0;
  applySearch();
}

function applySearch(): void {
  const terms = el.search.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
  for (const section of el.sections.querySelectorAll<HTMLElement>(".launcher-section")) {
    let shown = 0;
    for (const tile of section.querySelectorAll<HTMLElement>(".app-tile")) {
      const match = terms.every((term) => (tile.dataset.searchTerms ?? "").includes(term));
      tile.hidden = !match;
      if (match) shown += 1;
    }
    section.hidden = shown === 0;
  }
}

function showPanel(panelId: string): void {
  for (const panel of document.querySelectorAll<HTMLElement>(".tool-panel")) {
    panel.classList.toggle("is-active", panel.id === `panel-${panelId}`);
    panel.hidden = panel.id !== `panel-${panelId}`;
  }
  el.launcher.hidden = true;
  el.launcher.classList.remove("is-active");
  el.detail.hidden = false;
  el.detail.classList.add("is-active");
  el.detail.querySelector(".detail-body")?.scrollTo({ top: 0 });
}

function leaveTool(): void {
  if (currentTool) toolsById.get(currentTool)?.tool.onClose?.();
  currentTool = null;
}

function openTool(id: string): void {
  const entry = toolsById.get(id);
  if (!entry) return;
  if (!settings.modules[entry.module]) {
    showToast("warning", "Module is off", `${MODULES[entry.module].label} is turned off in Settings → Modules.`);
    return;
  }
  if (entry.tool.page) {
    void context.openPage(entry.module, entry.tool.page).catch((error) => {
      showToast("error", entry.tool.title, formatError(error));
    });
    return;
  }
  leaveTool();
  currentTool = id;
  el.title.textContent = entry.tool.title;
  el.subtitle.textContent = entry.tool.subtitle;
  showPanel(id);
  entry.tool.onOpen?.();
}

function openSettings(): void {
  leaveTool();
  el.title.textContent = "Settings";
  el.subtitle.textContent = "Modules, MCP bridge and appearance.";
  showPanel("settings");
  void refreshMcpState();
}

function goHome(): void {
  leaveTool();
  el.detail.hidden = true;
  el.detail.classList.remove("is-active");
  el.launcher.hidden = false;
  el.launcher.classList.add("is-active");
  refreshThisPage?.();
  el.search.focus();
}

el.home.addEventListener("click", goHome);
el.settingsButton.addEventListener("click", openSettings);
el.back.addEventListener("click", () => {
  const entry = currentTool ? toolsById.get(currentTool) : undefined;
  if (entry?.tool.onBack?.()) return;
  goHome();
});
el.search.addEventListener("input", () => {
  applySearch();
  refreshThisPage?.();
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !el.detail.hidden && !(event.target instanceof HTMLInputElement)) el.back.click();
});

// ---------------------------------------------------------------------------
// Settings: modules and MCP
// ---------------------------------------------------------------------------

async function shell<T>(message: ShellMessage): Promise<T> {
  const response = (await sendToBackground<Result<T>>(message)) ?? { ok: false, error: "No response." };
  if (!response.ok) throw new Error(response.error);
  return response.data;
}

function checkField(label: string, hint: string, checked: boolean, onChange: (value: boolean) => void, disabled = false): HTMLLabelElement {
  const field = document.createElement("label");
  field.className = "check-field";
  const input = document.createElement("input");
  input.type = "checkbox";
  input.checked = checked;
  input.disabled = disabled;
  input.addEventListener("change", () => onChange(input.checked));
  const text = document.createElement("span");
  const strong = document.createElement("strong");
  strong.textContent = label;
  const small = document.createElement("small");
  small.textContent = hint;
  text.append(strong, small);
  field.append(input, text);
  return field;
}

async function updateSettings(mutate: (draft: M365Settings) => void, success: string): Promise<void> {
  const draft = structuredClone(settings);
  mutate(draft);
  try {
    applySettings(await shell<M365Settings>({ module: "shell", action: "saveSettings", settings: draft }));
    showToast("success", "Settings saved", success);
  } catch (error) {
    renderSettings();
    showToast("error", "Settings not saved", formatError(error));
  }
}

function renderSettings(): void {
  el.settingsModules.replaceChildren(
    ...MODULE_IDS.map((id) =>
      checkField(MODULES[id].label, MODULES[id].description, settings.modules[id], (value) =>
        void updateSettings((draft) => {
          draft.modules[id] = value;
        }, `${MODULES[id].label} is now ${value ? (id === "windows" || id === "excel" ? "on." : "on. Reload open tabs to start it there.") : "off."}`)
      )
    )
  );

  el.settingsMcp.replaceChildren(
    ...MODULE_IDS.flatMap((id) => {
      const moduleOn = settings.modules[id];
      const mcp = settings.mcp[id];
      const fields = [
        checkField(
          `${MODULES[id].label} tools`,
          moduleOn ? `Expose ${MODULES[id].mcpPrefix}* tools to the MCP client.` : "Turn the module on first.",
          mcp.enabled,
          (value) =>
            void updateSettings((draft) => {
              draft.mcp[id].enabled = value;
              if (!value) draft.mcp[id].allowWrites = false;
            }, `MCP access for ${MODULES[id].label} is ${value ? "on" : "off"}.`),
          !moduleOn
        )
      ];
      if (MODULES[id].mcpHasWrites === true) {
        const writes = checkField(
          "Allow reviewed writes",
          "Lets MCP apply previewed changes. Leave off for read-only access.",
          mcp.allowWrites,
          (value) =>
            void updateSettings((draft) => {
              draft.mcp[id].allowWrites = value;
            }, `MCP writes for ${MODULES[id].label} are ${value ? "allowed" : "blocked"}.`),
          !moduleOn || !mcp.enabled
        );
        writes.classList.add("check-field--nested");
        fields.push(writes);
      }
      return fields;
    })
  );
  el.mcpEnableAll.disabled = MODULE_IDS.every(id => !settings.modules[id] || settings.mcp[id].enabled);
}

function applySettings(next: M365Settings): void {
  settings = next;
  renderLauncher();
  renderSettings();
  if (currentTool) {
    const entry = toolsById.get(currentTool);
    if (entry && !settings.modules[entry.module]) goHome();
  }
  for (const listener of settingsListeners) {
    try {
      listener(settings);
    } catch (error) {
      console.error(error);
    }
  }
}

function renderMcpState(state: McpBridgeState): void {
  const label = { off: "off", starting: "starting…", on: "running" }[state.mode];
  el.mcpStatus.textContent = `Bridge: ${label}.${state.error ? ` ${state.error}` : ""}`;
  el.mcpStart.disabled = state.mode !== "off";
  el.mcpStop.disabled = state.mode === "off";
  el.mcpInstall.textContent = `node companion/mcp/install-mcp-host.mjs ${state.extensionId}`;
}

const connectedDetails = $("#connected-pages") as HTMLDetailsElement;
const connectedList = $("#connected-page-list");
let connectedSnapshot = "";
let readingConnections = false;
async function refreshConnections() {
  if (readingConnections || !connectedDetails.open || !connectedDetails.getClientRects().length || document.hidden) return;
  readingConnections = true;
  try {
    const pages = await shell<ConnectedPage[]>({ module: "shell", action: "connectedPages" });
    const snapshot = JSON.stringify(pages);
    if (snapshot === connectedSnapshot) return;
    connectedSnapshot = snapshot;
    connectedList.replaceChildren(...pages.map(page => {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "button button--subtle";
      button.textContent = page.title + " · Tab " + page.tabId;
      button.title = "Bring this " + page.service + " page to the front";
      button.addEventListener("click", () => {
        void shell({ module: "shell", action: "focusConnectedPage", tabId: page.tabId })
          .catch(error => showToast("warning", "Page unavailable", formatError(error)));
      });
      return button;
    }));
    if (!pages.length) connectedList.textContent = "No pages connected through MCP.";
  } catch (error) {
    connectedSnapshot = "";
    connectedList.textContent = formatError(error);
  } finally {
    readingConnections = false;
  }
}
connectedDetails.addEventListener("toggle", () => void refreshConnections());
window.setInterval(() => void refreshConnections(), 2000);
window.setInterval(() => {
  if (!document.getElementById("panel-settings")?.hidden) void refreshMcpState();
}, 4000);

async function refreshMcpState(): Promise<void> {
  try {
    renderMcpState(await shell<McpBridgeState>({ module: "shell", action: "mcpState" }));
  } catch (error) {
    el.mcpStatus.textContent = formatError(error);
  }
}

el.mcpEnableAll.addEventListener("click", () => {
  el.mcpEnableAll.disabled = true;
  void updateSettings((draft) => {
    for (const id of MODULE_IDS) {
      if (draft.modules[id]) draft.mcp[id].enabled = true;
    }
  }, "MCP access is on for all enabled modules.");
});

el.mcpStart.addEventListener("click", () => {
  el.mcpStart.disabled = true;
  el.mcpStatus.textContent = "Bridge: starting…";
  void shell<McpBridgeState>({ module: "shell", action: "mcpStart" })
    .then((state) => {
      renderMcpState(state);
      showToast("success", "MCP bridge running", "Your MCP client can now call the enabled modules' tools.");
    })
    .catch((error) => {
      showToast("error", "Bridge did not start", formatError(error));
      void refreshMcpState();
    });
});
el.mcpStop.addEventListener("click", () => {
  void shell<McpBridgeState>({ module: "shell", action: "mcpStop" }).then(renderMcpState, () => refreshMcpState());
});

chrome.runtime.onMessage.addListener((message: unknown) => {
  if (isShellMessage(message) && (message as unknown as SettingsChangedBroadcast).action === "settingsChanged") {
    applySettings((message as unknown as SettingsChangedBroadcast).settings);
  }
  return false;
});

// ---------------------------------------------------------------------------
// Surface and theme
// ---------------------------------------------------------------------------

function selectRadio(name: string, value: string): void {
  for (const radio of document.querySelectorAll<HTMLInputElement>(`input[name="${name}"]`)) {
    radio.checked = radio.value === value;
  }
}

function applyTheme(theme: Theme): void {
  if (theme === "system") delete document.documentElement.dataset.theme;
  else document.documentElement.dataset.theme = theme;
  try {
    localStorage.setItem(THEME_STORAGE_KEY, theme);
  } catch {
    // Storage unavailable; the theme still applies for this session.
  }
  selectRadio("theme", theme);
  void chrome.storage.local.set({ [THEME_STORAGE_KEY]: theme });
}

function effectiveDark(): boolean {
  const explicit = document.documentElement.dataset.theme;
  if (explicit) return explicit === "dark";
  return window.matchMedia("(prefers-color-scheme: dark)").matches;
}

el.themeToggle.addEventListener("click", () => applyTheme(effectiveDark() ? "light" : "dark"));
for (const radio of document.querySelectorAll<HTMLInputElement>('input[name="theme"]')) {
  radio.addEventListener("change", () => radio.checked && applyTheme(radio.value as Theme));
}
for (const radio of document.querySelectorAll<HTMLInputElement>('input[name="surface"]')) {
  radio.addEventListener("change", () => {
    if (!radio.checked) return;
    void shell<Surface>({ module: "shell", action: "setSurface", surface: radio.value as Surface })
      .then(() =>
        showToast(
          "success",
          "Surface updated",
          radio.value === "popup" ? "The toolbar icon now opens a popup." : "The toolbar icon now opens the side panel."
        )
      )
      .catch((error) => showToast("error", "Surface not changed", formatError(error)));
  });
}

// ---------------------------------------------------------------------------
// Start-up
// ---------------------------------------------------------------------------

async function start(): Promise<void> {
  installTooltips();
  el.version.textContent = `v${chrome.runtime.getManifest().version}`;
  try {
    windowId = (await chrome.windows.getCurrent()).id;
  } catch {
    windowId = undefined;
  }

  const stored = await chrome.storage.local.get([THEME_STORAGE_KEY, SURFACE_STORAGE_KEY]);
  const theme = stored[THEME_STORAGE_KEY];
  applyTheme(theme === "light" || theme === "dark" ? theme : "system");
  selectRadio("surface", stored[SURFACE_STORAGE_KEY] === "popup" ? "popup" : "sidepanel");

  try {
    settings = await shell<M365Settings>({ module: "shell", action: "getSettings" });
  } catch (error) {
    showToast("error", "Settings unavailable", formatError(error));
  }

  for (const id of MODULE_IDS) {
    for (const tool of PANELS[id].tools) toolsById.set(tool.id, { tool, module: id });
  }
  for (const id of MODULE_IDS) {
    try {
      PANELS[id].mount(context);
    } catch (error) {
      console.error(`[M365 Tools] ${id} panel failed to mount`, error);
      showToast("error", `${MODULES[id].label} panel failed`, formatError(error));
    }
  }
  refreshThisPage = mountThisPage(context, () => !el.launcher.hidden && !document.hidden && !el.search.value.trim());
  applySettings(settings);
  notifyTabChange();

  const params = new URL(location.href).searchParams;
  const requested = params.get("tool");
  if (params.get("view") === "settings") openSettings();
  else if (requested && toolsById.has(requested)) openTool(requested);
}

void start();

