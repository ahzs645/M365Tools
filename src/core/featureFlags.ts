/**
 * Settings that turn modules and their MCP access on or off.
 *
 * Stored in `chrome.storage.local` under {@link SETTINGS_STORAGE_KEY} so the
 * side panel, the background service worker and every module page agree.
 * Defaults come from {@link MODULES}; MCP access is always off until the user
 * turns it on for a module.
 */
import { MODULE_IDS, MODULES, type ModuleId } from "./modules.ts";
import type { KeyValueStore } from "./platform.ts";

export interface ModuleMcpSettings {
  /** Expose this module's tools through the local MCP bridge. */
  enabled: boolean;
  /** Allow MCP tools that write (only meaningful when the module has writes). */
  allowWrites: boolean;
}

export interface M365Settings {
  modules: Record<ModuleId, boolean>;
  mcp: Record<ModuleId, ModuleMcpSettings>;
}

export const SETTINGS_STORAGE_KEY = "m365-tools-settings";

export function defaultSettings(): M365Settings {
  const modules = {} as Record<ModuleId, boolean>;
  const mcp = {} as Record<ModuleId, ModuleMcpSettings>;
  for (const id of MODULE_IDS) {
    modules[id] = MODULES[id].defaultEnabled;
    mcp[id] = { enabled: false, allowWrites: false };
  }
  return { modules, mcp };
}

export function mergeSettings(candidate: unknown): M365Settings {
  const merged = defaultSettings();
  if (!candidate || typeof candidate !== "object") return merged;
  const value = candidate as { modules?: Record<string, unknown>; mcp?: Record<string, unknown> };
  for (const id of MODULE_IDS) {
    if (typeof value.modules?.[id] === "boolean") merged.modules[id] = value.modules[id] as boolean;
    const mcp = value.mcp?.[id];
    if (mcp && typeof mcp === "object") {
      const { enabled, allowWrites } = mcp as Partial<ModuleMcpSettings>;
      if (typeof enabled === "boolean") merged.mcp[id].enabled = enabled;
      if (typeof allowWrites === "boolean") merged.mcp[id].allowWrites = allowWrites && MODULES[id].mcpHasWrites === true;
    }
  }
  return merged;
}

export async function loadSettings(store: KeyValueStore): Promise<M365Settings> {
  try {
    return mergeSettings(await store.get(SETTINGS_STORAGE_KEY));
  } catch {
    return defaultSettings();
  }
}

export async function saveSettings(store: KeyValueStore, settings: M365Settings): Promise<M365Settings> {
  const next = mergeSettings(settings);
  await store.set(SETTINGS_STORAGE_KEY, next);
  return next;
}

export function disabledModuleMessage(id: ModuleId): string {
  return `${MODULES[id].label} is turned off in Settings → Modules.`;
}

export function disabledMcpMessage(id: ModuleId): string {
  return `MCP access for ${MODULES[id].label} is turned off in Settings → MCP bridge.`;
}

export function mcpWritesMessage(id: ModuleId): string {
  if (id === "windows") return "Start an interactive session with mouse and keyboard control in the Windows App side panel.";
  return `Writes through MCP are not allowed for ${MODULES[id].label}. Turn on "Allow reviewed writes" in Settings → MCP bridge.`;
}
