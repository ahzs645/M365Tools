/**
 * Message envelopes shared by every module.
 *
 * Every runtime message (content script → background, extension page →
 * background, background → content script) carries the module it belongs to,
 * so modules can keep their own action names without colliding:
 *
 *   { module: "teams", action: "openResults", ...payload }
 *
 * The background router delivers a module message only to that module and only
 * while the module is enabled. Shell messages use `module: "shell"`.
 */
import { isModuleId, type ModuleId } from "./modules.ts";
import type { M365Settings } from "./featureFlags.ts";

export interface ModuleMessage<Action extends string = string> {
  module: ModuleId;
  action: Action;
  [key: string]: unknown;
}

export function isModuleMessage(value: unknown): value is ModuleMessage {
  return (
    !!value &&
    typeof value === "object" &&
    isModuleId((value as { module?: unknown }).module) &&
    typeof (value as { action?: unknown }).action === "string"
  );
}

/** Standard result shape for shell commands and MCP tool calls. */
export type Result<T> = { ok: true; data: T } | { ok: false; error: string };

export type Surface = "sidepanel" | "popup";
export const SURFACE_STORAGE_KEY = "m365-tools-surface";
export const THEME_STORAGE_KEY = "m365-tools-theme";

export type McpBridgeMode = "off" | "starting" | "on";

export interface McpBridgeState {
  mode: McpBridgeMode;
  /** Last error from the native host, if the bridge stopped unexpectedly. */
  error?: string;
  /** Native messaging host name the installer registers. */
  hostName: string;
  extensionId: string;
}

export type ShellMessage =
  | { module: "shell"; action: "getSettings" }
  | { module: "shell"; action: "saveSettings"; settings: M365Settings }
  | { module: "shell"; action: "setSurface"; surface: Surface }
  | { module: "shell"; action: "connectedPages" }
  | { module: "shell"; action: "focusConnectedPage"; tabId: number }
  | { module: "shell"; action: "mcpState" }
  | { module: "shell"; action: "mcpStart" }
  | { module: "shell"; action: "mcpStop" };

export function isShellMessage(value: unknown): value is ShellMessage {
  return !!value && typeof value === "object" && (value as { module?: unknown }).module === "shell";
}

/** Broadcast from the background to extension pages when settings change. */
export interface SettingsChangedBroadcast {
  module: "shell";
  action: "settingsChanged";
  settings: M365Settings;
}
