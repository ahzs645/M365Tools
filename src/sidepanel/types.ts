import type { M365Settings } from "../core/featureFlags.ts";
import type { ModuleMessage } from "../core/messages.ts";
import type { ModuleId } from "../core/modules.ts";
import type { TabReply } from "../shared/chrome.ts";
import type { ToastTone } from "./ui/toasts.ts";

/**
 * A launcher tile. Opening it shows `#panel-<id>` from the module's
 * `panel/panels.html` in the detail view.
 */
export interface PanelTool {
  /** Unique across modules; prefix with the module id, e.g. `teams-chat-export`. */
  id: string;
  title: string;
  subtitle: string;
  /** Inline SVG markup (24×24 viewBox, stroke="currentColor"). */
  icon: string;
  searchTerms?: string;
  badge?: string;
  /** Called each time the tool is shown. */
  onOpen?(): void;
  /** Called when the user leaves the tool. */
  onClose?(): void;
  /** Back button inside the tool. Return true when handled (e.g. a sub-view went back to its menu). */
  onBack?(): boolean;
}

export interface PanelContext {
  settings(): M365Settings;
  onSettingsChanged(listener: (settings: M365Settings) => void): void;

  /** The active tab of the window this panel belongs to. */
  activeTab(): Promise<chrome.tabs.Tab | undefined>;
  /** Fires when the user switches tab, or the active tab navigates or finishes loading. */
  onActiveTabChanged(listener: (tab: chrome.tabs.Tab | undefined) => void): void;

  sendToBackground<T = unknown>(message: ModuleMessage): Promise<T>;
  /** Never rejects; `{ ok: false }` when the tab has no listener or times out (default 4 s). */
  sendToTab<T = unknown>(
    tabId: number,
    message: ModuleMessage,
    options?: { frameId?: number; timeoutMs?: number }
  ): Promise<TabReply<T>>;

  toast(tone: ToastTone, title: string, message: string): void;
  setSubtitle(text: string): void;
  openTool(id: string): void;
  /** Id of the tool currently shown, or null on the launcher/settings. Use to pause polling. */
  currentTool(): string | null;
  /** Opens a module page (`src/modules/<module>/pages/<page>/index.html`) in a new tab next to the active one. */
  openPage(module: ModuleId, page: string, query?: Record<string, string>): Promise<void>;
}

/**
 * The side-panel half of a module, exported as `<module>Panel` from
 * `src/modules/<module>/panel/index.ts`. Its markup lives in
 * `src/modules/<module>/panel/panels.html` (included at build time) as
 * `<div id="panel-<tool id>" class="tool-panel">…</div>` blocks.
 */
export interface PanelModule {
  module: ModuleId;
  tools: PanelTool[];
  /** Wire up the module's panels. Called once at start-up, even if the module is off. */
  mount(context: PanelContext): void;
}
