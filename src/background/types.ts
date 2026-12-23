import type { M365Settings } from "../core/featureFlags.ts";
import type { ModuleMessage } from "../core/messages.ts";
import type { ModuleId } from "../core/modules.ts";

/** What the background shell gives each module. */
export interface BackgroundContext {
  /** Current settings (kept in sync with storage). */
  settings(): M365Settings;
  bridgeRunning(): boolean;
  isEnabled(id: ModuleId): boolean;
  /** Called after settings change and content scripts were re-registered. */
  onSettingsChanged(listener: (settings: M365Settings, previous: M365Settings) => void): void;
}

/** Return this from `onMessage` to leave the message unanswered (another listener may answer). */
export const NOT_HANDLED: unique symbol = Symbol("not-handled");

export interface McpCallContext {
  /** True when the user allowed writes for this module in Settings → MCP bridge. */
  writesAllowed: boolean;
}

export type McpToolHandler = (input: Record<string, unknown>, context: McpCallContext) => Promise<unknown>;

export interface BackgroundMcp {
  revoke?(): void;
  /** Modules without a pause handler are revoked on unexpected host loss. */
  onBridgeDisconnect?(): void;
  needsReconnect?(): boolean;
  sessionWritesAllowed?(input: Record<string, unknown>): boolean;
  /** Keyed by full tool name, e.g. `planner_get_sync_plan`. Must match the module's `mcp/tools.ts`. */
  handlers: Record<string, McpToolHandler>;
  /** Whether this particular call writes. Writes are refused unless allowed in settings. */
  isWrite(tool: string, input: Record<string, unknown>): boolean;
}

/**
 * A module's background half. The shell owns the single
 * `chrome.runtime.onMessage` listener and routes `{ module, action }`
 * envelopes here only while the module is enabled.
 */
export interface BackgroundModule {
  id: ModuleId;
  /**
   * Registered with `chrome.scripting.registerContentScripts` while the module
   * is enabled, unregistered when it is turned off. Every `id` must start with
   * `<moduleId>:` and every `js`/`css` path is relative to the extension root
   * (e.g. `teams/content/chat.js`).
   */
  contentScripts: chrome.scripting.RegisteredContentScript[];
  /**
   * Called once each time the service worker starts, whether or not the module
   * is enabled. Register webRequest/tabs/alarms listeners here and check
   * `context.isEnabled(id)` inside them.
   */
  install?(context: BackgroundContext): void;
  /**
   * Handle a message addressed to this module. Return a value or a promise for
   * the response, or {@link NOT_HANDLED}. Thrown errors become
   * `{ ok: false, error }`. Validate `sender` yourself where it matters.
   */
  onMessage?(
    message: ModuleMessage,
    sender: chrome.runtime.MessageSender,
    context: BackgroundContext
  ): unknown | Promise<unknown> | typeof NOT_HANDLED;
  mcp?: BackgroundMcp;
}
