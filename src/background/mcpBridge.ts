/**
 * The extension end of the MCP bridge: one Chrome native-messaging port to
 * `src/mcp/host.ts`, shared by every module.
 *
 * A tool call is answered only when
 *   1. the tool's module is enabled (Settings → Modules),
 *   2. MCP access is on for that module (Settings → MCP bridge), and
 *   3. writes have a reviewed-write setting or a matching interactive session.
 */
import { clearConnectedPages } from "./servicePages.ts";
import { formatError } from "../core/errors.ts";
import { disabledMcpMessage, disabledModuleMessage, mcpWritesMessage } from "../core/featureFlags.ts";
import { NATIVE_HOST_NAME, type McpResultMessage, type NativeHostEvent } from "../core/mcp.ts";
import type { McpBridgeState } from "../core/messages.ts";
import { MODULE_IDS, MODULES, moduleForTool, type ModuleId } from "../core/modules.ts";
import type { BackgroundContext, BackgroundModule } from "./types.ts";

export interface McpBridge {
  state(): McpBridgeState;
  start(): Promise<McpBridgeState>;
  stop(): McpBridgeState;
  onSettingsChanged(): void;
}

export function createMcpBridge(
  context: BackgroundContext,
  modules: Record<ModuleId, BackgroundModule>
): McpBridge {
  let port: chrome.runtime.Port | undefined;
  let mode: McpBridgeState["mode"] = "off";
  let lastError: string | undefined;

  const state = (): McpBridgeState => ({
    mode,
    error: lastError,
    hostName: NATIVE_HOST_NAME,
    extensionId: chrome.runtime.id
  });

  const anyMcpEnabled = () =>
    MODULE_IDS.some((id) => context.settings().modules[id] && context.settings().mcp[id].enabled);

  let retry: ReturnType<typeof setTimeout> | undefined;

  const needsReconnect = () => Object.values(modules).some(m => m.mcp?.needsReconnect?.());

  function disconnect(unexpected = false) {
    const old = port;
    port = undefined;
    mode = "off";
    clearTimeout(retry);
    for (const { mcp } of Object.values(modules)) {
      if (unexpected && mcp?.onBridgeDisconnect) mcp.onBridgeDisconnect();
      else mcp?.revoke?.();
    }
    old?.disconnect();
    clearConnectedPages();
  }

  function stop(): McpBridgeState {
    disconnect();
    return state();
  }

  async function dispatch(tool: string, input: Record<string, unknown>): Promise<unknown> {
    const id = moduleForTool(tool);
    if (!id) throw new Error(`Unknown tool ${tool}.`);
    const settings = context.settings();
    if (!settings.modules[id]) throw new Error(disabledModuleMessage(id));
    if (!settings.mcp[id].enabled) throw new Error(disabledMcpMessage(id));
    const mcp = modules[id].mcp;
    const handler = mcp?.handlers[tool];
    if (!mcp || !handler) throw new Error(`This extension version does not provide ${tool}.`);
    const writesAllowed = MODULES[id].mcpHasWrites === "session"
      ? mcp.sessionWritesAllowed?.(input) === true
      : settings.mcp[id].allowWrites;
    if (mcp.isWrite(tool, input) && !writesAllowed) throw new Error(mcpWritesMessage(id));
    return handler(input, { writesAllowed });
  }

  // A flapping host gets at most three attempts. A stable connection resets the budget.
  function reconnect(attempt: number) {
    if (port || attempt >= 3 || !needsReconnect()) return;
    retry = setTimeout(() => {
      if (needsReconnect()) void start(attempt + 1).catch(() => reconnect(attempt + 1));
    }, 1000 * 2 ** attempt);
  }

  async function start(attempt = 0): Promise<McpBridgeState> {
    if (!anyMcpEnabled()) {
      throw new Error("Turn on MCP access for at least one module first.");
    }
    if (port && mode === "on") return state();
    if (port) throw new Error("The bridge is already starting.");
    clearTimeout(retry);
    lastError = undefined;
    const startedAt = Date.now();
    const current = chrome.runtime.connectNative(NATIVE_HOST_NAME);
    port = current;
    mode = "starting";

    const ready = new Promise<void>((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error("The M365 Tools native host did not start. Run the installer shown in Settings → MCP bridge.")), 5000);
      current.onDisconnect.addListener(() => {
        clearTimeout(timer);
        const message = chrome.runtime.lastError?.message || "The M365 Tools native host disconnected.";
        if (port === current) {
          lastError = message;
          const wasRunning = mode === "on";
          disconnect(true);
          if (wasRunning) reconnect(Date.now() - startedAt >= 30000 ? 0 : attempt);
        }
        reject(new Error(message));
      });
      current.onMessage.addListener((message: NativeHostEvent) => {
        if (message?.type === "ready") {
          clearTimeout(timer);
          resolve();
        } else if (message?.type === "error") {
          clearTimeout(timer);
          reject(new Error(message.error));
        }
      });
    });

    current.onMessage.addListener(async (message: NativeHostEvent) => {
      if (message?.type !== "call" || port !== current) return;
      let result: McpResultMessage["result"];
      try {
        result = { ok: true, data: await dispatch(message.tool, message.input ?? {}) };
      } catch (error) {
        result = { ok: false, error: formatError(error) };
      }
      if (port === current) current.postMessage({ type: "result", id: message.id, result } satisfies McpResultMessage);
    });

    try {
      await ready;
      if (port !== current) throw new Error(lastError || "The native host disconnected during startup.");
      mode = "on";
      return state();
    } catch (error) {
      if (port === current) {
        disconnect(true);
        lastError = formatError(error);
      }
      throw error;
    }
  }

  return {
    state,
    start,
    stop,
    onSettingsChanged() {
      const enabled = (id: ModuleId) => context.settings().modules[id] && context.settings().mcp[id].enabled;
      for (const module of Object.values(modules)) {
        if (!enabled(module.id)) module.mcp?.revoke?.();
      }
      clearConnectedPages(enabled);
      if (!anyMcpEnabled()) stop();
    }
  };
}
