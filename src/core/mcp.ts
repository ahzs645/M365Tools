/**
 * Shared MCP bridge contract between the Node side (src/mcp) and the
 * extension's background service worker (src/background/mcpBridge.ts).
 *
 *   MCP client ⇄ stdio ⇄ src/mcp/server.ts ⇄ unix socket ⇄ src/mcp/host.ts
 *     ⇄ Chrome native messaging ⇄ background mcpBridge ⇄ module MCP handlers
 *
 * Tool definitions live per module in `src/modules/<id>/mcp/tools.ts` and use
 * zod schemas. They are only imported on the Node side; the extension imports
 * the zod-free handlers in `src/modules/<id>/mcp/handlers.ts`.
 */
import type { Result } from "./messages.ts";

export const NATIVE_HOST_NAME = "com.m365tools.bridge";
export const MAX_NATIVE_PAYLOAD = 900 * 1024;
/** How long the Node side waits for the browser before reporting a timeout. */
export const MCP_CALL_TIMEOUT_MS = 32_000;

/**
 * One MCP tool. `schema` is a zod object schema; typed loosely here so this
 * file stays free of a zod import.
 */
export interface McpToolDefinition<Schema = unknown> {
  label: string;
  description: string;
  /** True when the tool can change data. Read-only tools may still read private data. */
  write: boolean;
  destructive?: boolean;
  navigation?: boolean;
  schema: Schema;
}

/** Native host → extension. */
export interface McpCallMessage {
  type: "call";
  id: string;
  tool: string;
  input: Record<string, unknown>;
}

/** Extension → native host. */
export interface McpResultMessage {
  type: "result";
  id: string;
  result: Result<unknown> & { status?: number };
}

export type NativeHostEvent = { type: "ready" } | { type: "error"; error: string } | McpCallMessage;
