import { outlookTools } from "../modules/outlook/mcp/tools.ts";
/**
 * Every module's MCP tool definitions (Node side only: these import zod).
 */
import type { z } from "zod";
import type { McpToolDefinition } from "../core/mcp.ts";
import { MODULE_IDS, moduleForTool, type ModuleId } from "../core/modules.ts";
import { plannerTools } from "../modules/planner/mcp/tools.ts";
import { excelTools } from "../modules/excel/mcp/tools.ts";
import { windowsTools } from "../modules/windows/mcp/tools.ts";
import { sharepointTools } from "../modules/sharepoint/mcp/tools.ts";
import { teamsTools } from "../modules/teams/mcp/tools.ts";

export type ToolDefinition = McpToolDefinition<z.ZodType>;

export const TOOLS_BY_MODULE: Record<ModuleId, Record<string, ToolDefinition>> = {
  teams: teamsTools,
  sharepoint: sharepointTools,
  windows: windowsTools,
  excel: excelTools,
  planner: plannerTools,
  outlook: outlookTools
};

for (const id of MODULE_IDS) {
  for (const name of Object.keys(TOOLS_BY_MODULE[id])) {
    if (moduleForTool(name) !== id) throw new Error(`Tool ${name} must start with ${id}_.`);
  }
}

export function allTools(modules: readonly ModuleId[] = MODULE_IDS): Record<string, ToolDefinition> {
  return Object.assign({}, ...modules.map((id) => TOOLS_BY_MODULE[id]));
}

/** Validates a call from the MCP server before it reaches the browser. */
export function parseToolCall(name: unknown, input: unknown): { name: string; input: Record<string, unknown> } {
  const tools = allTools();
  if (typeof name !== "string" || !Object.hasOwn(tools, name)) throw new Error("Unknown M365 Tools MCP tool.");
  return { name, input: tools[name].schema.parse(input ?? {}) as Record<string, unknown> };
}
