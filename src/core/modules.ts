/**
 * The optional modules that make up M365 Tools.
 *
 * Each module can be switched on or off from Settings → Modules. A module that
 * is off has no content scripts registered, its launcher tiles are hidden, the
 * background router refuses its messages, and its MCP tools are refused.
 *
 * This file is host-agnostic: no chrome.*, DOM or Node references, so the MCP
 * server (Node) and the extension can both import it.
 */

export const MODULE_IDS = ["teams", "sharepoint", "planner", "outlook"] as const;
export type ModuleId = (typeof MODULE_IDS)[number];

export interface ModuleInfo {
  id: ModuleId;
  /** Short name shown in the launcher section header and Settings. */
  label: string;
  /** One line for Settings → Modules. */
  description: string;
  defaultEnabled: boolean;
  /** Prefix every MCP tool of this module uses, e.g. `teams_`. */
  mcpPrefix: `${ModuleId}_`;
  /** True when at least one MCP tool of this module can write. */
  mcpHasWrites: boolean;
}

export const MODULES: Record<ModuleId, ModuleInfo> = {
  teams: {
    id: "teams",
    label: "Teams",
    description: "Export chats and channels, browse My meetings, and batch-download series transcripts.",
    defaultEnabled: true,
    mcpPrefix: "teams_",
    mcpHasWrites: false
  },
  sharepoint: {
    id: "sharepoint",
    label: "SharePoint & Stream",
    description: "Browse and export SharePoint lists and libraries with presets, and download transcripts and recordings.",
    defaultEnabled: true,
    mcpPrefix: "sharepoint_",
    mcpHasWrites: false
  },
  planner: {
    id: "planner",
    label: "Planner",
    description: "Export Planner, Planner Premium and To Do; import tasks; sync Jira into Planner Premium.",
    defaultEnabled: true,
    mcpPrefix: "planner_",
    mcpHasWrites: true
  },
  outlook: {
    id: "outlook",
    label: "Outlook",
    description: "Find and read mail in the signed-in Outlook web app.",
    defaultEnabled: true,
    mcpPrefix: "outlook_",
    mcpHasWrites: false
  }
};

export function isModuleId(value: unknown): value is ModuleId {
  return typeof value === "string" && (MODULE_IDS as readonly string[]).includes(value);
}

/** The module that owns an MCP tool name, from its prefix. */
export function moduleForTool(tool: string): ModuleId | undefined {
  return MODULE_IDS.find((id) => tool.startsWith(MODULES[id].mcpPrefix));
}
