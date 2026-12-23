import type { Snapshot } from "./snapshot.ts";

export const graphOrigins = ["https://login.microsoftonline.com/*", "https://graph.microsoft.com/*"];
export const deviceSignInUrl = "https://microsoft.com/devicelogin";
export const autoRefreshMs = 6 * 60 * 60 * 1000;

export type SyncState =
  | { state: "idle" }
  | { state: "running"; count: number }
  | { state: "error"; message: string };

export interface OrgStatus {
  connected: boolean;
  tenantId?: string;
  snapshot: Snapshot | null;
  sync: SyncState;
}
