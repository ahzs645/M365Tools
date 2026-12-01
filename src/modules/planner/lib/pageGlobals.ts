/**
 * Page-world globals shared by fetchOverride, contextBridge and todoPageApi
 * (all injected into the Planner / To Do page with `<script src>`).
 */

export interface PlannerPageGlobals {
  __plannerGraphToken: string | null;
  __plannerGraphTokenCapturedAt: number | null;
  __plannerPssToken: string | null;
  __plannerPssTokenCapturedAt: number | null;
  __plannerPssProjectId: string | null;
  __plannerDynamicsOrg?: string | null;
  __todoListId: string | null;
  __todoToken: string | null;
  __todoTokenCapturedAt: number | null;
  /** User's email for Substrate API routing. */
  __todoAnchorMailbox: string | null;
}

/** `window` with the Planner Exporter globals. */
export const pageGlobals = window as unknown as Window & Partial<PlannerPageGlobals>;
