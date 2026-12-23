import { outlookBackground } from "../modules/outlook/background.ts";
import type { ModuleId } from "../core/modules.ts";
import { plannerBackground } from "../modules/planner/background.ts";
import { excelBackground } from "../modules/excel/background.ts";
import { windowsBackground } from "../modules/windows/background.ts";
import { sharepointBackground } from "../modules/sharepoint/background.ts";
import { teamsBackground } from "../modules/teams/background.ts";
import type { BackgroundModule } from "./types.ts";

export const BACKGROUND_MODULES: Record<ModuleId, BackgroundModule> = {
  teams: teamsBackground,
  sharepoint: sharepointBackground,
  windows: windowsBackground,
  excel: excelBackground,
  planner: plannerBackground,
  outlook: outlookBackground
};
