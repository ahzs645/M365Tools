import type { BackgroundModule } from "../../background/types.ts";
import { outlookHandlers } from "./mcp/handlers.ts";

export const outlookBackground: BackgroundModule = {
  id: "outlook",
  contentScripts: [],
  mcp: { handlers: outlookHandlers, isWrite: () => false }
};
