/**
 * Planner background: export (Graph / PSS / Substrate), To Do and Planner
 * import helpers, token store and downloads. Jira sync actions
 * (`plannerSync:*`) are delegated to ./sync/worker.ts and MCP tools to
 * ./mcp/handlers.ts.
 */
import { NOT_HANDLED, type BackgroundModule } from "../../background/types.ts";
import { handleBackgroundAction } from "./background/handlers.ts";
import { restoreExtractionState, updateExtractionState } from "./background/state.ts";
import { plannerMcp } from "./mcp/handlers.ts";
import { PLANNER_HOST_MATCHES, isBackgroundAction, type ExtractionProgress, type PlannerMessage } from "./protocol.ts";
import { handleSyncMessage } from "./sync/worker.ts";

const KEEP_ALIVE_ALARM = "planner:keepAlive";

export const plannerBackground: BackgroundModule = {
  id: "planner",

  // Planner Exporter's manifest content_scripts, registered while the module is on.
  contentScripts: [
    {
      id: "planner:browser-export",
      matches: ["https://planner.cloud.microsoft/*"],
      js: ["planner/page/plannerBrowserExport.js"],
      world: "MAIN",
      runAt: "document_start"
    },
    {
      id: "planner:content",
      matches: [...PLANNER_HOST_MATCHES],
      js: ["planner/content/main.js"],
      runAt: "document_start",
      allFrames: true
    }
  ],

  install(context) {
    // Restore state on startup
    restoreExtractionState();

    chrome.runtime.onInstalled.addListener((details) => {
      if (!context.isEnabled("planner")) return;
      if (details.reason === "install") {
        console.log("[Planner Exporter] Extension installed");
      } else if (details.reason === "update") {
        console.log("[Planner Exporter] Extension updated to version", chrome.runtime.getManifest().version);
      }
    });

    // Keep service worker alive while the module is on.
    const syncKeepAlive = (enabled: boolean) => {
      if (enabled) void chrome.alarms.create(KEEP_ALIVE_ALARM, { periodInMinutes: 1 });
      else void chrome.alarms.clear(KEEP_ALIVE_ALARM);
    };
    syncKeepAlive(context.isEnabled("planner"));
    context.onSettingsChanged((settings, previous) => {
      if (settings.modules.planner !== previous.modules.planner) syncKeepAlive(settings.modules.planner);
    });
    chrome.alarms.onAlarm.addListener((alarm) => {
      if (alarm.name !== KEEP_ALIVE_ALARM) return;
      // Periodic keep-alive ping; stop once the module is off.
      if (!context.isEnabled("planner")) void chrome.alarms.clear(KEEP_ALIVE_ALARM);
    });

    console.log("[Planner Exporter] Background service worker initialized");
  },

  onMessage(message, sender) {
    const request = message as PlannerMessage;
    const action: string = request.action;

    if (action.startsWith("plannerSync:")) {
      return handleSyncMessage(request, sender);
    }

    // Progress update from the content script (DOM extraction): update state and
    // badge, but don't answer — the side panel listens for the same message.
    if (action === "extractionProgress") {
      void updateExtractionState({ progress: (request.progress as ExtractionProgress | undefined) ?? null });
      return NOT_HANDLED;
    }

    if (isBackgroundAction(action)) {
      return handleBackgroundAction(action, request, sender.tab?.id);
    }

    // Content-script actions and broadcasts are not for the background.
    return NOT_HANDLED;
  },

  mcp: plannerMcp
};
