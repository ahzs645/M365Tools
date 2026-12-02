/**
 * Content Script for Planner Exporter (isolated world, all frames)
 * Supports:
 * - Premium Plans (DOM scraping + PSS API)
 * - Basic Plans (Graph API)
 * - Microsoft To Do (Substrate API)
 *
 * Extraction Modes:
 * - Quick: Fast grid-based extraction (basic task info only)
 * - Detailed: Opens each task panel for full info (checklists, notes, etc.)
 *
 * Injects the page-world scripts (fetchOverride, contextBridge, todoPageApi)
 * and answers `{ module: "planner", action }` envelopes from the side panel,
 * the background and the import page.
 */
import { errorMessage } from "../lib/loose.ts";
import {
  isPlannerMessage,
  plannerMessage,
  type ExtractionProgress,
  type PlannerMessage,
  type PlannerTabContext
} from "../protocol.ts";
import { BasicExtractor, DetailedExtractor, type DomExtractionResult } from "./extractors.ts";

/** What contextBridge.js publishes on `#planner-exporter-bridge` / PLANNER_CONTEXT_UPDATE. */
interface BridgeContext {
  serviceType?: "planner" | "todo" | null;
  token?: string | null;
  planId?: string | null;
  planType?: "premium" | "basic" | null;
  planName?: string | null;
  pssToken?: string | null;
  pssProjectId?: string | null;
  hasPssAccess?: boolean;
  listId?: string | null;
  listName?: string | null;
  [key: string]: unknown;
}

interface BackgroundReply<T> {
  success?: boolean;
  data?: T;
  error?: string;
}

type SendResponse = (response?: unknown) => void;

(function () {
  "use strict";

  // The dedicated Jira export tab uses Planner’s own responses.
  if (new URLSearchParams(location.search).get("plannerJiraExport") === "1") return;

  /** Envelope for the Planner background. */
  function toBackground<T = unknown>(action: Parameters<typeof plannerMessage>[0], payload: Record<string, unknown> = {}): Promise<T> {
    return chrome.runtime.sendMessage(plannerMessage(action, payload)) as Promise<T>;
  }

  // ============================================
  // CONTEXT MONITORING
  // ============================================

  let plannerContext: BridgeContext | null = null;
  let pageReady = false;

  function injectScript(filename: string): Promise<void> {
    return new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = chrome.runtime.getURL(filename);
      script.onload = () => {
        script.remove();
        resolve();
      };
      script.onerror = reject;
      (document.head || document.documentElement).appendChild(script);
    });
  }

  function readBridge(): void {
    const bridge = document.getElementById("planner-exporter-bridge");
    if (bridge) {
      const data = bridge.getAttribute("data-planner-context");
      if (data) {
        try {
          plannerContext = JSON.parse(data) as BridgeContext;
        } catch {
          // Ignore malformed bridge data
        }
      }
    }
  }

  interface PageMessage {
    type?: string;
    data?: BridgeContext;
    token?: string;
    timestamp?: number;
    projectId?: string | null;
    listId?: string | null;
    anchorMailbox?: string | null;
  }

  function startContextMonitor(): void {
    // Check immediately and then every second
    readBridge();
    setInterval(readBridge, 1000);

    window.addEventListener("message", (event: MessageEvent) => {
      const message = (event.data ?? {}) as PageMessage;

      if (message.type === "PLANNER_CONTEXT_UPDATE") {
        plannerContext = message.data ?? null;

        // Store basic plan context to chrome.storage.local for import page access
        if (plannerContext?.planType === "basic" && plannerContext?.planId) {
          chrome.storage.local
            .set({
              plannerBasicPlanId: plannerContext.planId
            })
            .catch(() => {});
        }
      }

      // Graph API token captured - forward to the background
      if (message.type === "PLANNER_TOKEN_CAPTURED") {
        if (plannerContext) plannerContext.token = message.token;

        // Store in the background for centralized access
        toBackground("storeToken", {
          type: "GRAPH",
          token: message.token,
          metadata: { timestamp: message.timestamp }
        }).catch(() => {});
      }

      // PSS API token captured - forward to the background
      if (message.type === "PLANNER_PSS_TOKEN_CAPTURED") {
        if (plannerContext) {
          plannerContext.pssToken = message.token;
          plannerContext.pssProjectId = message.projectId;
          plannerContext.hasPssAccess = !!(message.token && message.projectId);
        }

        // Store in the background for centralized access
        toBackground("storeToken", {
          type: "PSS",
          token: message.token,
          metadata: { projectId: message.projectId, timestamp: message.timestamp }
        }).catch(() => {});
      }

      // To Do API token captured - forward to the background and store in chrome.storage
      if (message.type === "TODO_TOKEN_CAPTURED") {
        if (plannerContext) {
          plannerContext.token = message.token;
          plannerContext.listId = message.listId;
        }

        // Build storage object
        const storageData: Record<string, unknown> = {
          todoSubstrateToken: message.token,
          todoSubstrateTokenTimestamp: message.timestamp || Date.now()
        };

        // Also store X-AnchorMailbox if available (critical for Substrate API)
        if (message.anchorMailbox) {
          storageData.todoAnchorMailbox = message.anchorMailbox;
          console.log("[PlannerExporter] X-AnchorMailbox captured:", message.anchorMailbox);
        }

        // Store directly in chrome.storage for immediate access
        chrome.storage.local
          .set(storageData)
          .then(() => {
            console.log("[PlannerExporter] To Do Substrate token saved to chrome.storage.local");
          })
          .catch((err: unknown) => {
            console.error("[PlannerExporter] Failed to save token to storage:", err);
          });

        // Also store in the background for centralized access
        toBackground("storeToken", {
          type: "TODO",
          token: message.token,
          metadata: {
            listId: message.listId,
            anchorMailbox: message.anchorMailbox,
            timestamp: message.timestamp
          }
        }).catch(() => {});

        console.log("[PlannerExporter] To Do Substrate token received from page");
      }
    });
  }

  function getCurrentContext(): PlannerTabContext {
    return {
      // Service type
      serviceType: plannerContext?.serviceType || "planner",

      // Basic info
      token: plannerContext?.token || null,
      planId: plannerContext?.planId || null,
      planType: plannerContext?.planType || null,
      planName: plannerContext?.planName || null,
      hasPlan: !!plannerContext?.planId,
      hasToken: !!plannerContext?.token,

      // PSS API info (Premium Plans)
      pssToken: plannerContext?.pssToken || null,
      pssProjectId: plannerContext?.pssProjectId || null,
      hasPssAccess: plannerContext?.hasPssAccess || false,

      // To Do info
      listId: plannerContext?.listId || null,
      listName: plannerContext?.listName || null,
      hasList: !!plannerContext?.listId
    };
  }

  function getPlanName(): string {
    if (plannerContext?.planName) return plannerContext.planName;
    const selectors = ["h1", '[role="heading"][aria-level="1"]'];
    for (const sel of selectors) {
      const el = document.querySelector(sel);
      if (el?.textContent?.trim()) return el.textContent.trim();
    }
    return "Unknown Plan";
  }

  // ============================================
  // MAIN EXTRACTION FUNCTION (Hybrid Approach)
  // API calls are delegated to the background service worker
  // ============================================

  type ExtractionData = DomExtractionResult | (Record<string, unknown> & { tasks?: unknown[]; plan?: unknown; extractionMethod?: string });

  async function extractPlan(mode = "quick", onProgress: ((progress: ExtractionProgress) => void) | null = null): Promise<ExtractionData> {
    const context = getCurrentContext();
    console.log("[PlannerExporter] Extraction context:", context);

    // Microsoft To Do - always use Substrate API
    if (context.serviceType === "todo" && context.token) {
      console.log("[PlannerExporter] To Do service - calling the background for Substrate API...");
      console.log("[PlannerExporter] Current list name:", context.listName);

      try {
        if (onProgress) {
          onProgress({ status: "fetching", message: "Fetching via Substrate API..." });
        }

        // Delegate to the background service worker
        // Pass the current list name so we only fetch that list's tasks
        const response = await toBackground<BackgroundReply<ExtractionData>>("fetchToDoList", {
          listId: context.listId,
          listName: context.listName, // Pass the current list name from DOM
          token: context.token
        });

        if (response?.success) {
          console.log("[PlannerExporter] To Do Substrate API extraction successful");
          return response.data as ExtractionData;
        } else {
          throw new Error(response?.error || "To Do Substrate API failed");
        }
      } catch (apiError) {
        console.error("[PlannerExporter] To Do Substrate API failed:", errorMessage(apiError));
        throw apiError; // No DOM fallback for To Do
      }
    }

    // Premium Plan with PSS API access - try API via the background
    if (context.planType === "premium" && context.hasPssAccess) {
      console.log("[PlannerExporter] Premium plan with PSS access - calling the background...");
      console.log("[PlannerExporter] PSS Project ID:", context.pssProjectId);

      try {
        if (onProgress) {
          onProgress({ status: "fetching", message: "Fetching via PSS API..." });
        }

        // Delegate to the background service worker
        const response = await toBackground<BackgroundReply<ExtractionData>>("fetchPremiumPlan", {
          projectId: context.pssProjectId,
          token: context.pssToken
        });

        if (response?.success) {
          console.log("[PlannerExporter] PSS API extraction successful");
          return response.data as ExtractionData;
        } else {
          throw new Error(response?.error || "PSS API failed");
        }
      } catch (apiError) {
        console.warn("[PlannerExporter] PSS API failed, falling back to DOM:", errorMessage(apiError));

        if (onProgress) {
          onProgress({ status: "fallback", message: "API failed, using DOM extraction..." });
        }
      }
    }

    // Basic Plan with Graph API access - via the background
    if (context.planType === "basic" && context.token) {
      console.log("[PlannerExporter] Basic plan with Graph API access - calling the background...");

      try {
        if (onProgress) {
          onProgress({ status: "fetching", message: "Fetching via Graph API..." });
        }

        // Delegate to the background service worker
        const response = await toBackground<BackgroundReply<ExtractionData>>("fetchBasicPlan", {
          planId: context.planId,
          token: context.token
        });

        if (response?.success) {
          console.log("[PlannerExporter] Graph API extraction successful");
          return response.data as ExtractionData;
        } else {
          throw new Error(response?.error || "Graph API failed");
        }
      } catch (apiError) {
        console.warn("[PlannerExporter] Graph API failed, falling back to DOM:", errorMessage(apiError));

        if (onProgress) {
          onProgress({ status: "fallback", message: "API failed, using DOM extraction..." });
        }
      }
    }

    // Fallback: DOM-based extraction (runs in content script)
    console.log("[PlannerExporter] Using DOM extraction, mode:", mode);

    // Notify the background that DOM extraction is starting
    toBackground("domExtractionStarted", {
      method: mode === "detailed" ? "dom-detailed" : "dom-quick"
    }).catch(() => {});

    try {
      let result: DomExtractionResult;
      if (mode === "detailed") {
        result = await DetailedExtractor.extractAllTasksWithDetails({
          scrollToLoad: true,
          onProgress
        });
      } else {
        result = await BasicExtractor.extractAllTasks({
          scrollToLoad: true,
          onProgress
        });
      }

      // Notify the background that DOM extraction completed
      toBackground("domExtractionCompleted", {
        taskCount: result.tasks?.length || 0
      }).catch(() => {});

      return result;
    } catch (error) {
      // Notify the background that DOM extraction failed
      toBackground("domExtractionFailed", {
        error: errorMessage(error)
      }).catch(() => {});

      throw error;
    }
  }

  // ============================================
  // MESSAGE HANDLERS
  // ============================================

  function handleGetContext(sendResponse: SendResponse): boolean {
    // Do a fresh check of the bridge before responding
    const bridge = document.getElementById("planner-exporter-bridge");
    console.log("[PlannerExporter] getContext - bridge element:", bridge ? "found" : "NOT FOUND");

    if (bridge) {
      const data = bridge.getAttribute("data-planner-context");
      console.log("[PlannerExporter] getContext - bridge data:", data ? "has data" : "NO DATA");
      if (data) {
        try {
          plannerContext = JSON.parse(data) as BridgeContext;
          console.log("[PlannerExporter] getContext - parsed context:", plannerContext);
        } catch (e) {
          console.error("[PlannerExporter] getContext - parse error:", e);
        }
      }
    }

    const ctx = getCurrentContext();

    // For To Do service, get the Substrate token from chrome.storage
    if (ctx.serviceType === "todo") {
      chrome.storage.local.get(["todoSubstrateToken", "todoSubstrateTokenTimestamp"], (data) => {
        if (data.todoSubstrateToken) {
          ctx.token = data.todoSubstrateToken as string;
          ctx.hasToken = true;
          ctx.tokenSource = "substrate-storage";
          console.log("[PlannerExporter] getContext - using Substrate token from storage");
        } else {
          console.log("[PlannerExporter] getContext - no Substrate token in storage");
        }
        console.log("[PlannerExporter] getContext - returning:", ctx);
        sendResponse(ctx);
      });
      return true; // Keep channel open for async response
    }

    console.log("[PlannerExporter] getContext - returning:", ctx);
    sendResponse(ctx);
    return true;
  }

  function handleExtractPlan(request: PlannerMessage, sendResponse: SendResponse): boolean {
    const mode = (request.mode as string) || "quick";
    const context = getCurrentContext();

    // Handle To Do service
    if (context.serviceType === "todo") {
      if (!context.token) {
        sendResponse({ success: false, error: "No token detected. Please interact with the page first." });
        return true;
      }
      // For To Do, we don't require a listId - we can fetch all lists
    } else if (!context.planId && context.planType !== "premium") {
      // Try to detect plan anyway for premium
      if (!window.location.pathname.includes("plan")) {
        sendResponse({ success: false, error: "No plan detected. Navigate to a plan first." });
        return true;
      }
    }

    // Send progress updates to the side panel (and the background, for the badge)
    const onProgress = (progress: ExtractionProgress) => {
      toBackground("extractionProgress", { progress }).catch(() => {}); // Ignore errors if the panel is closed
    };

    extractPlan(mode, onProgress)
      .then((data) => {
        const isToDoService = context.serviceType === "todo";
        const exportData = {
          ...data,
          serviceType: context.serviceType || "planner",
          plan:
            data.plan ||
            (isToDoService
              ? { id: context.listId, title: context.listName || "To Do List" }
              : { id: context.planId || context.pssProjectId, title: getPlanName() }),
          planUrl: isToDoService ? undefined : location.origin + location.pathname,
          planName: isToDoService ? context.listName || "To Do List" : getPlanName(),
          planType: isToDoService ? "todo" : context.planType || "premium",
          buckets: data.buckets || [],
          bucketMap: data.bucketMap || {},
          detailsMap: data.detailsMap || {},
          exportedAt: new Date().toISOString()
        };

        chrome.storage.local.set({ plannerExportData: exportData }, () => {
          sendResponse({
            success: true,
            taskCount: (data.tasks as unknown[] | undefined)?.length || 0,
            mode: data.extractionMethod || mode,
            data: exportData
          });
        });
      })
      .catch((error: unknown) => {
        console.error("[PlannerExporter] Export error:", error);
        sendResponse({ success: false, error: errorMessage(error) });
      });

    return true;
  }

  function forwardToPage(promise: Promise<unknown>, sendResponse: SendResponse): boolean {
    promise.then(sendResponse).catch((err: unknown) => sendResponse({ success: false, error: errorMessage(err) }));
    return true;
  }

  chrome.runtime.onMessage.addListener((message: unknown, _sender, sendResponse) => {
    // Only Planner envelopes; other modules' messages are not ours.
    if (!isPlannerMessage(message)) return false;
    const request = message;

    switch (request.action) {
      case "refreshContext":
        // Ask the page context to refresh
        window.postMessage({ type: "PLANNER_EXPORTER_REFRESH" }, "*");
        sendResponse({ success: true });
        return true;

      case "getPageSummary": {
        const bridge = document.getElementById("planner-exporter-bridge");
        const data = bridge?.getAttribute("data-planner-context");
        let page = plannerContext;
        try {
          if (data) page = JSON.parse(data) as BridgeContext;
        } catch { /* The next update will retry. */ }
        if (page?.url && page.url !== location.href) page = null;
        const todo = location.hostname === "to-do.office.com" || page?.serviceType === "todo";
        sendResponse({
          ready: pageReady,
          serviceType: todo ? "todo" : "planner",
          planType: page?.planType ?? null,
          name: (todo ? page?.listName : page?.planName) || null,
          id: (todo ? page?.listId : page?.planId) || null
        });
        return false;
      }
      case "getContext":
        return handleGetContext(sendResponse);

      case "extractPlan":
        return handleExtractPlan(request, sendResponse);

      case "addTask": {
        const context = getCurrentContext();
        if (context.planType === "premium") {
          sendResponse({ success: false, error: "Add task not supported for Premium Plans. Use the UI directly." });
          return true;
        }
        sendResponse({ success: false, error: "Add task requires basic plan with API access." });
        return true;
      }

      case "getBuckets": {
        const buckets: Array<{ id: string; name: string }> = [];
        const headers = document.querySelectorAll('[class*="bucketHeader"], [class*="BucketHeader"]');
        headers.forEach((h, i) => {
          const name = h.textContent?.trim();
          if (name) buckets.push({ id: `bucket-${i}`, name });
        });
        sendResponse({ success: true, buckets });
        return true;
      }

      // ============================================
      // TO DO PAGE API HANDLERS
      // These forward API calls to the page context where CORS doesn't apply
      // ============================================

      case "readToDoTaskPage":
        return forwardToPage(callPageApi("TODO_API_READ_TASK_PAGE", {
          listId: request.listId, offset: request.offset, limit: request.limit
        }), sendResponse);

      case "getToDoListsViaPage":
        return forwardToPage(callPageApi("TODO_API_GET_LISTS", {}), sendResponse);

      case "createToDoTaskViaPage":
        return forwardToPage(
          callPageApi("TODO_API_CREATE_TASK", {
            listId: request.listId,
            taskData: request.taskData
          }),
          sendResponse
        );

      case "addToDoSubtaskViaPage":
        return forwardToPage(
          callPageApi("TODO_API_ADD_SUBTASK", {
            taskId: request.taskId,
            text: request.text,
            isCompleted: request.isCompleted || false
          }),
          sendResponse
        );

      default:
        return false;
    }
  });

  // ============================================
  // PAGE API COMMUNICATION
  // ============================================

  // Store pending page API requests
  const pendingPageApiRequests = new Map<string, { resolve: (result: unknown) => void; reject: (error: Error) => void }>();
  let pageApiRequestId = 0;

  // Listen for responses from the page API
  window.addEventListener("message", (event: MessageEvent) => {
    if (event.source !== window) return;
    const message = event.data as { type?: string; requestId?: string; success?: boolean; data?: unknown; error?: string } | null;
    if (message?.type !== "TODO_API_RESPONSE") return;

    const { requestId, success, data, error } = message;
    const pending = requestId ? pendingPageApiRequests.get(requestId) : undefined;

    if (pending && requestId) {
      pendingPageApiRequests.delete(requestId);
      if (success) {
        pending.resolve({ success: true, data });
      } else {
        pending.reject(new Error(error || "Unknown error"));
      }
    }
  });

  // Call the page API and wait for response
  function callPageApi(type: string, data: Record<string, unknown>, timeout = 30000): Promise<unknown> {
    return new Promise((resolve, reject) => {
      const requestId = `req_${++pageApiRequestId}_${Date.now()}`;

      // Set up timeout
      const timeoutId = setTimeout(() => {
        pendingPageApiRequests.delete(requestId);
        reject(new Error("Page API request timed out"));
      }, timeout);

      // Store the pending request
      pendingPageApiRequests.set(requestId, {
        resolve: (result) => {
          clearTimeout(timeoutId);
          resolve(result);
        },
        reject: (err) => {
          clearTimeout(timeoutId);
          reject(err);
        }
      });

      // Post message to page context
      window.postMessage(
        {
          type: type,
          requestId: requestId,
          ...data
        },
        "*"
      );
    });
  }

  // ============================================
  // INITIALIZATION
  // ============================================

  async function init(): Promise<void> {
    console.log("[PlannerExporter] Init starting...");
    try {
      await injectScript("planner/page/fetchOverride.js");
      console.log("[PlannerExporter] fetchOverride.js injected");
      await injectScript("planner/page/contextBridge.js");
      console.log("[PlannerExporter] contextBridge.js injected");

      // Inject todoPageApi.js for To Do pages
      if (window.location.hostname.includes("to-do.office.com")) {
        await injectScript("planner/page/todoPageApi.js");
        console.log("[PlannerExporter] todoPageApi.js injected for To Do");
      }

      startContextMonitor();
      pageReady = true;
      console.log("[PlannerExporter] Context monitor started");
    } catch (err) {
      console.error("[PlannerExporter] Init error:", err);
    }
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => void init());
  } else {
    void init();
  }
})();
