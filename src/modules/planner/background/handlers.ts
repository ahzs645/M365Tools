/**
 * Handlers for the export, To Do and import actions (PLANNER_BACKGROUND_ACTIONS).
 * Replies keep Planner Exporter's `{ success, data | error }` shapes.
 */
import { pageUrl } from "../../../shared/chrome.ts";
import { errorMessage, rowsOf, type Json } from "../lib/loose.ts";
import type { ToDoTaskInput } from "../lib/todo.ts";
import type { PlannerBackgroundAction, PlannerMessage } from "../protocol.ts";
import {
  addToDoChecklistItem,
  createToDoTask,
  fetchBasicPlanData,
  fetchPremiumPlanData,
  fetchToDoListData,
  formatDateForGraph,
  generateUUID,
  graphFetch,
  importTasksToToDo,
  mapToDoLists,
  openProjectSession,
  parseProjectId,
  substrateFetch
} from "./api.ts";
import { getExtractionState, updateExtractionState } from "./state.ts";
import { getAllTokens, getFreshToDoToken, getToken, resolveToDoToken, storeToken } from "./tokens.ts";

type Handler = (request: PlannerMessage, tabId: number | undefined) => unknown;

const fail = (error: unknown) => ({ success: false, error: errorMessage(error) });

function targetTab(request: PlannerMessage, tabId: number | undefined): number | undefined {
  return typeof request.tabId === "number" && request.tabId ? request.tabId : tabId;
}

/** Runs an extraction with the state/badge bookkeeping shared by Graph, PSS and Substrate. */
async function runExtraction(
  label: string,
  fetchData: () => Promise<{ tasks?: unknown[]; plan?: { title?: unknown } }>,
  completeMessage: (data: { tasks?: unknown[]; plan?: { title?: unknown } }) => string
) {
  try {
    const data = await fetchData();
    void updateExtractionState({
      status: "complete",
      completedAt: Date.now(),
      taskCount: data.tasks?.length || 0,
      progress: { status: "complete", message: completeMessage(data) }
    });
    return { success: true, data };
  } catch (err) {
    console.error(`[Background] ${label} error:`, err);
    void updateExtractionState({
      status: "error",
      error: errorMessage(err),
      completedAt: Date.now()
    });
    return fail(err);
  }
}

const handlers: Record<PlannerBackgroundAction, Handler> = {
  // Store token from content script
  async storeToken(request) {
    try {
      await storeToken(request.type, request.token, (request.metadata as Record<string, unknown> | undefined) ?? {});
      return { success: true };
    } catch (err) {
      return fail(err);
    }
  },

  // Get all stored tokens
  async getTokens() {
    try {
      return await getAllTokens();
    } catch (err) {
      return { error: errorMessage(err) };
    }
  },

  // Get sender tab ID
  getTabId(_request, tabId) {
    return { tabId };
  },

  // Get current extraction state
  getExtractionState() {
    return getExtractionState();
  },

  // DOM extraction started (from content script)
  domExtractionStarted(request) {
    void updateExtractionState({
      status: "extracting",
      startedAt: Date.now(),
      error: null,
      method: (request.method as string) || "dom",
      progress: { status: "extracting", message: "DOM extraction in progress..." }
    });
    return { success: true };
  },

  // DOM extraction completed (from content script)
  domExtractionCompleted(request) {
    const taskCount = (request.taskCount as number) || 0;
    void updateExtractionState({
      status: "complete",
      completedAt: Date.now(),
      taskCount,
      progress: { status: "complete", message: `Extracted ${taskCount} tasks` }
    });
    return { success: true };
  },

  // DOM extraction failed (from content script)
  domExtractionFailed(request) {
    void updateExtractionState({
      status: "error",
      error: (request.error as string) ?? null,
      completedAt: Date.now()
    });
    return { success: true };
  },

  // Progress update from the content script (DOM extraction); handled in background.ts
  // because it must not answer (pages listen for it too).
  extractionProgress() {
    return undefined;
  },

  // Fetch basic plan data via Graph API
  fetchBasicPlan(request, tabId) {
    // Update state to extracting
    void updateExtractionState({
      status: "extracting",
      startedAt: Date.now(),
      error: null,
      method: "graph-api",
      progress: { status: "fetching", message: "Starting Graph API extraction..." }
    });
    return runExtraction(
      "fetchBasicPlan",
      () => fetchBasicPlanData(request.planId, request.token, targetTab(request, tabId)),
      (data) => `Extracted ${data.tasks?.length || 0} tasks`
    );
  },

  // Fetch To Do list data via Substrate API
  async fetchToDoList(request, tabId) {
    const { listId, listName } = request;
    // Try to get fresh token from storage if not provided
    if (!request.token) console.log("[Background] No token provided, checking storage...");
    const tokenData = await resolveToDoToken(request.token);
    const token = tokenData?.token;

    if (!token) {
      void updateExtractionState({
        status: "error",
        error: "No token available. Please interact with To Do page first.",
        completedAt: Date.now()
      });
      return {
        success: false,
        error: "No token available. Please interact with the To Do page (scroll, click) to capture authentication."
      };
    }

    // Update state to extracting
    void updateExtractionState({
      status: "extracting",
      startedAt: Date.now(),
      error: null,
      method: "todo-substrate-api",
      progress: { status: "fetching", message: `Fetching "${(listName as string) || "To Do"}" list...` }
    });

    // Pass tokenData (with anchorMailbox) instead of just token
    return runExtraction(
      "fetchToDoList",
      () => fetchToDoListData(listId, listName, tokenData, targetTab(request, tabId)),
      (data) => {
        const listTitle = (data.plan?.title as string) || (listName as string) || "To Do";
        return `Extracted ${data.tasks?.length || 0} tasks from "${listTitle}"`;
      }
    );
  },

  // Create a single To Do task
  async createToDoTask(request) {
    // Get token and headers from storage if not provided
    const tokenData = await resolveToDoToken(request.token, request.anchorMailbox);
    if (!tokenData?.token) return { success: false, error: "No token available" };

    try {
      const createdTask = await createToDoTask(tokenData, request.listId, (request.taskData as ToDoTaskInput) ?? {});
      return { success: true, data: createdTask };
    } catch (err) {
      console.error("[Background] createToDoTask error:", err);
      return fail(err);
    }
  },

  // Add checklist item to a To Do task
  async addToDoChecklistItem(request) {
    const tokenData = await resolveToDoToken(request.token, request.anchorMailbox);
    if (!tokenData?.token) return { success: false, error: "No token available" };

    try {
      const item = await addToDoChecklistItem(tokenData, request.taskId, request.text, request.isCompleted || false);
      return { success: true, data: item };
    } catch (err) {
      console.error("[Background] addToDoChecklistItem error:", err);
      return fail(err);
    }
  },

  // Import multiple tasks to To Do
  async importTasksToToDo(request, tabId) {
    const tokenData = await resolveToDoToken(request.token);
    if (!tokenData?.token) return { success: false, error: "No token available" };

    try {
      const tasks = Array.isArray(request.tasks) ? (request.tasks as ToDoTaskInput[]) : [];
      const results = await importTasksToToDo(tokenData, request.listId, tasks, targetTab(request, tabId));
      return { success: true, data: results };
    } catch (err) {
      console.error("[Background] importTasksToToDo error:", err);
      return fail(err);
    }
  },

  // Fetch premium plan data via PSS API
  fetchPremiumPlan(request, tabId) {
    // Update state to extracting
    void updateExtractionState({
      status: "extracting",
      startedAt: Date.now(),
      error: null,
      method: "pss-api",
      progress: { status: "fetching", message: "Starting PSS API extraction..." }
    });
    return runExtraction(
      "fetchPremiumPlan",
      () => fetchPremiumPlanData(request.projectId, request.token, targetTab(request, tabId)),
      (data) => `Extracted ${data.tasks?.length || 0} tasks`
    );
  },

  // ============================================
  // IMPORT HANDLERS
  // ============================================

  // Get To Do import session (list of task lists)
  async getToDoImportSession() {
    try {
      // Get stored To Do token and headers
      const tokenData = await getFreshToDoToken();

      if (!tokenData || !tokenData.token) {
        // Check if there's an expired token to give better guidance
        const data = await chrome.storage.local.get(["todoSubstrateToken", "todoSubstrateTokenTimestamp"]);
        if (data.todoSubstrateToken) {
          const tokenAge = Math.round((Date.now() - ((data.todoSubstrateTokenTimestamp as number | undefined) || 0)) / 1000 / 60);
          return {
            success: false,
            error: `Token expired (${tokenAge} min old). Please open to-do.office.com, interact with the page (scroll, click a task), then try again.`
          };
        }
        return {
          success: false,
          error: "No token found. Please open to-do.office.com and interact with the page first."
        };
      }

      // Fetch all task folders (lists) - pass full tokenData object for headers
      const listsData = await substrateFetch("/taskfolders?maxPageSize=200", tokenData);
      const lists = rowsOf(listsData, "Value", "value");

      console.log("[Background] getToDoImportSession: Found", lists.length, "lists");

      return {
        success: true,
        data: {
          serviceType: "todo",
          token: tokenData.token,
          anchorMailbox: tokenData.anchorMailbox,
          lists: mapToDoLists(lists),
          todoUrl: "https://to-do.office.com"
        }
      };
    } catch (error) {
      console.error("[Background] getToDoImportSession error:", error);
      // Provide actionable error message
      const message = errorMessage(error);
      if (message.includes("401") || message.includes("Max retries")) {
        return {
          success: false,
          error: "Authentication failed. Please open to-do.office.com, scroll or click on tasks, then try again."
        };
      }
      return { success: false, error: message };
    }
  },

  // Get Planner Basic import session (uses Graph API)
  async getBasicImportSession() {
    try {
      // Get stored Graph token
      const graphTokenData = await getToken("GRAPH");

      if (!graphTokenData?.token) {
        return {
          success: false,
          error: "No Graph API token found. Please navigate to a Basic Plan in Planner first."
        };
      }

      // Get stored basic plan ID
      const storageData = await chrome.storage.local.get(["plannerBasicPlanId"]);
      const planId = storageData.plannerBasicPlanId as string | undefined;

      if (!planId) {
        return {
          success: false,
          error: "No Basic Plan detected. Please open a Basic Plan in Planner and interact with it first."
        };
      }

      const token = graphTokenData.token;

      // Fetch buckets via Graph API
      const bucketsResponse = await graphFetch(`/planner/plans/${planId}/buckets`, token);
      if (!bucketsResponse.ok) {
        const errorText = await bucketsResponse.text().catch(() => "");
        throw new Error(`Failed to fetch buckets: ${bucketsResponse.status} ${errorText}`);
      }
      const buckets = rowsOf(await bucketsResponse.json());

      return {
        success: true,
        data: {
          planId: planId,
          token: token,
          buckets: buckets.map((b) => ({ id: b.id, name: b.name, orderHint: b.orderHint })),
          plannerUrl: "https://tasks.office.com"
        }
      };
    } catch (error) {
      console.error("[Background] getBasicImportSession error:", error);
      return fail(error);
    }
  },

  // Create a bucket in Planner Basic via Graph API
  async createBasicBucket(request) {
    try {
      const payload = {
        name: request.bucketName,
        planId: request.planId,
        orderHint: " !" // Place at end
      };

      const response = await graphFetch(`/planner/buckets`, request.token, {
        method: "POST",
        body: JSON.stringify(payload)
      });

      if (!response.ok) {
        const errorText = await response.text().catch(() => "");
        throw new Error(`Failed to create bucket: ${response.status} ${errorText}`);
      }

      const createdBucket = (await response.json()) as Json;
      console.log("[Background] Created bucket:", createdBucket.name, createdBucket.id);
      return { success: true, data: createdBucket };
    } catch (error) {
      console.error("[Background] createBasicBucket error:", error);
      return fail(error);
    }
  },

  // Create a task in Planner Basic via Graph API
  async createBasicImportTask(request) {
    try {
      const taskData = (request.taskData as Json | undefined) ?? {};
      const payload: Json = {
        planId: request.planId,
        title: taskData.title || "Untitled Task",
        priority: taskData.priority || 5
      };

      if (taskData.bucketId) {
        payload.bucketId = taskData.bucketId;
      }

      if (taskData.dueDateTime) {
        payload.dueDateTime = formatDateForGraph(taskData.dueDateTime);
      }

      if (taskData.startDateTime) {
        payload.startDateTime = formatDateForGraph(taskData.startDateTime);
      }

      // Assignments - Graph API format: { "userId": { "@odata.type": "...", "orderHint": " !" } }
      // Note: assignedTo contains emails, but Graph API needs user IDs
      // For now, we skip assignments since resolving emails to IDs requires additional API calls

      const response = await graphFetch(`/planner/tasks`, request.token, {
        method: "POST",
        body: JSON.stringify(payload)
      });

      if (!response.ok) {
        const errorText = await response.text().catch(() => "");
        throw new Error(`Failed to create task: ${response.status} ${errorText}`);
      }

      return { success: true, data: (await response.json()) as Json };
    } catch (error) {
      console.error("[Background] createBasicImportTask error:", error);
      return fail(error);
    }
  },

  // Update task details (description + checklist) for Planner Basic
  async updateBasicTaskDetails(request) {
    const { taskId, token } = request;
    const details = (request.details as { description?: string; checklistItems?: string[] } | undefined) ?? {};
    try {
      // First, GET the task details to obtain the @odata.etag
      const detailsResponse = await graphFetch(`/planner/tasks/${String(taskId)}/details`, token);
      if (!detailsResponse.ok) {
        throw new Error(`Failed to get task details: ${detailsResponse.status}`);
      }
      const currentDetails = (await detailsResponse.json()) as Json;
      const etag = String(currentDetails["@odata.etag"]);

      // Build the patch payload
      const patchPayload: Json = {};

      if (details.description) {
        patchPayload.description = details.description;
      }

      if (details.checklistItems && details.checklistItems.length > 0) {
        const checklist: Json = {};
        for (const item of details.checklistItems) {
          checklist[generateUUID()] = {
            "@odata.type": "microsoft.graph.plannerChecklistItem",
            title: item,
            isChecked: false
          };
        }
        patchPayload.checklist = checklist;
      }

      // PATCH the task details with If-Match header
      const patchResponse = await graphFetch(`/planner/tasks/${String(taskId)}/details`, token, {
        method: "PATCH",
        headers: {
          "If-Match": etag
        },
        body: JSON.stringify(patchPayload)
      });

      if (!patchResponse.ok && patchResponse.status !== 204) {
        const errorText = await patchResponse.text().catch(() => "");
        throw new Error(`Failed to update task details: ${patchResponse.status} ${errorText}`);
      }

      return { success: true };
    } catch (error) {
      console.error("[Background] updateBasicTaskDetails error:", error);
      return fail(error);
    }
  },

  // Get import session with existing buckets and resources
  async getImportSession() {
    try {
      // Get stored PSS token and project ID
      const pssTokenData = await getToken("PSS");
      // The content script stores the project ID as metadata on the PSS token
      // entry; nothing writes the separate PSS_PROJECT key, so prefer the token's.
      const pssProjectData = pssTokenData?.projectId ? pssTokenData : await getToken("PSS_PROJECT");

      if (!pssTokenData?.token || !pssProjectData?.projectId) {
        return {
          success: false,
          error: "No PSS session found. Please navigate to a Premium Plan first."
        };
      }

      const token = pssTokenData.token;
      const { dynamicsOrg, planId } = parseProjectId(pssProjectData.projectId);

      if (!dynamicsOrg || !planId) {
        return { success: false, error: "Invalid project ID format" };
      }

      // Open project session
      const session = await openProjectSession(dynamicsOrg, planId, token);

      // Fetch existing buckets and resources
      const authHeaders = {
        Authorization: `Bearer ${token}`,
        Accept: "application/json"
      };

      const [bucketsResp, resourcesResp] = await Promise.allSettled([
        fetch(`${session.baseUrl}/buckets`, { headers: authHeaders }).then((r) => (r.ok ? (r.json() as Promise<unknown>) : [])),
        fetch(`${session.baseUrl}/resources/`, { headers: authHeaders }).then((r) => (r.ok ? (r.json() as Promise<unknown>) : []))
      ]);

      const buckets = bucketsResp.status === "fulfilled" ? rowsOf(bucketsResp.value) : [];
      const resources = resourcesResp.status === "fulfilled" ? rowsOf(resourcesResp.value) : [];

      return {
        success: true,
        data: {
          baseUrl: session.baseUrl,
          token: token,
          buckets: buckets.map((b) => ({ id: b.id, name: b.name })),
          resources: resources.map((r) => ({
            id: r.id,
            name: r.name,
            userPrincipalName: r.userPrincipalName
          })),
          plannerUrl: `https://tasks.office.com` // Generic URL
        }
      };
    } catch (error) {
      console.error("[Background] getImportSession error:", error);
      return fail(error);
    }
  },

  // Create a bucket for import (PSS API for Premium plans)
  async createImportBucket(request) {
    try {
      const response = await pssWrite(`${String(request.baseUrl)}/buckets`, "POST", request.token, { name: request.bucketName });
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Failed to create bucket: ${response.status} - ${errorText}`);
      }

      const createdBucket = (await response.json()) as Json;
      console.log("[Background] Created bucket (PSS):", createdBucket.name, createdBucket.id);
      return { success: true, data: createdBucket };
    } catch (error) {
      console.error("[Background] createImportBucket error:", error);
      return fail(error);
    }
  },

  // Create a task for import
  async createImportTask(request) {
    try {
      const response = await pssWrite(`${String(request.baseUrl)}/tasks/`, "POST", request.token, request.taskData);
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Failed to create task: ${response.status} - ${errorText}`);
      }

      return { success: true, data: (await response.json()) as Json };
    } catch (error) {
      console.error("[Background] createImportTask error:", error);
      return fail(error);
    }
  },

  // Set task parent (for hierarchy)
  async setTaskParent(request) {
    try {
      const response = await pssWrite(`${String(request.baseUrl)}/tasks(${String(request.taskId)})`, "PATCH", request.token, {
        parentId: request.parentId
      });
      if (!response.ok && response.status !== 204) {
        const errorText = await response.text();
        throw new Error(`Failed to set parent: ${response.status} - ${errorText}`);
      }

      return { success: true };
    } catch (error) {
      console.error("[Background] setTaskParent error:", error);
      return fail(error);
    }
  },

  // Create checklist item for import
  async createImportChecklist(request) {
    try {
      const response = await pssWrite(`${String(request.baseUrl)}/tasks(${String(request.taskId)})/checklistItems`, "POST", request.token, {
        name: request.name,
        completed: false
      });
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Failed to create checklist: ${response.status} - ${errorText}`);
      }

      return { success: true, data: (await response.json()) as Json };
    } catch (error) {
      console.error("[Background] createImportChecklist error:", error);
      return fail(error);
    }
  },

  // Open results page
  async openResults() {
    await chrome.tabs.create({ url: pageUrl("planner", "results") });
    return { success: true };
  },

  // Download file
  async downloadFile(request) {
    const content = String(request.content ?? "");
    const mimeType = String(request.mimeType || "application/octet-stream");
    // Service workers have no URL.createObjectURL; a data: URL carries the same bytes.
    const url =
      typeof URL.createObjectURL === "function"
        ? URL.createObjectURL(new Blob([content], { type: mimeType }))
        : `data:${mimeType};base64,${utf8ToBase64(content)}`;

    const downloadId = await chrome.downloads.download({
      url: url,
      filename: request.filename as string | undefined,
      saveAs: true
    });
    if (url.startsWith("blob:")) URL.revokeObjectURL(url);
    return { success: true, downloadId };
  }
};

function pssWrite(url: string, method: "POST" | "PATCH", token: unknown, body: unknown): Promise<Response> {
  return fetch(url, {
    method,
    headers: {
      Authorization: `Bearer ${String(token)}`,
      "Content-Type": "application/json",
      Accept: "application/json"
    },
    body: JSON.stringify(body)
  });
}

function utf8ToBase64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(binary);
}

export function handleBackgroundAction(action: PlannerBackgroundAction, request: PlannerMessage, tabId: number | undefined): unknown {
  return handlers[action](request, tabId);
}
