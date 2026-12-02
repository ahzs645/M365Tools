/**
 * To Do Page API for Planner Exporter
 * This script runs in the page context where CORS doesn't apply
 * It makes Substrate API calls using the captured token and returns results via postMessage
 *
 * Page world; injected by the Planner content script on to-do.office.com.
 */
import { readCollection } from "../lib/readCollection.ts";
import { pageGlobals as w } from "../lib/pageGlobals.ts";
import type { Json } from "../lib/loose.ts";
import { TODO_SUBSTRATE_API, buildToDoTaskPayload, type ToDoTaskInput } from "../lib/todo.ts";

interface PageApiRequest {
  type?: string;
  requestId?: string;
  listId?: string;
  taskData?: ToDoTaskInput;
  taskId?: string;
  offset?: number;
  limit?: number;
  text?: string;
  isCompleted?: boolean;
}

// Only handle specific request types (NOT responses)
const validRequestTypes = ["TODO_API_GET_LISTS", "TODO_API_GET_TASKS", "TODO_API_READ_TASK_PAGE", "TODO_API_CREATE_TASK", "TODO_API_ADD_SUBTASK"];

// Listen for API requests from content script
window.addEventListener("message", async (event: MessageEvent) => {
  if (event.source !== window) return;

  const request = (event.data || {}) as PageApiRequest;
  const { type, requestId } = request;

  if (!type || !validRequestTypes.includes(type)) return;

  console.log("[ToDoPageApi] Received request:", type, requestId);

  try {
    let result: unknown;

    switch (type) {
      case "TODO_API_GET_LISTS":
        result = await getLists();
        break;

      case "TODO_API_GET_TASKS":
        result = await getTasksForList(request.listId);
        break;

      case "TODO_API_READ_TASK_PAGE": {
        if (!request.listId || [".", ".."].includes(request.listId)) throw new Error("Choose a To Do list first.");
        const endpoint = TODO_SUBSTRATE_API + "/taskfolders/" + encodeURIComponent(request.listId) + "/tasks?maxPageSize=200";
        result = await readCollection(endpoint, url => fetch(url, { headers: getAuthHeaders(), redirect: "error" }),
          request.offset, request.limit);
        break;
      }
      case "TODO_API_CREATE_TASK":
        result = await createTask(request.listId, request.taskData ?? {});
        break;

      case "TODO_API_ADD_SUBTASK":
        result = await addSubtask(request.taskId, request.text, request.isCompleted);
        break;

      default:
        throw new Error(`Unknown request type: ${type}`);
    }

    // Send success response
    window.postMessage(
      {
        type: "TODO_API_RESPONSE",
        requestId: requestId,
        success: true,
        data: result
      },
      "*"
    );
  } catch (error) {
    console.error("[ToDoPageApi] Error:", error);

    // Send error response
    window.postMessage(
      {
        type: "TODO_API_RESPONSE",
        requestId: requestId,
        success: false,
        error: error instanceof Error ? error.message : String(error)
      },
      "*"
    );
  }
});

// Get current token and headers
function getAuthHeaders(): Record<string, string> {
  const token = w.__todoToken;
  const anchorMailbox = w.__todoAnchorMailbox;

  if (!token) {
    throw new Error("No token available. Please scroll or click on the page to capture authentication.");
  }

  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    "Content-Type": "application/json",
    Accept: "application/json"
  };

  if (anchorMailbox) {
    headers["X-AnchorMailbox"] = anchorMailbox;
  }

  return headers;
}

function rows(data: unknown): Json[] {
  const body = (data || {}) as { Value?: Json[]; value?: Json[] };
  return body.Value || body.value || [];
}

// Fetch all task lists
async function getLists() {
  console.log("[ToDoPageApi] Fetching task lists...");

  const { rows: lists } = await readCollection(TODO_SUBSTRATE_API + "/taskfolders?maxPageSize=200",
    url => fetch(url, { headers: getAuthHeaders(), redirect: "error" }));

  console.log("[ToDoPageApi] Found", lists.length, "lists");

  return lists.map((l) => ({
    id: l.Id || l.id,
    name: l.Name || l.DisplayName || l.name || l.displayName || "Unknown",
    isShared: l.IsShared || l.isShared || false,
    wellknownListName: l.WellknownListName || l.wellknownListName
  }));
}

// Fetch tasks for a specific list
async function getTasksForList(listId: string | undefined) {
  console.log("[ToDoPageApi] Fetching tasks for list:", listId);

  const response = await fetch(`${TODO_SUBSTRATE_API}/taskfolders/${listId}/tasks?maxPageSize=200`, {
    headers: getAuthHeaders()
  });

  if (!response.ok) {
    const errorText = await response.text().catch(() => "");
    throw new Error(`Failed to fetch tasks: ${response.status} ${errorText}`);
  }

  return rows(await response.json());
}

// Create a task
async function createTask(listId: string | undefined, taskData: ToDoTaskInput) {
  console.log("[ToDoPageApi] Creating task in list:", listId);

  const response = await fetch(`${TODO_SUBSTRATE_API}/taskfolders/${listId}/tasks`, {
    method: "POST",
    headers: getAuthHeaders(),
    body: JSON.stringify(buildToDoTaskPayload(taskData))
  });

  if (!response.ok) {
    const errorText = await response.text().catch(() => "");
    throw new Error(`Failed to create task: ${response.status} ${errorText}`);
  }

  return (await response.json()) as unknown;
}

// Add a subtask (checklist item)
async function addSubtask(taskId: string | undefined, text: string | undefined, isCompleted = false) {
  console.log("[ToDoPageApi] Adding subtask to task:", taskId);

  const response = await fetch(`${TODO_SUBSTRATE_API}/tasks/${taskId}/subtasks`, {
    method: "POST",
    headers: getAuthHeaders(),
    body: JSON.stringify({
      Subject: text,
      IsCompleted: isCompleted
    })
  });

  if (!response.ok) {
    const errorText = await response.text().catch(() => "");
    throw new Error(`Failed to add subtask: ${response.status} ${errorText}`);
  }

  return (await response.json()) as unknown;
}

console.log("[ToDoPageApi] Page API initialized");
