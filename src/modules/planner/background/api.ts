/**
 * Graph (Planner Basic), PSS (Planner Premium) and Substrate (To Do) calls
 * made by the Planner background.
 */
import { asObject, errorMessage, first, firstString, rowsOf, type Json } from "../lib/loose.ts";
import { TODO_SUBSTRATE_API, buildToDoTaskPayload, type ToDoTaskInput } from "../lib/todo.ts";
import { sendProgressToTab } from "./state.ts";
import { getFreshToDoToken, resolveTokenInput, type TokenInput } from "./tokens.ts";

export const GRAPH_API = "https://graph.microsoft.com/v1.0";
export const PSS_API = "https://project.microsoft.com/pss/api/v1.0";

const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

// ============================================
// API WRAPPERS
// ============================================

export async function graphFetch(
  endpoint: string,
  token: unknown,
  options: { method?: string; body?: string; headers?: Record<string, string> } = {}
): Promise<Response> {
  const url = endpoint.startsWith("http") ? endpoint : `${GRAPH_API}${endpoint}`;

  return fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${String(token)}`,
      "Content-Type": "application/json",
      ...options.headers
    }
  });
}

// Format a date string to ISO 8601 for Graph API
export function formatDateForGraph(dateStr: unknown): string | null {
  if (!dateStr) return null;
  try {
    // Handle various formats: YYYY-MM-DD, MM/DD/YYYY, etc.
    const d = new Date(dateStr as string);
    if (isNaN(d.getTime())) return null;
    return d.toISOString();
  } catch {
    return null;
  }
}

// Generate a UUID v4 for Graph API checklist item keys
export function generateUUID(): string {
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    const v = c === "x" ? r : (r & 0x3) | 0x8;
    return v.toString(16);
  });
}

/** Splits `msxrm_{dynamicsOrg}_{planId}`. */
export function parseProjectId(projectId: string): { dynamicsOrg?: string; planId?: string } {
  if (!projectId.startsWith("msxrm_")) return {};
  const parts = projectId.substring(6); // Remove 'msxrm_'
  const lastUnderscoreIdx = parts.lastIndexOf("_");
  if (lastUnderscoreIdx <= 0) return {};
  return { dynamicsOrg: parts.substring(0, lastUnderscoreIdx), planId: parts.substring(lastUnderscoreIdx + 1) };
}

// ============================================
// GRAPH API - BASIC PLAN DATA
// ============================================

export async function fetchBasicPlanData(planId: unknown, token: unknown, tabId: number | undefined) {
  console.log("[Background] Fetching basic plan data via Graph API...");

  sendProgressToTab(tabId, { status: "fetching", message: "Fetching plan via Graph API..." });

  // Get plan details
  const planResponse = await graphFetch(`/planner/plans/${String(planId)}`, token);
  if (!planResponse.ok) {
    throw new Error(`Failed to fetch plan: ${planResponse.status}`);
  }
  const plan = (await planResponse.json()) as Json;

  // Get all tasks (with pagination)
  let tasks: Json[] = [];
  let nextLink: string | undefined = `/planner/plans/${String(planId)}/tasks`;
  while (nextLink) {
    const tasksResponse = await graphFetch(nextLink, token);
    if (!tasksResponse.ok) break;
    const tasksData = asObject(await tasksResponse.json());
    tasks = tasks.concat(rowsOf(tasksData));
    nextLink = tasksData["@odata.nextLink"] as string | undefined;
  }

  sendProgressToTab(tabId, {
    status: "extracting",
    message: `Found ${tasks.length} tasks, fetching details...`,
    total: tasks.length,
    current: 0
  });

  // Get buckets
  const bucketsResponse = await graphFetch(`/planner/plans/${String(planId)}/buckets`, token);
  const buckets = rowsOf(await bucketsResponse.json());

  const bucketMap: Record<string, unknown> = {};
  for (const bucket of buckets) {
    bucketMap[String(bucket.id)] = bucket.name;
  }

  // Get task details (includes checklist, description)
  const detailsMap: Record<string, Json> = {};
  for (let i = 0; i < tasks.length; i++) {
    const task = tasks[i];
    try {
      const detailResponse = await graphFetch(`/planner/tasks/${String(task.id)}/details`, token);
      if (detailResponse.ok) {
        detailsMap[String(task.id)] = (await detailResponse.json()) as Json;
      }
    } catch {
      // Skip details that fail
    }

    if (i % 5 === 0) {
      sendProgressToTab(tabId, {
        status: "extracting",
        message: `Fetching task details ${i + 1}/${tasks.length}...`,
        total: tasks.length,
        current: i
      });
    }
  }

  sendProgressToTab(tabId, {
    status: "complete",
    message: `Fetched ${tasks.length} tasks via Graph API`,
    total: tasks.length,
    current: tasks.length
  });

  return {
    plan,
    tasks,
    buckets,
    bucketMap,
    detailsMap,
    source: "graph-api",
    planType: "basic",
    extractionMethod: "graph-api",
    extractedAt: new Date().toISOString()
  };
}

// ============================================
// PSS API - PREMIUM PLAN DATA
// ============================================

export interface ProjectSession {
  baseUrl: string | null;
  sessionCapabilities: unknown;
  project: unknown;
}

// Open a PSS project session - required before making any data calls
export async function openProjectSession(dynamicsOrg: string, planId: string, token: unknown): Promise<ProjectSession> {
  console.log("[Background] Opening project session...");
  console.log("[Background] Dynamics Org:", dynamicsOrg);
  console.log("[Background] Plan ID:", planId);

  const response = await fetch(`${PSS_API}/xrm/openproject`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${String(token)}`,
      Accept: "application/json",
      "Content-Type": "application/json"
    },
    body: JSON.stringify({
      XrmUrl: `https://${dynamicsOrg}`,
      XrmProjectId: planId
    })
  });

  if (!response.ok) {
    const errorText = await response.text();
    console.error("[Background] Failed to open project session:", errorText);
    throw new Error(`Failed to open project: ${response.status} - ${errorText}`);
  }

  // CRITICAL: Get the location header - this is the base URL for all subsequent calls
  const locationUrl = response.headers.get("location");
  console.log("[Background] Session opened. Location URL:", locationUrl);

  const body = asObject(await response.json());

  return {
    baseUrl: locationUrl,
    sessionCapabilities: body.sessionCapabilities,
    project: body.project
  };
}

/** PSS task row (only the fields the export reads). */
interface PssTask extends Json {
  id: string;
  name?: string;
  notes?: string;
  unformattednotes?: string;
  bucketId?: string;
  scheduledStart?: string;
  actualStart?: string;
  start?: string;
  scheduledFinish?: string;
  finish?: string;
  percentComplete?: number;
  priority?: number;
  summary?: boolean;
  scheduledDuration?: number;
  outlineLevel?: number;
  outlineNumber?: string;
  parentId?: string;
  parent?: { id?: string };
  order?: number;
  index?: number;
  milestone?: boolean;
  critical?: boolean;
}

interface AssignmentDetail {
  resourceId: unknown;
  resourceName: string;
  email: string | null;
  jobTitle: string | null;
  percentWorkComplete: number;
}

interface ChecklistDetail {
  id: unknown;
  title: unknown;
  isChecked: unknown;
  order: number;
}

export async function fetchPremiumPlanData(projectId: unknown, token: unknown, tabId: number | undefined) {
  console.log("[Background] Fetching premium plan data via PSS API");
  console.log("[Background] Project ID:", projectId);

  if (!projectId) {
    throw new Error("No PSS project ID provided");
  }

  // Parse project ID: msxrm_{dynamicsOrg}_{planId}
  const { dynamicsOrg, planId } = parseProjectId(String(projectId));

  if (!dynamicsOrg || !planId) {
    throw new Error(`Invalid project ID format: ${String(projectId)}`);
  }

  sendProgressToTab(tabId, { status: "fetching", message: "Opening project session..." });

  // Step 1: Open project session to get the location URL
  const session = await openProjectSession(dynamicsOrg, planId, token);
  const baseUrl = session.baseUrl;

  if (!baseUrl) {
    throw new Error("No location URL returned from openproject");
  }

  sendProgressToTab(tabId, { status: "fetching", message: "Fetching plan data..." });

  console.log("[Background] Using base URL:", baseUrl);

  // Step 2: Fetch all data using the session's location URL
  const authHeaders = {
    Authorization: `Bearer ${String(token)}`,
    Accept: "application/json"
  };
  const get = (path: string): Promise<unknown> =>
    fetch(`${baseUrl}${path}`, { headers: authHeaders }).then((r) => (r.ok ? r.json() : Promise.reject(r.status)));

  const [tasksResult, bucketsResult, resourcesResult, assignmentsResult, checklistsResult, labelsResult] = await Promise.allSettled([
    get("/tasks/"),
    get("/buckets"),
    get("/resources/"),
    get("/assignments/"),
    get("/checklistItems"),
    get("/labels")
  ]);

  // Log results
  console.log("[Background] PSS API results status:", {
    tasks: tasksResult.status,
    buckets: bucketsResult.status,
    resources: resourcesResult.status,
    assignments: assignmentsResult.status,
    checklists: checklistsResult.status,
    labels: labelsResult.status
  });

  if (tasksResult.status === "rejected") {
    console.error("[Background] Tasks fetch failed:", tasksResult.reason);
  }

  // Log the actual response structure to understand the format
  if (tasksResult.status === "fulfilled") {
    console.log("[Background] Tasks response structure:", tasksResult.value);
    console.log("[Background] Tasks response keys:", Object.keys(asObject(tasksResult.value)));
  }

  // Extract successful results - try both .value (OData) and direct array
  const extractData = (result: PromiseSettledResult<unknown>): Json[] => {
    if (result.status !== "fulfilled") return [];
    const data = result.value;
    const rows = rowsOf(data);
    // If it's an object with items
    if (!rows.length && data && typeof data === "object" && !Array.isArray(data)) {
      console.log("[Background] Response data:", data);
    }
    return rows;
  };

  const hasRows = (result: PromiseSettledResult<unknown>) =>
    result.status === "fulfilled" && (Array.isArray(result.value) || Array.isArray(asObject(result.value).value));
  if (!hasRows(tasksResult)) throw new Error("Could not read Planner tasks.");
  const warnings: string[] = [];
  for (const [field, result] of Object.entries({
    buckets: bucketsResult,
    resources: resourcesResult,
    assignments: assignmentsResult,
    checklists: checklistsResult,
    labels: labelsResult
  })) {
    if (!hasRows(result)) warnings.push("Planner could not read " + field + ".");
  }
  const tasks = extractData(tasksResult) as PssTask[];
  const buckets = extractData(bucketsResult);
  const resources = extractData(resourcesResult);
  const assignments = extractData(assignmentsResult);
  const checklists = extractData(checklistsResult);
  const labels = extractData(labelsResult);

  console.log("[Background] PSS API results:", {
    tasks: tasks.length,
    buckets: buckets.length,
    resources: resources.length,
    assignments: assignments.length,
    checklists: checklists.length,
    labels: labels.length
  });

  sendProgressToTab(tabId, {
    status: "extracting",
    message: `Processing ${tasks.length} tasks...`,
    total: tasks.length,
    current: 0
  });

  // Build lookup maps
  const bucketMap: Record<string, unknown> = {};
  buckets.forEach((b) => {
    // PSS API uses 'id' and 'name' directly
    bucketMap[String(b.id)] = b.name;
  });

  // Build full resource map with all details
  const resourceMap: Record<string, unknown> = {};
  const resourceDetailMap: Record<string, { id: unknown; name: unknown; email: unknown; jobTitle: unknown; type: unknown }> = {};
  resources.forEach((r) => {
    resourceMap[String(r.id)] = r.name;
    resourceDetailMap[String(r.id)] = {
      id: r.id,
      name: r.name,
      email: r.userPrincipalName || null,
      jobTitle: r.jobTitle || null,
      type: r.type || null
    };
  });

  // Group assignments by task with full resource details
  const taskAssignments: Record<string, AssignmentDetail[]> = {};
  assignments.forEach((a) => {
    const taskId = String(a.taskId);
    const resourceId = a.resourceId;
    if (!taskAssignments[taskId]) {
      taskAssignments[taskId] = [];
    }
    const resourceDetail = resourceDetailMap[String(resourceId)];
    taskAssignments[taskId].push({
      resourceId: resourceId,
      resourceName: (resourceDetail?.name as string) || "Unknown",
      email: (resourceDetail?.email as string | null) || null,
      jobTitle: (resourceDetail?.jobTitle as string | null) || null,
      percentWorkComplete: (a.percentWorkComplete as number) || 0
    });
  });

  // Group checklists by task
  const taskChecklists: Record<string, ChecklistDetail[]> = {};
  checklists.forEach((c) => {
    const taskId = String(c.taskId);
    if (!taskChecklists[taskId]) {
      taskChecklists[taskId] = [];
    }
    taskChecklists[taskId].push({
      id: c.id,
      title: c.name,
      isChecked: c.completed ?? c.checked ?? null,
      order: (c.order as number) || 0
    });
  });

  // Map priority values
  const mapPriorityLabel = (priority: unknown): string => {
    if (priority === 1) return "Urgent";
    if (priority === 3) return "Important";
    if (priority === 5) return "Medium";
    if (priority === 9) return "Low";
    return "Medium";
  };

  // Enrich tasks with related data
  const enrichedTasks = tasks.map((task) => {
    const taskId = task.id;
    const assignmentDetails = taskAssignments[taskId] || [];

    return {
      id: taskId,
      title: task.name || "Untitled Task",
      description: task.notes || task.unformattednotes || "",
      bucketId: task.bucketId,
      bucketName: bucketMap[String(task.bucketId)] || "",
      startDateTime: task.scheduledStart || task.actualStart || task.start || null,
      dueDateTime: task.scheduledFinish || task.finish || null,
      percentComplete: task.percentComplete || 0,
      priority: task.priority || 5,
      priorityLabel: mapPriorityLabel(task.priority),
      isComplete: (task.percentComplete || 0) >= 100,
      isSummaryTask: task.summary || false,

      // Assignment details with names AND emails
      assignedTo: assignmentDetails.map((a) => a.resourceName),
      assignedToEmails: assignmentDetails.map((a) => a.email).filter(Boolean),
      assignments: assignmentDetails, // Full assignment details

      checklist: (taskChecklists[taskId] || []).sort((a, b) => (a.order || 0) - (b.order || 0)),
      duration: task.scheduledDuration ? `${Math.round(task.scheduledDuration / 3600)} hours` : "",

      // Hierarchy fields
      outlineLevel: task.outlineLevel || 0,
      outlineNumber: task.outlineNumber || "",
      parentId: task.parentId || task.parent?.id || null,
      order: task.order || task.index || 0,

      isMilestone: task.milestone || false,
      isCritical: task.critical || false,
      source: "pss-api",
      // Keep raw data for advanced use
      raw: task
    };
  });

  // Sort tasks by order to maintain hierarchy
  enrichedTasks.sort((a, b) => a.order - b.order);

  sendProgressToTab(tabId, {
    status: "complete",
    message: `Fetched ${enrichedTasks.length} tasks via PSS API`,
    total: enrichedTasks.length,
    current: enrichedTasks.length
  });

  return {
    tasks: enrichedTasks,
    buckets: buckets.map((b) => ({
      id: b.id,
      name: b.name,
      order: b.order
    })),
    resources: resources.map((r) => ({
      id: r.id,
      name: r.name,
      userPrincipalName: r.userPrincipalName,
      jobTitle: r.jobTitle
    })),
    labels: labels.map((l) => ({
      id: l.id,
      name: l.text || l.name,
      color: l.color
    })),
    bucketMap,
    resourceMap,
    source: "pss-api",
    warnings,
    planType: "premium",
    extractionMethod: "pss-api",
    extractedAt: new Date().toISOString()
  };
}

// ============================================
// TO DO API - MICROSOFT TO DO DATA (Substrate API)
// ============================================

// Map To Do status to percentComplete
function mapToDoStatus(status: string): number {
  // Substrate API uses different status values
  const statusMap: Record<string, number> = {
    notStarted: 0,
    NotStarted: 0,
    inProgress: 50,
    InProgress: 50,
    completed: 100,
    Completed: 100,
    waitingOnOthers: 25,
    WaitingOnOthers: 25,
    deferred: 0,
    Deferred: 0
  };
  return statusMap[status] || 0;
}

// Map To Do importance to Planner-style priority
function mapToDoImportance(importance: string): { value: number; label: string } {
  // Substrate API may use different casing
  const normalizedImportance = (importance || "").toLowerCase();
  const importanceMap: Record<string, { value: number; label: string }> = {
    low: { value: 9, label: "Low" },
    normal: { value: 5, label: "Medium" },
    high: { value: 3, label: "High" }
  };
  return importanceMap[normalizedImportance] || { value: 5, label: "Medium" };
}

function substrateHeaders(token: string | undefined, anchorMailbox: string | null): Record<string, string> {
  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    "Content-Type": "application/json",
    Accept: "application/json"
  };
  // Add X-AnchorMailbox if available (critical for Substrate API routing)
  if (anchorMailbox) headers["X-AnchorMailbox"] = anchorMailbox;
  return headers;
}

// Substrate API fetch wrapper with retry logic
// tokenData can be a string (token only) or object { token, anchorMailbox }
export async function substrateFetch(endpoint: string, tokenData: TokenInput, maxRetries = 3): Promise<unknown> {
  const url = endpoint.startsWith("http") ? endpoint : `${TODO_SUBSTRATE_API}${endpoint}`;
  console.log("[Background] Substrate fetch:", url);

  // Handle both string token and token object; if no anchorMailbox, the email in the token is the fallback
  let { token: currentToken, anchorMailbox } = resolveTokenInput(tokenData);
  if (anchorMailbox && !(typeof tokenData === "object" && tokenData?.anchorMailbox)) {
    console.log("[Background] Using email from token as X-AnchorMailbox fallback:", anchorMailbox);
  }
  let lastError: unknown = null;

  for (let attempt = 0; attempt < maxRetries; attempt++) {
    try {
      if (anchorMailbox) console.log("[Background] Using X-AnchorMailbox:", anchorMailbox);
      const response = await fetch(url, { headers: substrateHeaders(currentToken, anchorMailbox) });

      if (response.status === 401) {
        console.log(`[Background] 401 Unauthorized, attempt ${attempt + 1}/${maxRetries}`);

        // Try to get fresh token and headers from storage
        const freshTokenData = await getFreshToDoToken();
        if (freshTokenData && freshTokenData.token && freshTokenData.token !== currentToken) {
          console.log("[Background] Got fresh token from storage, retrying...");
          currentToken = freshTokenData.token;
          if (freshTokenData.anchorMailbox) {
            anchorMailbox = freshTokenData.anchorMailbox;
          }
          // Wait a bit before retrying
          await sleep(500 * (attempt + 1));
          continue;
        }

        // If no fresh token, wait longer and retry (token might be captured soon)
        if (attempt < maxRetries - 1) {
          console.log("[Background] Waiting for token capture...");
          await sleep(1000 * (attempt + 1));
          const newerTokenData = await getFreshToDoToken();
          if (newerTokenData && newerTokenData.token) {
            currentToken = newerTokenData.token;
            if (newerTokenData.anchorMailbox) {
              anchorMailbox = newerTokenData.anchorMailbox;
            }
          }
          continue;
        }
      }

      if (!response.ok) {
        const errorText = await response.text().catch(() => "");
        console.error("[Background] Substrate API error:", response.status, errorText);
        throw new Error(`Substrate API error: ${response.status} ${response.statusText}`);
      }

      return response.json();
    } catch (err) {
      lastError = err;
      if (attempt < maxRetries - 1) {
        console.log(`[Background] Fetch error, retrying: ${errorMessage(err)}`);
        await sleep(1000 * (attempt + 1));
      }
    }
  }

  throw lastError || new Error("Max retries exceeded");
}

const listName = (l: Json): string | undefined => firstString(l, "Name", "DisplayName", "name", "displayName");
const listId = (l: Json): unknown => l.Id || l.id;

/** `{ DateTime }` objects or plain strings, as Substrate returns either. */
function dateValue(value: unknown): unknown {
  return (typeof value === "object" && value !== null ? first(value as Json, "DateTime", "dateTime") : value) || null;
}

// tokenData can be string (token only) or object { token, anchorMailbox }
export async function fetchToDoListData(listIdArg: unknown, listNameArg: unknown, tokenData: TokenInput, tabId: number | undefined) {
  console.log("[Background] Fetching To Do data via Substrate API...");
  console.log("[Background] List ID:", listIdArg);
  console.log("[Background] List Name:", listNameArg);

  sendProgressToTab(tabId, { status: "fetching", message: "Fetching To Do lists..." });

  // Fetch all task folders (lists) from Substrate API
  let lists: Json[] = [];
  let targetList: Json | undefined;

  try {
    const listsData = await substrateFetch("/taskfolders?maxPageSize=200", tokenData);
    // Substrate API uses PascalCase - 'Value' not 'value'
    lists = rowsOf(listsData, "Value", "value");
    console.log("[Background] Found", lists.length, "To Do lists");
    console.log("[Background] Lists structure sample:", lists[0]);
  } catch (err) {
    console.error("[Background] Failed to fetch task folders:", err);
    throw new Error(`Failed to fetch To Do lists: ${errorMessage(err)}`);
  }

  // Find the target list by name first (more reliable from DOM), then by ID
  if (listNameArg) {
    const wanted = String(listNameArg).toLowerCase();
    // Try to find by name (Substrate uses 'Name' with capital N)
    targetList = lists.find((l) => (listName(l) || "").toLowerCase() === wanted);
    console.log("[Background] Found list by name:", targetList ? "Yes" : "No");
  }

  // If not found by name, try by ID
  if (!targetList && listIdArg) {
    // Substrate uses PascalCase - 'Id' (capital I) for the folder ID
    targetList = lists.find((l) => l.Id === listIdArg || l.id === listIdArg);
    console.log("[Background] Found list by ID:", targetList ? "Yes" : "No");
  }

  // If we have a list name but couldn't find it, throw an error
  if (listNameArg && !targetList) {
    console.error("[Background] Could not find list:", listNameArg);
    console.log("[Background] Available lists:", lists.map((l) => l.Name || l.name));
    throw new Error(`List "${String(listNameArg)}" not found. Please navigate to a specific list.`);
  }

  // If no target list found and no name specified, use all lists (fallback)
  const listsToFetch = targetList ? [targetList] : lists;

  if (targetList) {
    const targetName = (targetList.Name || targetList.name) as string;
    console.log("[Background] Fetching only list:", targetName);
    sendProgressToTab(tabId, {
      status: "extracting",
      message: `Fetching tasks from "${targetName}"...`,
      total: 1,
      current: 0
    });
  } else {
    console.log("[Background] No specific list - fetching all", lists.length, "lists");
    sendProgressToTab(tabId, {
      status: "extracting",
      message: `Fetching tasks from ${listsToFetch.length} list(s)...`,
      total: listsToFetch.length,
      current: 0
    });
  }

  let allTasks: Json[] = [];
  const listMap: Record<string, string> = {};

  for (let i = 0; i < listsToFetch.length; i++) {
    const list = listsToFetch[i];
    // Substrate API uses PascalCase - prioritize those
    const folderId = String(listId(list));
    const folderName = listName(list) || "Unknown List";

    listMap[folderId] = folderName;

    sendProgressToTab(tabId, {
      status: "extracting",
      message: `Fetching "${folderName}"...`,
      total: listsToFetch.length,
      current: i
    });

    try {
      // Fetch tasks for this folder from Substrate API
      const tasksData = await substrateFetch(`/taskfolders/${folderId}/tasks?maxPageSize=200`, tokenData);
      // Substrate API uses PascalCase - 'Value' not 'value'
      const listTasks = rowsOf(tasksData, "Value", "value");

      console.log(`[Background] Fetched ${listTasks.length} tasks from "${folderName}"`);
      if (listTasks.length > 0) {
        console.log("[Background] Task structure sample:", listTasks[0]);
      }

      // Enrich tasks with list info
      listTasks.forEach((task) => {
        task._listId = folderId;
        task._listName = folderName;
      });

      allTasks = allTasks.concat(listTasks);
    } catch (err) {
      console.error(`Error fetching tasks for folder ${folderName}:`, err);
    }
  }

  sendProgressToTab(tabId, {
    status: "processing",
    message: `Processing ${allTasks.length} tasks...`,
    total: allTasks.length,
    current: 0
  });

  // Transform tasks to common format
  // Substrate API uses PascalCase property names
  const enrichedTasks = allTasks.map((task) => {
    // Substrate API uses PascalCase - prioritize those
    const taskId = task.Id || task.id;
    const title = firstString(task, "Subject", "Name", "Title", "subject", "name", "title") || "Untitled Task";
    const body = asObject(task.Body || task.body);
    const description = first(body, "Content", "content") || "";
    const status = firstString(task, "Status", "status") || "NotStarted";
    const importance = firstString(task, "Importance", "importance") || "Normal";

    // Dates - Substrate uses DueDate, StartDate (not DueDateTime)
    const startDate = first(task, "StartDate", "StartDateTime", "startDate", "startDateTime");
    const dueDate = first(task, "DueDate", "DueDateTime", "dueDate", "dueDateTime");
    const completedDate = first(task, "CompletedDate", "CompletedDateTime", "completedDate", "completedDateTime");

    const priority = mapToDoImportance(importance);
    const percentComplete = mapToDoStatus(status);

    // Checklist items - Substrate uses Subtasks (not Checklist)
    const checklistItems =
      first(task, "Subtasks", "SubTasks", "Checklist", "ChecklistItems", "subtasks", "checklist", "checklistItems") || [];

    return {
      id: taskId,
      title: title,
      description: description,
      bucketId: task._listId,
      bucketName: task._listName, // Use list name as bucket
      // Dates - Substrate may return DateTime as nested object { DateTime: "..." } or direct string
      startDateTime: dateValue(startDate),
      dueDateTime: dateValue(dueDate),
      completedDateTime: dateValue(completedDate),
      percentComplete: percentComplete,
      priority: priority.value,
      priorityLabel: priority.label,
      isComplete: status.toLowerCase() === "completed",
      status: status,
      importance: importance,

      // To Do has no assignments
      assignedTo: [],
      assignments: [],

      // Checklist items (Subtasks) - Substrate uses Subject and IsCompleted
      checklist: (Array.isArray(checklistItems) ? (checklistItems as Json[]) : []).map((item) => ({
        id: item.Id || item.id,
        title: first(item, "Subject", "DisplayName", "Name", "Title", "subject", "displayName", "name", "title") || "",
        isChecked:
          first(item, "IsCompleted", "IsChecked", "Completed", "Checked", "isCompleted", "isChecked", "completed", "checked") || false
      })),

      // To Do specific fields - Substrate uses PascalCase
      isReminderOn: task.IsReminderOn || task.isReminderOn || false,
      reminderDateTime: first(task, "ReminderDate", "ReminderDateTime", "reminderDateTime") || null,
      hasAttachments: task.HasAttachments || task.hasAttachments || false,
      categories: task.Categories || task.categories || [],

      // Meta - Substrate uses PascalCase
      createdDateTime: first(task, "CreatedDateTime", "DateTimeCreated", "createdDateTime"),
      lastModifiedDateTime: first(task, "LastModifiedDateTime", "DateTimeLastModified", "lastModifiedDateTime"),
      source: "todo-substrate-api",

      // Keep raw data
      raw: task
    };
  });

  sendProgressToTab(tabId, {
    status: "complete",
    message: `Fetched ${enrichedTasks.length} tasks from To Do`,
    total: enrichedTasks.length,
    current: enrichedTasks.length
  });

  // Build return object with list info
  // Substrate API uses PascalCase
  const targetListId = targetList ? listId(targetList) : "all-lists";
  const targetListName = targetList ? listName(targetList) : "All To Do Lists";

  return {
    tasks: enrichedTasks,
    plan: {
      id: targetListId,
      title: targetListName
    },
    // Use lists as "buckets" for compatibility
    buckets: listsToFetch.map((l) => ({
      id: listId(l),
      name: listName(l) || "Unknown",
      isShared: l.IsShared || l.isShared || false,
      isOwner: l.IsOwner !== false && l.isOwner !== false,
      wellknownListName: l.WellknownListName || l.wellknownListName
    })),
    bucketMap: listMap,
    source: "todo-substrate-api",
    serviceType: "todo",
    planType: "todo",
    extractionMethod: "substrate-api",
    extractedAt: new Date().toISOString()
  };
}

/** To Do lists for the import page. */
export function mapToDoLists(lists: Json[]) {
  return lists.map((l) => ({
    id: listId(l),
    name: listName(l) || "Unknown",
    isShared: l.IsShared || l.isShared || false,
    wellknownListName: l.WellknownListName || l.wellknownListName
  }));
}

// ============================================
// TO DO API - CREATE TASKS (Substrate API)
// ============================================

// Create a task in To Do
// tokenData can be string (token only) or object { token, anchorMailbox }
export async function createToDoTask(tokenData: TokenInput, listIdArg: unknown, taskData: ToDoTaskInput): Promise<Json> {
  console.log("[Background] Creating To Do task in list:", listIdArg);

  // Handle both string token and token object; fallback: extract email from token if no anchorMailbox
  const { token, anchorMailbox } = resolveTokenInput(tokenData);
  if (anchorMailbox) console.log("[Background] Using X-AnchorMailbox for createToDoTask:", anchorMailbox);

  const response = await fetch(`${TODO_SUBSTRATE_API}/taskfolders/${String(listIdArg)}/tasks`, {
    method: "POST",
    headers: substrateHeaders(token, anchorMailbox),
    body: JSON.stringify(buildToDoTaskPayload(taskData))
  });

  if (!response.ok) {
    const errorText = await response.text().catch(() => "");
    console.error("[Background] Create task error:", response.status, errorText);
    throw new Error(`Failed to create task: ${response.status} ${response.statusText}`);
  }

  return (await response.json()) as Json;
}

// Add a checklist item (subtask) to a task
// tokenData can be string (token only) or object { token, anchorMailbox }
export async function addToDoChecklistItem(tokenData: TokenInput, taskId: unknown, stepText: unknown, isCompleted: unknown = false): Promise<Json> {
  console.log("[Background] Adding checklist item to task:", taskId);

  const { token, anchorMailbox } = resolveTokenInput(tokenData);

  const response = await fetch(`${TODO_SUBSTRATE_API}/tasks/${String(taskId)}/subtasks`, {
    method: "POST",
    headers: substrateHeaders(token, anchorMailbox),
    body: JSON.stringify({
      Subject: stepText,
      IsCompleted: isCompleted
    })
  });

  if (!response.ok) {
    const errorText = await response.text().catch(() => "");
    console.error("[Background] Add checklist item error:", response.status, errorText);
    throw new Error(`Failed to add checklist item: ${response.status} ${response.statusText}`);
  }

  return (await response.json()) as Json;
}

// Import multiple tasks to To Do
// tokenData can be string (token only) or object { token, anchorMailbox }
export async function importTasksToToDo(tokenData: TokenInput, listIdArg: unknown, tasks: ToDoTaskInput[], tabId: number | undefined) {
  console.log("[Background] Importing", tasks.length, "tasks to To Do list:", listIdArg);

  const results: { success: Array<{ original: ToDoTaskInput; created: Json }>; failed: Array<{ task: ToDoTaskInput; error: string }> } = {
    success: [],
    failed: []
  };

  for (let i = 0; i < tasks.length; i++) {
    const taskData = tasks[i];

    sendProgressToTab(tabId, {
      status: "importing",
      message: `Creating task ${i + 1} of ${tasks.length}...`,
      total: tasks.length,
      current: i
    });

    try {
      // Create the main task
      const createdTask = await createToDoTask(tokenData, listIdArg, taskData);
      const taskId = createdTask.Id || createdTask.id;

      // Add checklist items if any
      if (taskData.checklist && Array.isArray(taskData.checklist)) {
        for (const item of taskData.checklist) {
          const entry = asObject(item);
          const itemText = entry.title || entry.Subject || entry.text || item;
          const isChecked = entry.isChecked || entry.IsCompleted || entry.checked || false;
          try {
            await addToDoChecklistItem(tokenData, taskId, itemText, isChecked);
          } catch (err) {
            console.warn("[Background] Failed to add checklist item:", errorMessage(err));
          }
        }
      }

      results.success.push({
        original: taskData,
        created: createdTask
      });
    } catch (err) {
      console.error("[Background] Failed to create task:", taskData.title, errorMessage(err));
      results.failed.push({
        task: taskData,
        error: errorMessage(err)
      });
    }

    // Small delay to avoid rate limiting
    if (i < tasks.length - 1) {
      await sleep(200);
    }
  }

  sendProgressToTab(tabId, {
    status: "complete",
    message: `Imported ${results.success.length} tasks (${results.failed.length} failed)`,
    total: tasks.length,
    current: tasks.length
  });

  return results;
}
