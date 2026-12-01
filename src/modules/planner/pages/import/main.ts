/**
 * Import page for the Planner module.
 * Handles CSV upload, parsing, preview, and task creation in Planner Premium
 * (PSS, via the background), Planner Basic (Graph, via the background) or
 * Microsoft To Do (Substrate, via the To Do tab's content script).
 */
import { sendToBackground } from "../../../../shared/chrome.ts";
import { plannerMessage, type PlannerAction } from "../../protocol.ts";
import { byId, downloadFile, h } from "../dom.ts";
import type {
  BasicImportSession,
  PlannerBucket,
  PlannerResponse,
  PremiumImportSession,
  ToDoCreatedTask,
  ToDoList
} from "../types.ts";
import {
  CSV_TEMPLATE_BASIC,
  CSV_TEMPLATE_PLANNER,
  CSV_TEMPLATE_TODO,
  mapBasicPriorityToValue,
  mapPriorityToValue,
  parseCSV,
  type ImportServiceType,
  type ParsedImportTask
} from "./csv.ts";

type ImportSession = PremiumImportSession & BasicImportSession & { serviceType?: "todo"; lists?: ToDoList[] };
type FailedItem = { task: ParsedImportTask; error: string };
type LogType = "info" | "success" | "error";
type TreeNode = ParsedImportTask & { children: TreeNode[] };

const CREATE_NEW_BUCKET = "__create_new__";

// Elements
const stepUpload = byId("step-upload");
const stepPreview = byId("step-preview");
const stepProgress = byId("step-progress");
const stepResults = byId("step-results");

const uploadZone = byId("upload-zone");
const fileInput = byId<HTMLInputElement>("file-input");
const btnBrowse = byId<HTMLButtonElement>("btn-browse");
const btnDownloadTemplate = byId<HTMLButtonElement>("btn-download-template");
const btnDownloadBasicTemplate = byId<HTMLButtonElement>("btn-download-basic-template");
const btnDownloadToDoTemplate = byId<HTMLButtonElement>("btn-download-todo-template");

const validationErrors = byId("validation-errors");
const errorList = byId("error-list");
const bucketMapList = byId("bucket-map-list");
const previewTableHead = document.querySelector<HTMLTableRowElement>("#preview-table thead tr")!;
const previewBody = byId("preview-body");
const previewTree = byId("preview-tree");
const btnViewTable = byId<HTMLButtonElement>("btn-view-table");
const btnViewTree = byId<HTMLButtonElement>("btn-view-tree");
const previewTableView = byId("preview-table-view");
const previewTreeView = byId("preview-tree-view");
const btnBackUpload = byId<HTMLButtonElement>("btn-back-upload");
const btnStartImport = byId<HTMLButtonElement>("btn-start-import");

const progressFill = byId("progress-fill");
const progressCurrent = byId("progress-current");
const progressTotal = byId("progress-total");
const progressLog = byId("progress-log");
const btnCancelImport = byId<HTMLButtonElement>("btn-cancel-import");

const resultSuccess = byId("result-success");
const resultFailed = byId("result-failed");
const resultSkipped = byId("result-skipped");
const failedTasks = byId("failed-tasks");
const failedList = byId("failed-list");
const btnImportAnother = byId<HTMLButtonElement>("btn-import-another");
const btnViewDestination = byId<HTMLButtonElement>("btn-view-destination");

// Service selection elements
const serviceStatusEl = byId("service-status");
const headerSubtitle = byId("header-subtitle");
const uploadInfoPlanner = byId("upload-info-planner");
const uploadInfoBasic = byId("upload-info-basic");
const uploadInfoToDo = byId("upload-info-todo");
const bucketMappingSection = byId("bucket-mapping");
const listSelectionSection = byId("list-selection");
const todoListSelect = byId<HTMLSelectElement>("todo-list-select");
const btnRefreshConnection = byId<HTMLButtonElement>("btn-refresh-connection");

// State
let parsedTasks: ParsedImportTask[] = [];
let existingBuckets: PlannerBucket[] = [];
let existingResources: NonNullable<PremiumImportSession["resources"]> = [];
let bucketMapping: Record<string, string | null> = {}; // CSV bucket name -> existing bucket ID or null
let importSession: ImportSession | null = null;
let importCancelled = false;
let destinationUrl = "";
let serviceType: ImportServiceType = "planner";
let todoLists: ToDoList[] = []; // Available To Do lists
let selectedListId: string | null = null; // Selected To Do list for import
let todoTabId: number | null = null; // ID of the active To Do tab for page API calls

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

/** Sends an envelope to the Planner background; responses keep the original `{ success, data, error }` shape. */
function sendToPlanner<T>(action: PlannerAction, payload: Record<string, unknown> = {}): Promise<PlannerResponse<T>> {
  return sendToBackground<PlannerResponse<T>>(plannerMessage(action, payload));
}

// --- Service status (built with DOM nodes; no HTML from data) ---

function link(href: string, text: string): HTMLAnchorElement {
  const a = h("a", undefined, text);
  a.href = href;
  a.target = "_blank";
  return a;
}

function setStatus(className: "info" | "success" | "error", ...content: Array<Node | string>): void {
  serviceStatusEl.replaceChildren(...content);
  serviceStatusEl.className = `service-status ${className}`;
}

const br = () => h("br");
const strong = (text: string) => h("strong", undefined, text);

function setListPlaceholder(text: string): void {
  const option = h("option", undefined, text);
  option.value = "";
  todoListSelect.replaceChildren(option);
}

// --- Init ---

setupEventListeners();
void fetchExistingData();

function setupEventListeners(): void {
  // Service selection
  document.querySelectorAll<HTMLInputElement>('input[name="service-type"]').forEach((radio) => {
    radio.addEventListener("change", handleServiceChange);
  });

  // Refresh connection button
  btnRefreshConnection.addEventListener("click", () => {
    void fetchExistingData();
  });

  // Double-click to clear state and show guidance
  btnRefreshConnection.addEventListener("dblclick", async () => {
    if (serviceType === "todo") {
      todoTabId = null;
      todoLists = [];
      await chrome.storage.local.remove(["todoSubstrateToken", "todoSubstrateTokenTimestamp"]);
      setStatus(
        "info",
        "Connection reset. Please:",
        br(),
        "1. Open ",
        link("https://to-do.office.com", "to-do.office.com"),
        " in a tab",
        br(),
        "2. Scroll or click on a task",
        br(),
        "3. Click Refresh Connection"
      );
      setListPlaceholder("Select a list...");
    } else if (serviceType === "plannerbasic") {
      await chrome.storage.local.remove(["plannerGraphToken", "plannerBasicPlanId"]);
      setStatus(
        "info",
        "Connection reset. Please:",
        br(),
        "1. Open a Basic Plan in ",
        link("https://tasks.office.com", "Planner"),
        br(),
        "2. Click on a task or interact with the plan",
        br(),
        "3. Click Refresh Connection"
      );
    }
  });

  // Upload zone
  btnBrowse.addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", handleFileSelect);
  uploadZone.addEventListener("dragover", handleDragOver);
  uploadZone.addEventListener("dragleave", handleDragLeave);
  uploadZone.addEventListener("drop", handleDrop);
  btnDownloadTemplate.addEventListener("click", () => downloadTemplate("planner"));
  btnDownloadBasicTemplate.addEventListener("click", () => downloadTemplate("plannerbasic"));
  btnDownloadToDoTemplate.addEventListener("click", () => downloadTemplate("todo"));

  // To Do list selection
  todoListSelect.addEventListener("change", () => {
    selectedListId = todoListSelect.value;
    updateImportButton();
  });

  // Preview
  btnViewTable.addEventListener("click", () => setPreviewView("table"));
  btnViewTree.addEventListener("click", () => setPreviewView("tree"));
  btnBackUpload.addEventListener("click", () => showStep("upload"));
  btnStartImport.addEventListener("click", () => void startImport());

  // Progress
  btnCancelImport.addEventListener("click", () => {
    importCancelled = true;
  });

  // Results
  btnImportAnother.addEventListener("click", resetImport);
  btnViewDestination.addEventListener("click", () => {
    if (destinationUrl) window.open(destinationUrl, "_blank");
  });
}

// Handle service type change
function handleServiceChange(e: Event): void {
  serviceType = (e.target as HTMLInputElement).value as ImportServiceType;
  console.log("[Import] Service type changed to:", serviceType);

  // Hide all upload info sections first
  uploadInfoPlanner.classList.add("hidden");
  uploadInfoBasic.classList.add("hidden");
  uploadInfoToDo.classList.add("hidden");

  // Update UI based on service type
  if (serviceType === "todo") {
    uploadInfoToDo.classList.remove("hidden");
    headerSubtitle.textContent = "Create tasks in Microsoft To Do from a CSV file";
  } else if (serviceType === "plannerbasic") {
    uploadInfoBasic.classList.remove("hidden");
    headerSubtitle.textContent = "Create tasks in Microsoft Planner (Basic) from a CSV file";
  } else {
    uploadInfoPlanner.classList.remove("hidden");
    headerSubtitle.textContent = "Create tasks in Microsoft Planner from a CSV file";
  }

  // Fetch the appropriate session data
  void fetchExistingData();
}

// Find an active To Do tab for page API calls
async function findToDoTab(): Promise<chrome.tabs.Tab | null> {
  try {
    const tabs = await chrome.tabs.query({ url: "*://to-do.office.com/*" });
    if (tabs.length > 0) {
      todoTabId = tabs[0].id ?? null;
      console.log("[Import] Found To Do tab:", todoTabId);
      return tabs[0];
    }
  } catch (e) {
    console.error("[Import] Error finding To Do tab:", e);
  }
  return null;
}


/**
 * Sends a message to the To Do tab's content script (for page API calls).
 * Uses chrome.tabs.sendMessage directly (not sendToTab) so that, as in the
 * original, a missing receiver rejects and triggers the retry, and long page
 * API calls are not cut off by a timeout.
 */
async function sendToDoPageMessage<T>(action: PlannerAction, data: Record<string, unknown> = {}): Promise<PlannerResponse<T> | undefined> {
  if (!todoTabId) {
    const tab = await findToDoTab();
    if (!tab) {
      throw new Error("No To Do tab open. Please open to-do.office.com in a tab first.");
    }
  }

  try {
    return (await chrome.tabs.sendMessage(todoTabId!, plannerMessage(action, data))) as PlannerResponse<T> | undefined;
  } catch {
    // Tab might have been closed, try to find a new one
    todoTabId = null;
    const tab = await findToDoTab();
    if (!tab) {
      throw new Error("To Do tab not found. Please open to-do.office.com and try again.");
    }
    return (await chrome.tabs.sendMessage(todoTabId!, plannerMessage(action, data))) as PlannerResponse<T> | undefined;
  }
}

async function fetchExistingData(): Promise<void> {
  setStatus("info", "Connecting...");

  try {
    if (serviceType === "todo") {
      // First, find a To Do tab
      const tab = await findToDoTab();
      if (!tab) {
        setStatus(
          "error",
          strong("Not connected:"),
          " Please open ",
          link("https://to-do.office.com", "to-do.office.com"),
          " in a tab and interact with the page (scroll, click) first."
        );
        return;
      }

      // Use the page API to get lists (bypasses CORS issues)
      try {
        const response = await sendToDoPageMessage<ToDoList[]>("getToDoListsViaPage");

        if (response && response.success) {
          todoLists = response.data || [];
          destinationUrl = "https://to-do.office.com";
          importSession = { serviceType: "todo", lists: todoLists };

          // Populate list dropdown
          setListPlaceholder("Select a list...");
          todoLists.forEach((list) => {
            const option = document.createElement("option");
            option.value = list.id;
            option.textContent = list.name ?? "";
            if (list.wellknownListName === "defaultList") {
              option.textContent += " (Default)";
            }
            todoListSelect.appendChild(option);
          });

          console.log("[Import] To Do session initialized via page API:", {
            lists: todoLists.length
          });

          setStatus("success", `Connected to To Do (${todoLists.length} lists available)`);
        } else {
          const errorMsg = response?.error || "Failed to get lists";
          console.error("[Import] Page API error:", errorMsg);
          setStatus(
            "error",
            strong("Error:"),
            ` ${errorMsg}. Please interact with the To Do page (scroll, click a task) first.`
          );
        }
      } catch (pageApiError) {
        console.error("[Import] Page API failed:", pageApiError);
        setStatus("error", strong("Error:"), ` ${errorMessage(pageApiError)}`);
      }
    } else if (serviceType === "plannerbasic") {
      // Fetch Planner Basic session via the background (uses Graph API)
      const response = await sendToPlanner<BasicImportSession>("getBasicImportSession");
      if (response.success && response.data) {
        importSession = response.data;
        existingBuckets = response.data.buckets || [];
        destinationUrl = response.data.plannerUrl || "https://tasks.office.com";

        console.log("[Import] Planner Basic session initialized:", {
          planId: importSession.planId,
          buckets: existingBuckets.length
        });

        setStatus("success", `Connected to Planner Basic (${existingBuckets.length} buckets)`);
      } else {
        console.error("[Import] Failed to get Planner Basic session:", response.error);
        setStatus(
          "error",
          strong("Error:"),
          ` ${response.error || "Failed to connect to Planner"}. Please navigate to a Basic Plan first.`
        );
      }
    } else {
      // Fetch Planner Premium session via the background
      const response = await sendToPlanner<PremiumImportSession>("getImportSession");
      if (response.success && response.data) {
        importSession = response.data;
        existingBuckets = response.data.buckets || [];
        existingResources = response.data.resources || [];
        destinationUrl = response.data.plannerUrl || "https://tasks.office.com";

        console.log("[Import] Planner session initialized:", {
          baseUrl: importSession.baseUrl,
          buckets: existingBuckets.length,
          resources: existingResources.length
        });

        setStatus("success", `Connected to Planner (${existingBuckets.length} buckets)`);
      } else {
        console.error("[Import] Failed to get Planner session:", response.error);
        setStatus("error", strong("Error:"), ` ${response.error || "Failed to connect to Planner"}`);
      }
    }
  } catch (error) {
    console.error("[Import] Error fetching session:", error);
    setStatus("error", strong("Error:"), " Failed to connect. Please refresh the page.");
  }
}

// --- Upload ---

function handleDragOver(e: DragEvent): void {
  e.preventDefault();
  uploadZone.classList.add("dragover");
}

function handleDragLeave(e: DragEvent): void {
  e.preventDefault();
  uploadZone.classList.remove("dragover");
}

function handleDrop(e: DragEvent): void {
  e.preventDefault();
  uploadZone.classList.remove("dragover");
  const file = e.dataTransfer?.files[0];
  if (file && file.name.endsWith(".csv")) {
    processFile(file);
  } else {
    showError("Please drop a CSV file.");
  }
}

function handleFileSelect(): void {
  const file = fileInput.files?.[0];
  if (file) {
    processFile(file);
  }
}

function processFile(file: File): void {
  const reader = new FileReader();
  reader.onload = () => {
    handleCSV(String(reader.result ?? ""));
  };
  reader.onerror = () => {
    showError("Failed to read file.");
  };
  reader.readAsText(file);
}

function handleCSV(csvText: string): void {
  const result = parseCSV(csvText, serviceType);
  if (!result.ok) {
    showError(result.error);
    return;
  }

  parsedTasks = result.tasks;

  if (result.errors.length > 0) {
    showValidationErrors(result.errors);
  } else {
    validationErrors.classList.add("hidden");
  }

  showPreview();
}

function showValidationErrors(errors: string[]): void {
  errorList.replaceChildren(...errors.map((e) => h("li", undefined, e)));
  validationErrors.classList.remove("hidden");
}

// --- Preview ---

function showPreview(): void {
  showStep("preview");

  // Stats - different for To Do (no subtasks)
  const rootTasks = parsedTasks.filter((t) => !t.parentOutline);
  const subtasks = parsedTasks.filter((t) => t.parentOutline);
  const checklistCount = parsedTasks.reduce((sum, t) => sum + t.checklistItems.length, 0);

  const isFlat = serviceType === "todo" || serviceType === "plannerbasic";
  byId("stat-total").textContent = String(parsedTasks.length);
  byId("stat-root").textContent = String(isFlat ? parsedTasks.length : rootTasks.length);
  byId("stat-subtasks").textContent = isFlat ? "N/A" : String(subtasks.length);
  byId("stat-checklists").textContent = String(checklistCount);

  // Show appropriate mapping/selection section based on service type
  if (serviceType === "todo") {
    bucketMappingSection.classList.add("hidden");
    listSelectionSection.classList.remove("hidden");
    // Hide tree view for To Do (no hierarchy)
    btnViewTree.style.display = "none";
  } else if (serviceType === "plannerbasic") {
    bucketMappingSection.classList.remove("hidden");
    listSelectionSection.classList.add("hidden");
    // No tree view for basic (flat tasks)
    btnViewTree.style.display = "none";
    renderBucketMapping([...new Set(parsedTasks.map((t) => t.bucket).filter(Boolean))]);
  } else {
    bucketMappingSection.classList.remove("hidden");
    listSelectionSection.classList.add("hidden");
    btnViewTree.style.display = "";
    renderBucketMapping([...new Set(parsedTasks.map((t) => t.bucket).filter(Boolean))]);
  }

  // Preview table
  renderPreviewTable();
  if (serviceType !== "todo" && serviceType !== "plannerbasic") {
    renderPreviewTree();
  }

  // Enable import button if no critical errors
  updateImportButton();
}

function renderBucketMapping(csvBuckets: string[]): void {
  if (csvBuckets.length === 0) {
    bucketMappingSection.classList.add("hidden");
    return;
  }

  bucketMappingSection.classList.remove("hidden");

  bucketMapList.replaceChildren(
    ...csvBuckets.map((csvBucket) => {
      // Try to find matching existing bucket
      const match = existingBuckets.find((b) => b.name.toLowerCase() === csvBucket.toLowerCase());
      const matchId = match ? match.id : "";

      const select = h("select", "mapping-select");
      select.dataset.csvBucket = csvBucket;
      const skip = h("option", undefined, "-- Skip (no bucket) --");
      skip.value = "";
      const create = h("option", undefined, `+ Create "${csvBucket}"`);
      create.value = CREATE_NEW_BUCKET;
      select.append(skip, create);
      for (const b of existingBuckets) {
        const option = h("option", undefined, b.name);
        option.value = b.id;
        if (b.id === matchId) option.selected = true;
        select.append(option);
      }
      select.addEventListener("change", () => {
        updateBucketMapping();
        updateImportButton();
      });

      return h(
        "div",
        "mapping-row",
        h("span", "mapping-csv-bucket", csvBucket),
        h("span", "mapping-arrow", "→"),
        select
      );
    })
  );

  updateBucketMapping();
}

function updateBucketMapping(): void {
  bucketMapping = {};
  bucketMapList.querySelectorAll<HTMLSelectElement>(".mapping-select").forEach((select) => {
    const csvBucket = select.dataset.csvBucket ?? "";
    bucketMapping[csvBucket] = select.value || null;
  });
}

function headerCells(labels: string[]): HTMLTableCellElement[] {
  return labels.map((label) => h("th", undefined, label));
}

function countLabel(count: number, singular: string): string {
  return count > 0 ? `${count} ${singular}${count > 1 ? "s" : ""}` : "-";
}

function renderPreviewTable(): void {
  // Update table headers based on service type
  if (serviceType === "todo") {
    previewTableHead.replaceChildren(...headerCells(["#", "Title", "Priority", "Due Date", "Checklist"]));
  } else if (serviceType === "plannerbasic") {
    previewTableHead.replaceChildren(
      ...headerCells(["#", "Title", "Bucket", "Priority", "Due Date", "Assigned", "Checklist"])
    );
  } else {
    previewTableHead.replaceChildren(
      ...headerCells(["Outline", "Title", "Bucket", "Priority", "Due Date", "Assigned", "Checklist"])
    );
  }

  previewBody.replaceChildren(
    ...parsedTasks.map((task, index) => {
      const priority = h("td", undefined, h("span", `priority ${task.priority}`, task.priority));
      const due = h("td", undefined, task.dueDate || "-");
      const assigned = h("td", undefined, countLabel(task.assignedTo.length, "person"));
      const checklist = h("td", undefined, countLabel(task.checklistItems.length, "item"));

      if (serviceType === "todo") {
        return h("tr", undefined, h("td", "outline", String(index + 1)), h("td", undefined, task.title), priority, due, checklist);
      }
      if (serviceType === "plannerbasic") {
        return h(
          "tr",
          undefined,
          h("td", "outline", String(index + 1)),
          h("td", undefined, task.title),
          h("td", undefined, task.bucket),
          priority,
          due,
          assigned,
          checklist
        );
      }
      const title = h("td", undefined, task.title);
      title.style.paddingLeft = `${task.depth * 16}px`;
      return h(
        "tr",
        undefined,
        h("td", "outline", task.outlineNumber),
        title,
        h("td", undefined, task.bucket),
        priority,
        due,
        assigned,
        checklist
      );
    })
  );
}

function renderPreviewTree(): void {
  previewTree.replaceChildren(...buildTree(parsedTasks).map((node) => renderTreeNode(node)));
}

function buildTree(tasks: ParsedImportTask[]): TreeNode[] {
  const taskMap = new Map<string, TreeNode>();
  const roots: TreeNode[] = [];

  tasks.forEach((task) => {
    taskMap.set(task.outlineNumber, { ...task, children: [] });
  });

  tasks.forEach((task) => {
    const node = taskMap.get(task.outlineNumber)!;
    const parent = task.parentOutline ? taskMap.get(task.parentOutline) : undefined;
    if (parent) {
      parent.children.push(node);
    } else {
      roots.push(node);
    }
  });

  return roots;
}

function renderTreeNode(node: TreeNode): HTMLDivElement {
  const hasChildren = node.children && node.children.length > 0;
  return h(
    "div",
    "tree-node",
    h(
      "div",
      "tree-node-content",
      h("span", "tree-toggle", hasChildren ? "▼" : "•"),
      h("span", "tree-outline", node.outlineNumber),
      h("span", `tree-title ${hasChildren ? "summary" : ""}`, node.title)
    ),
    hasChildren ? h("div", "tree-children", ...node.children.map((child) => renderTreeNode(child))) : null
  );
}

function setPreviewView(view: "table" | "tree"): void {
  if (view === "table") {
    previewTableView.classList.remove("hidden");
    previewTreeView.classList.add("hidden");
    btnViewTable.classList.add("active");
    btnViewTree.classList.remove("active");
  } else {
    previewTableView.classList.add("hidden");
    previewTreeView.classList.remove("hidden");
    btnViewTable.classList.remove("active");
    btnViewTree.classList.add("active");
  }
}

function updateImportButton(): void {
  const hasErrors = !validationErrors.classList.contains("hidden");

  if (serviceType === "todo") {
    // For To Do, we just need lists loaded and one selected (page API handles auth)
    const hasLists = todoLists && todoLists.length > 0;
    const hasListSelected = !!selectedListId && selectedListId.length > 0;
    btnStartImport.disabled = hasErrors || !hasLists || !hasListSelected || parsedTasks.length === 0;
  } else if (serviceType === "plannerbasic") {
    const hasSession = !!(importSession && importSession.planId && importSession.token);
    btnStartImport.disabled = hasErrors || !hasSession || parsedTasks.length === 0;
  } else {
    const hasSession = !!(importSession && importSession.baseUrl);
    btnStartImport.disabled = hasErrors || !hasSession || parsedTasks.length === 0;
  }
}

// --- Import ---

const delay = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

function setProgress(index: number, total: number): void {
  progressCurrent.textContent = String(index + 1);
  progressFill.style.width = `${((index + 1) / total) * 100}%`;
}

async function startImport(): Promise<void> {
  showStep("progress");
  importCancelled = false;

  const total = parsedTasks.length;
  const failedItems: FailedItem[] = [];
  const taskIdMap: Record<string, string> = {}; // outlineNumber -> created task ID

  progressTotal.textContent = String(total);
  progressLog.replaceChildren();

  if (serviceType === "todo") {
    // To Do import - simpler flat structure
    await startToDoImport(total, failedItems);
  } else if (serviceType === "plannerbasic") {
    // Planner Basic import - flat structure with buckets via Graph API
    await startBasicImport(total, failedItems);
  } else {
    // Planner Premium import - with hierarchy
    await startPlannerImport(total, failedItems, taskIdMap);
  }
}

// To Do import - simpler flat structure
// Uses page API (via content script) to bypass CORS restrictions
async function startToDoImport(total: number, failedItems: FailedItem[]): Promise<void> {
  let created = 0;
  let failed = 0;

  // Ensure we have a To Do tab
  if (!todoTabId) {
    const tab = await findToDoTab();
    if (!tab) {
      addLogEntry("Error: No To Do tab open. Please open to-do.office.com first.", "error");
      showResults(0, total, 0, parsedTasks.map((t) => ({ task: t, error: "No To Do tab open" })));
      return;
    }
  }

  for (let i = 0; i < parsedTasks.length; i++) {
    if (importCancelled) {
      addLogEntry("Import cancelled by user", "info");
      break;
    }

    const task = parsedTasks[i];
    setProgress(i, total);

    try {
      // Create task in To Do via page API
      const response = await sendToDoPageMessage<ToDoCreatedTask>("createToDoTaskViaPage", {
        listId: selectedListId,
        taskData: {
          title: task.title,
          priority: task.priority, // High, Normal, Low
          dueDate: task.dueDate || null,
          startDate: task.startDate || null,
          notes: task.description || ""
        }
      });

      if (response && response.success && response.data) {
        const createdTask = response.data;
        const taskId = createdTask.Id || createdTask.id;
        addLogEntry(`Created: ${task.title}`, "success");

        // Add checklist items (subtasks in To Do) via page API
        if (task.checklistItems.length > 0) {
          for (const item of task.checklistItems) {
            try {
              await sendToDoPageMessage("addToDoSubtaskViaPage", {
                taskId: taskId,
                text: item,
                isCompleted: false
              });
            } catch (err) {
              console.warn("[Import] Failed to add checklist item:", errorMessage(err));
            }
          }
          addLogEntry(`  Added ${task.checklistItems.length} checklist items`, "info");
        }

        created++;
      } else {
        throw new Error(response?.error || "Unknown error");
      }
    } catch (error) {
      console.error("[Import] Error creating To Do task:", error);
      addLogEntry(`Failed: ${task.title} - ${errorMessage(error)}`, "error");
      failedItems.push({ task, error: errorMessage(error) });
      failed++;
    }

    // Small delay to avoid rate limiting
    if (i < parsedTasks.length - 1) {
      await delay(200);
    }
  }

  showResults(created, failed, 0, failedItems);
}

/** Creates buckets mapped to "Create new"; on failure the mapping becomes null (no bucket). */
async function createMappedBuckets(create: (bucketName: string) => Promise<PlannerResponse<PlannerBucket>>): Promise<void> {
  const bucketsToCreate: string[] = [];
  for (const [csvBucket, mappingValue] of Object.entries(bucketMapping)) {
    if (mappingValue === CREATE_NEW_BUCKET) {
      bucketsToCreate.push(csvBucket);
    }
  }

  if (bucketsToCreate.length === 0) return;
  addLogEntry(`Creating ${bucketsToCreate.length} new bucket(s)...`, "info");

  for (const bucketName of bucketsToCreate) {
    try {
      const response = await create(bucketName);

      if (response.success && response.data) {
        // Update the bucket mapping with the new bucket ID
        bucketMapping[bucketName] = response.data.id;
        // Also add to existingBuckets for reference
        existingBuckets.push({ id: response.data.id, name: response.data.name });
        addLogEntry(`Created bucket: ${bucketName}`, "success");
      } else {
        throw new Error(response.error || "Failed to create bucket");
      }
    } catch (error) {
      console.error("[Import] Error creating bucket:", error);
      addLogEntry(`Failed to create bucket "${bucketName}": ${errorMessage(error)}`, "error");
      // Set mapping to null so tasks go without bucket
      bucketMapping[bucketName] = null;
    }
  }
}

// Planner Basic import - flat structure with buckets via Graph API
async function startBasicImport(total: number, failedItems: FailedItem[]): Promise<void> {
  let created = 0;
  let failed = 0;
  const session = importSession ?? {};

  // First, create any new buckets that are needed
  await createMappedBuckets((bucketName) =>
    sendToPlanner<PlannerBucket>("createBasicBucket", {
      planId: session.planId,
      token: session.token,
      bucketName: bucketName
    })
  );

  for (let i = 0; i < parsedTasks.length; i++) {
    if (importCancelled) {
      addLogEntry("Import cancelled by user", "info");
      break;
    }

    const task = parsedTasks[i];
    setProgress(i, total);

    try {
      // Get bucket ID from mapping
      const bucketId = task.bucket ? bucketMapping[task.bucket] : null;

      // Create task via Graph API
      const response = await sendToPlanner<{ id: string }>("createBasicImportTask", {
        planId: session.planId,
        token: session.token,
        taskData: {
          title: task.title,
          bucketId: bucketId,
          priority: mapBasicPriorityToValue(task.priority),
          startDateTime: task.startDate || null,
          dueDateTime: task.dueDate || null,
          assignedTo: task.assignedTo || []
        }
      });

      if (response.success && response.data) {
        const createdTask = response.data;
        addLogEntry(`Created: ${task.title}`, "success");

        // Update task details (description + checklist) if needed
        if (task.description || task.checklistItems.length > 0) {
          try {
            await sendToPlanner("updateBasicTaskDetails", {
              taskId: createdTask.id,
              token: session.token,
              details: {
                description: task.description || "",
                checklistItems: task.checklistItems
              }
            });
            if (task.checklistItems.length > 0) {
              addLogEntry(`  Added ${task.checklistItems.length} checklist items`, "info");
            }
          } catch (detailErr) {
            console.warn("[Import] Failed to update task details:", errorMessage(detailErr));
            addLogEntry(`  Warning: Could not set details for ${task.title}`, "info");
          }
        }

        created++;
      } else {
        throw new Error(response.error || "Unknown error");
      }
    } catch (error) {
      console.error("[Import] Error creating basic task:", error);
      addLogEntry(`Failed: ${task.title} - ${errorMessage(error)}`, "error");
      failedItems.push({ task, error: errorMessage(error) });
      failed++;
    }

    // Small delay to avoid rate limiting
    if (i < parsedTasks.length - 1) {
      await delay(300);
    }
  }

  showResults(created, failed, 0, failedItems);
}

// Planner Premium import - with hierarchy
async function startPlannerImport(total: number, failedItems: FailedItem[], taskIdMap: Record<string, string>): Promise<void> {
  let created = 0;
  let failed = 0;
  const skipped = 0;
  const session = importSession ?? {};

  // First, create any new buckets that are needed
  await createMappedBuckets((bucketName) =>
    sendToPlanner<PlannerBucket>("createImportBucket", {
      bucketName: bucketName,
      baseUrl: session.baseUrl,
      token: session.token
    })
  );

  for (let i = 0; i < parsedTasks.length; i++) {
    if (importCancelled) {
      addLogEntry("Import cancelled by user", "info");
      break;
    }

    const task = parsedTasks[i];
    setProgress(i, total);

    try {
      // Get bucket ID from mapping
      const bucketId = task.bucket ? bucketMapping[task.bucket] : null;

      // Get parent task ID if this is a subtask
      const parentId = task.parentOutline ? taskIdMap[task.parentOutline] : null;

      // Create task
      const response = await sendToPlanner<{ id: string }>("createImportTask", {
        taskData: {
          name: task.title,
          bucketId: bucketId,
          priority: mapPriorityToValue(task.priority),
          scheduledStart: task.startDate || null,
          scheduledFinish: task.dueDate || null,
          notes: task.description || ""
        },
        baseUrl: session.baseUrl,
        token: session.token
      });

      if (response.success && response.data) {
        const createdTask = response.data;
        taskIdMap[task.outlineNumber] = createdTask.id;
        addLogEntry(`Created: ${task.title}`, "success");

        // Set parent if subtask
        if (parentId) {
          await sendToPlanner("setTaskParent", {
            taskId: createdTask.id,
            parentId: parentId,
            baseUrl: session.baseUrl,
            token: session.token
          });
        }

        // Create checklist items
        if (task.checklistItems.length > 0) {
          for (const item of task.checklistItems) {
            await sendToPlanner("createImportChecklist", {
              taskId: createdTask.id,
              name: item,
              baseUrl: session.baseUrl,
              token: session.token
            });
          }
          addLogEntry(`  Added ${task.checklistItems.length} checklist items`, "info");
        }

        created++;
      } else {
        throw new Error(response.error || "Unknown error");
      }
    } catch (error) {
      console.error("[Import] Error creating task:", error);
      addLogEntry(`Failed: ${task.title} - ${errorMessage(error)}`, "error");
      failedItems.push({ task, error: errorMessage(error) });
      failed++;
    }
  }

  showResults(created, failed, skipped, failedItems);
}

function addLogEntry(message: string, type: LogType = "info"): void {
  const entry = document.createElement("div");
  entry.className = `log-entry ${type}`;
  entry.textContent = message;
  progressLog.appendChild(entry);
  progressLog.scrollTop = progressLog.scrollHeight;
}

function showResults(created: number, failed: number, skipped: number, failedItems: FailedItem[]): void {
  showStep("results");

  resultSuccess.textContent = String(created);
  resultFailed.textContent = String(failed);
  resultSkipped.textContent = String(skipped);

  // Update button text based on service type
  btnViewDestination.textContent = serviceType === "todo" ? "View in To Do" : "View in Planner";

  if (failedItems.length > 0) {
    failedTasks.classList.remove("hidden");
    failedList.replaceChildren(
      ...failedItems.map((item) =>
        h("li", undefined, h("div", "task-title", item.task.title), h("div", "task-error", item.error))
      )
    );
  } else {
    failedTasks.classList.add("hidden");
  }
}

function showStep(step: "upload" | "preview" | "progress" | "results"): void {
  stepUpload.classList.add("hidden");
  stepPreview.classList.add("hidden");
  stepProgress.classList.add("hidden");
  stepResults.classList.add("hidden");

  switch (step) {
    case "upload":
      stepUpload.classList.remove("hidden");
      break;
    case "preview":
      stepPreview.classList.remove("hidden");
      break;
    case "progress":
      stepProgress.classList.remove("hidden");
      break;
    case "results":
      stepResults.classList.remove("hidden");
      break;
  }
}

function resetImport(): void {
  parsedTasks = [];
  bucketMapping = {};
  selectedListId = null;
  fileInput.value = "";
  todoListSelect.value = "";
  showStep("upload");
}

function showError(message: string): void {
  alert(message); // Simple error display, can be improved
}

function downloadTemplate(type: ImportServiceType): void {
  if (type === "todo") {
    downloadFile(CSV_TEMPLATE_TODO, "todo-import-template.csv", "text/csv");
  } else if (type === "plannerbasic") {
    downloadFile(CSV_TEMPLATE_BASIC, "planner-basic-import-template.csv", "text/csv");
  } else {
    downloadFile(CSV_TEMPLATE_PLANNER, "planner-import-template.csv", "text/csv");
  }
}
