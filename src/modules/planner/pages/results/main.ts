/**
 * Results page for the Planner module.
 * Displays and exports plan data saved by the Planner content script
 * (`chrome.storage.local.plannerExportData`). Supports both API data (basic
 * plans) and DOM-scraped data (premium plans).
 */
import { byId, downloadFile, emptyState, h } from "../dom.ts";
import type { PlannerBucket, PlannerChecklistItem, PlannerExportData, PlannerExportTask } from "../types.ts";

type TaskStatus = "completed" | "in-progress" | "not-started";
type HierarchyNode = PlannerExportTask & { children: HierarchyNode[] };

// Elements
const planNameEl = byId("plan-name");
const exportDateEl = byId("export-date");
const totalTasksEl = byId("total-tasks");
const completedTasksEl = byId("completed-tasks");
const inProgressTasksEl = byId("in-progress-tasks");
const notStartedTasksEl = byId("not-started-tasks");
const filteredCountEl = byId("filtered-count");
const tasksListEl = byId("tasks-list");
const bucketsListEl = byId("buckets-list");
const filterBucketEl = byId<HTMLSelectElement>("filter-bucket");
const filterStatusEl = byId<HTMLSelectElement>("filter-status");
const searchTasksEl = byId<HTMLInputElement>("search-tasks");
const btnExportJson = byId<HTMLButtonElement>("btn-export-json");
const btnExportJira = byId<HTMLButtonElement>("btn-export-jira");
const btnExportCsv = byId<HTMLButtonElement>("btn-export-csv");
const btnExportText = byId<HTMLButtonElement>("btn-export-text");
const btnViewList = byId<HTMLButtonElement>("btn-view-list");
const btnViewHierarchy = byId<HTMLButtonElement>("btn-view-hierarchy");
const tasksHierarchyEl = byId("tasks-hierarchy");

// State
let exportData: PlannerExportData | null = null;
let filteredTasks: PlannerExportTask[] = [];
let currentView: "list" | "hierarchy" = "list";

/** Export data once loaded; every caller below runs only after a successful load. */
function data(): PlannerExportData {
  return exportData ?? {};
}

function isToDo(): boolean {
  const d = data();
  return d.serviceType === "todo" || d.planType === "todo";
}

// Load data from storage
async function loadData(): Promise<void> {
  const result = await chrome.storage.local.get("plannerExportData");
  exportData = (result.plannerExportData as PlannerExportData | undefined) ?? null;

  if (!exportData) {
    tasksListEl.replaceChildren(emptyState("No export data found. Please export a plan first."));
    return;
  }

  btnExportJira.hidden = isToDo();
  renderData();
}

// Get bucket name for a task (handles both API and DOM data)
function getBucketName(task: PlannerExportTask): string {
  // DOM-scraped data has bucketName directly
  if (task.bucketName) return task.bucketName;
  // API data has bucketId that maps to bucketMap
  const bucketMap = data().bucketMap;
  if (task.bucketId && bucketMap) {
    return bucketMap[task.bucketId] || "Unknown Bucket";
  }
  return "No Bucket";
}

function getDetails(task: PlannerExportTask) {
  return data().detailsMap?.[task.id];
}

function getChecklistItems(task: PlannerExportTask): PlannerChecklistItem[] {
  const details = getDetails(task);
  return details?.checklist ? Object.values(details.checklist) : task.checklist || [];
}

function getDescription(task: PlannerExportTask): string {
  return getDetails(task)?.description || task.description || "";
}

// Render all data
function renderData(): void {
  const d = data();
  // Header info with source indicator
  let sourceLabel = "";
  if (d.source === "dom") {
    sourceLabel = " (DOM)";
  } else if (d.source === "todo-substrate-api") {
    sourceLabel = " (Substrate)";
  }
  let planTypeLabel: string;
  if (isToDo()) {
    planTypeLabel = " [To Do]";
  } else if (d.planType === "premium") {
    planTypeLabel = " [Premium]";
  } else {
    planTypeLabel = " [Basic]";
  }
  planNameEl.textContent = (d.planName || d.plan?.title || "Unknown Plan") + planTypeLabel;
  exportDateEl.textContent = `Exported: ${formatDate(d.exportedAt)}${sourceLabel}`;

  // Stats
  const tasks = d.tasks || [];
  const completed = tasks.filter((t) => getPercentComplete(t) === 100).length;
  const inProgress = tasks.filter((t) => {
    const pct = getPercentComplete(t);
    return pct > 0 && pct < 100;
  }).length;
  const notStarted = tasks.filter((t) => getPercentComplete(t) === 0).length;

  totalTasksEl.textContent = String(tasks.length);
  completedTasksEl.textContent = String(completed);
  inProgressTasksEl.textContent = String(inProgress);
  notStartedTasksEl.textContent = String(notStarted);

  // Build bucket list from tasks if not provided
  let buckets: PlannerBucket[] = d.buckets || [];
  if (buckets.length === 0) {
    // Extract unique buckets from tasks
    const bucketNames = new Set<string>();
    tasks.forEach((t) => {
      const name = getBucketName(t);
      if (name && name !== "No Bucket") bucketNames.add(name);
    });
    buckets = Array.from(bucketNames).map((name, i) => ({ id: `bucket-${i}`, name }));
  }

  // Populate bucket/list filter
  const allOption = h("option", undefined, isToDo() ? "All Lists" : "All Buckets");
  allOption.value = "";
  filterBucketEl.replaceChildren(allOption);
  for (const bucket of buckets) {
    const option = document.createElement("option");
    option.value = bucket.name; // Use name for filtering (works for both types)
    option.textContent = bucket.name;
    filterBucketEl.appendChild(option);
  }

  // Render buckets
  renderBuckets(buckets, tasks);

  // Apply filters and render tasks
  applyFilters();
}

// Get percent complete (handles both formats)
function getPercentComplete(task: PlannerExportTask): number {
  if (typeof task.percentComplete === "number") return task.percentComplete;
  if (typeof task.percentComplete === "string") {
    return parseInt(task.percentComplete.replace("%", ""), 10) || 0;
  }
  return 0;
}

// Render buckets
function renderBuckets(buckets: PlannerBucket[], tasks: PlannerExportTask[]): void {
  if (!buckets.length) {
    bucketsListEl.replaceChildren(emptyState("No buckets found"));
    return;
  }

  bucketsListEl.replaceChildren(
    ...buckets.map((bucket) => {
      const bucketTasks = tasks.filter((t) => getBucketName(t) === bucket.name);
      return h(
        "div",
        "bucket-card",
        h("div", "bucket-name", bucket.name),
        h("div", "bucket-count", `${bucketTasks.length} task${bucketTasks.length !== 1 ? "s" : ""}`)
      );
    })
  );
}

// Apply filters and render tasks
function applyFilters(): void {
  // The original threw here when nothing was loaded, leaving the page as is.
  if (!exportData) return;
  const bucketFilter = filterBucketEl.value;
  const statusFilter = filterStatusEl.value;
  const searchQuery = searchTasksEl.value.toLowerCase().trim();

  let tasks = data().tasks || [];

  // Filter by bucket (using bucket name)
  if (bucketFilter) {
    tasks = tasks.filter((t) => getBucketName(t) === bucketFilter);
  }

  // Filter by status
  if (statusFilter) {
    tasks = tasks.filter((t) => getTaskStatus(t) === statusFilter);
  }

  // Filter by search
  if (searchQuery) {
    tasks = tasks.filter((t) => {
      const title = (t.title || "").toLowerCase();
      const description = (getDetails(t)?.description || "").toLowerCase();
      const bucket = getBucketName(t).toLowerCase();
      return title.includes(searchQuery) || description.includes(searchQuery) || bucket.includes(searchQuery);
    });
  }

  filteredTasks = tasks;
  filteredCountEl.textContent = `(${tasks.length})`;
  renderTasks(tasks);

  // Also render hierarchy if that view is active
  if (currentView === "hierarchy") {
    renderHierarchy(tasks);
  }
}

function metaItem(label: string, value: string): HTMLDivElement {
  return h("div", "task-meta-item", h("strong", undefined, `${label}:`), ` ${value}`);
}

// Render tasks
function renderTasks(tasks: PlannerExportTask[]): void {
  if (!tasks.length) {
    tasksListEl.replaceChildren(emptyState("No tasks match your filters"));
    return;
  }

  const isToDoData = isToDo();

  tasksListEl.replaceChildren(
    ...tasks.map((task) => {
      const status = getTaskStatus(task);
      const statusLabel = getStatusLabel(status);
      const bucketName = getBucketName(task);
      const priorityClass = getPriorityClass(task.priority);
      const pct = getPercentComplete(task);

      // Handle assigned to (both formats)
      let assigned: HTMLDivElement | null = null;
      if (task.assignedTo && Array.isArray(task.assignedTo) && task.assignedTo.length > 0) {
        assigned = metaItem("Assigned", task.assignedTo.join(", "));
      } else if (task.assignments && Object.keys(task.assignments).length > 0) {
        assigned = metaItem("Assigned", `${Object.keys(task.assignments).length} person(s)`);
      }

      // Handle duration (DOM data)
      const duration = task.duration ? metaItem("Duration", task.duration) : null;

      // Handle checklists from both detailsMap (Planner) and directly on task (To Do)
      const checklistItems = getChecklistItems(task);
      const checklist =
        checklistItems.length > 0
          ? h(
              "div",
              "task-checklist",
              h("h4", undefined, `Checklist (${checklistItems.filter((c) => c.isChecked).length}/${checklistItems.length})`),
              ...checklistItems.map((item) =>
                h(
                  "div",
                  `checklist-item ${item.isChecked ? "completed" : ""}`,
                  `${item.isChecked ? "☑" : "☐"} ${item.title || ""}`
                )
              )
            )
          : null;

      // Get description from detailsMap or directly from task
      const description = getDescription(task);

      return h(
        "div",
        "task-card",
        h(
          "div",
          "task-header",
          h("div", "task-title", h("span", `priority-indicator ${priorityClass}`), ` ${task.title || ""}`),
          h("span", `task-status ${status}`, `${statusLabel}${pct > 0 && pct < 100 ? ` (${pct}%)` : ""}`)
        ),
        h(
          "div",
          "task-meta",
          metaItem(isToDoData ? "List" : "Bucket", bucketName),
          task.startDateTime ? metaItem("Start", formatDateSafe(task.startDateTime)) : null,
          task.dueDateTime ? metaItem("Due", formatDateSafe(task.dueDateTime)) : null,
          duration,
          assigned
        ),
        description ? h("div", "task-description", description) : null,
        checklist
      );
    })
  );
}

// Get task status
function getTaskStatus(task: PlannerExportTask): TaskStatus {
  const pct = getPercentComplete(task);
  if (pct === 100) return "completed";
  if (pct > 0) return "in-progress";
  return "not-started";
}

// Get status label
function getStatusLabel(status: TaskStatus): string {
  switch (status) {
    case "completed":
      return "Completed";
    case "in-progress":
      return "In Progress";
    default:
      return "Not Started";
  }
}

// Get priority class
function getPriorityClass(priority: number | undefined): string {
  switch (priority) {
    case 1:
      return "priority-urgent";
    case 3:
      return "priority-important";
    case 9:
      return "priority-low";
    default:
      return "priority-medium";
  }
}

// Get priority label
function getPriorityLabel(priority: number | undefined): string {
  switch (priority) {
    case 1:
      return "Urgent";
    case 3:
      return "Important";
    case 9:
      return "Low";
    default:
      return "Medium";
  }
}

// Format date (handles ISO strings)
function formatDate(isoString: string | undefined): string {
  if (!isoString) return "-";
  const date = new Date(isoString);
  if (isNaN(date.getTime())) return isoString; // Return as-is if invalid
  return date.toLocaleDateString() + " " + date.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
}

// Format date safely (handles both ISO and display formats like "1/15/2025")
function formatDateSafe(dateValue: string | undefined): string {
  if (!dateValue) return "-";
  // If it's already a display format (MM/DD/YYYY), return as-is
  if (typeof dateValue === "string" && dateValue.match(/^\d{1,2}\/\d{1,2}\/\d{2,4}$/)) {
    return dateValue;
  }
  // Otherwise try to parse as date
  const date = new Date(dateValue);
  if (isNaN(date.getTime())) return dateValue;
  return date.toLocaleDateString();
}

// Export to JSON
function exportToJson(): void {
  if (!exportData) return;
  const json = JSON.stringify(prepareExportData(), null, 2);
  downloadFile(json, `planner-export-${getFilename()}.json`, "application/json");
}

function labelName(label: string | { id?: string; name?: string } | null | undefined, labelNames: Map<string | undefined, string | undefined>) {
  return typeof label === "string"
    ? labelNames.get(label) || label
    : label?.name || labelNames.get(label?.id) || label?.id;
}

// Keep the original JSON download compatible and include migration details separately.
function exportForJira(): void {
  if (!exportData) return;
  const d = exportData;
  const transfer = prepareExportData();
  const plan: Record<string, unknown> = transfer.plan;
  plan.url = d.planUrl;
  const out: Record<string, unknown> = transfer;
  out.warnings = d.warnings || [];
  const labelNames = new Map((d.labels || []).map((label) => [label.id, label.name]));
  const sourceTasks = d.tasks || [];
  transfer.tasks.forEach((row, index) => {
    const task = sourceTasks[index];
    const details = d.detailsMap?.[task.id];
    const checklist = details?.checklist
      ? Object.entries(details.checklist).map(([id, item]) => ({ id, ...item }))
      : task.checklist || [];
    const labels = task.labels || task.raw?.labelIds || task.raw?.labels || [];
    Object.assign(row, {
      checklist,
      notes: task.notes,
      labels: (Array.isArray(labels) ? labels : []).map((label) => labelName(label, labelNames)).filter(Boolean),
      customFields: task.customFields || task.raw?.customFields,
      appliedCategories: task.appliedCategories,
      references: details?.references || task.references,
      bucket: task.bucket || row.bucket,
      assignedTo: task.assignedUsers?.length ? task.assignedUsers : row.assignedTo,
      parentId: task.parentId,
      outlineNumber: task.outlineNumber,
      isMilestone: task.isMilestone,
      isCritical: task.isCritical,
      detailsAvailable: task.detailsAvailable
    });
  });
  downloadFile(JSON.stringify(transfer, null, 2), `planner-jira-${getFilename()}.json`, "application/json");
}

// Export to CSV
function exportToCsv(): void {
  if (!exportData) return;
  const tasks = data().tasks || [];
  const headers = [
    "ID",
    "Title",
    "Bucket",
    "Status",
    "Priority",
    "Start Date",
    "Due Date",
    "Duration",
    "Percent Complete",
    "Assigned To",
    "Description"
  ];

  const rows = tasks.map((task) => {
    const bucketName = getBucketName(task);
    const description = getDescription(task);

    // Handle assigned to
    let assignedTo = "";
    if (task.assignedTo && Array.isArray(task.assignedTo)) {
      assignedTo = task.assignedTo.join("; ");
    } else if (task.assignments) {
      assignedTo = `${Object.keys(task.assignments).length} person(s)`;
    }

    return [
      task.id,
      csvEscape(task.title),
      csvEscape(bucketName),
      getStatusLabel(getTaskStatus(task)),
      getPriorityLabel(task.priority),
      task.startDateTime || "",
      task.dueDateTime || "",
      task.duration || "",
      getPercentComplete(task),
      csvEscape(assignedTo),
      csvEscape(description)
    ];
  });

  const csv = [headers, ...rows].map((row) => row.join(",")).join("\n");
  downloadFile(csv, `planner-export-${getFilename()}.csv`, "text/csv");
}

// Export to Text
function exportToText(): void {
  if (!exportData) return;
  const d = exportData;
  const plan = d.plan || {};
  const tasks = d.tasks || [];
  const isToDoData = isToDo();

  let text = isToDoData ? `TO DO EXPORT\n` : `PLANNER EXPORT\n`;
  text += `==============\n\n`;
  text += `${isToDoData ? "List" : "Plan"}: ${plan.title || d.planName || "Unknown"}\n`;

  let typeLabel: string;
  if (isToDoData) {
    typeLabel = "Microsoft To Do";
  } else if (d.planType === "premium") {
    typeLabel = "Premium (Project for the Web)";
  } else {
    typeLabel = "Basic (Standard Planner)";
  }
  text += `Type: ${typeLabel}\n`;
  let sourceLabel: string;
  if (d.source === "dom") {
    sourceLabel = "DOM Scraping";
  } else if (d.source === "todo-substrate-api") {
    sourceLabel = "Substrate API";
  } else {
    sourceLabel = "Graph API";
  }
  text += `Source: ${sourceLabel}\n`;
  text += `Exported: ${formatDate(d.exportedAt)}\n`;
  text += `Total Tasks: ${tasks.length}\n\n`;

  // Group tasks by bucket
  const bucketGroups = new Map<string, PlannerExportTask[]>();
  tasks.forEach((task) => {
    const bucketName = getBucketName(task);
    const group = bucketGroups.get(bucketName);
    if (group) group.push(task);
    else bucketGroups.set(bucketName, [task]);
  });

  for (const [bucketName, bucketTasks] of bucketGroups) {
    text += `\n${"=".repeat(50)}\n`;
    text += `${isToDoData ? "LIST" : "BUCKET"}: ${bucketName}\n`;
    text += `${"=".repeat(50)}\n\n`;

    for (const task of bucketTasks) {
      const description = getDescription(task);
      const status = getStatusLabel(getTaskStatus(task));
      const priority = getPriorityLabel(task.priority);
      const pct = getPercentComplete(task);

      text += `- [${status}${pct > 0 && pct < 100 ? ` ${pct}%` : ""}] ${task.title}\n`;
      text += `  Priority: ${priority}\n`;
      if (task.startDateTime) text += `  Start: ${formatDateSafe(task.startDateTime)}\n`;
      if (task.dueDateTime) text += `  Due: ${formatDateSafe(task.dueDateTime)}\n`;
      if (task.duration) text += `  Duration: ${task.duration}\n`;
      if (task.assignedTo?.length) text += `  Assigned: ${task.assignedTo.join(", ")}\n`;
      if (description) text += `  Description: ${description}\n`;

      // Checklist (from detailsMap or directly on task)
      const checklistItems = getChecklistItems(task);
      if (checklistItems.length > 0) {
        text += `  Checklist:\n`;
        for (const item of checklistItems) {
          text += `    [${item.isChecked ? "x" : " "}] ${item.title}\n`;
        }
      }
      text += "\n";
    }
  }

  downloadFile(text, `planner-export-${getFilename()}.txt`, "text/plain");
}

// Prepare export data
function prepareExportData() {
  const d = data();
  const isToDoData = isToDo();

  const tasks = (d.tasks || []).map((task) => {
    const checklistItems = getChecklistItems(task);

    return {
      id: task.id,
      title: task.title,
      bucket: getBucketName(task),
      list: isToDoData ? getBucketName(task) : null,
      status: getStatusLabel(getTaskStatus(task)),
      percentComplete: getPercentComplete(task),
      priority: getPriorityLabel(task.priority),
      priorityValue: task.priority,
      startDateTime: task.startDateTime,
      dueDateTime: task.dueDateTime,
      duration: task.duration || null,
      assignedTo: task.assignedTo || (task.assignments ? Object.keys(task.assignments) : []),
      description: getDetails(task)?.description || task.description || null,
      checklist: checklistItems.map((c) => ({
        title: c.title,
        isChecked: c.isChecked
      })),
      source: task.source || "api"
    };
  });

  return {
    serviceType: d.serviceType || "planner",
    plan: {
      id: d.plan?.id,
      title: d.plan?.title || d.planName,
      type: d.planType
    },
    buckets: (d.buckets || []).map((b) => ({
      id: b.id,
      name: b.name
    })),
    lists: isToDoData
      ? (d.buckets || []).map((b) => ({
          id: b.id,
          name: b.name
        }))
      : null,
    tasks: tasks,
    exportedAt: d.exportedAt,
    source: d.source,
    summary: {
      totalTasks: tasks.length,
      completed: tasks.filter((t) => t.status === "Completed").length,
      inProgress: tasks.filter((t) => t.status === "In Progress").length,
      notStarted: tasks.filter((t) => t.status === "Not Started").length
    }
  };
}

// CSV escape
function csvEscape(value: unknown): string {
  if (!value) return "";
  const str = String(value);
  if (str.includes(",") || str.includes('"') || str.includes("\n")) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

// Get filename
function getFilename(): string {
  const d = data();
  const planName = (d.planName || d.plan?.title || "plan").replace(/[^a-z0-9]/gi, "-").toLowerCase();
  const date = new Date().toISOString().split("T")[0];
  return `${planName}-${date}`;
}

// Build hierarchy tree from flat task list
function buildHierarchyTree(tasks: PlannerExportTask[]): HierarchyNode[] {
  const taskMap = new Map<string, HierarchyNode>();
  const rootTasks: HierarchyNode[] = [];

  // First pass: create map of all tasks
  tasks.forEach((task) => {
    taskMap.set(task.id, { ...task, children: [] });
  });

  // Second pass: build tree structure
  tasks.forEach((task) => {
    const taskNode = taskMap.get(task.id)!;
    const parent = task.parentId ? taskMap.get(task.parentId) : undefined;
    if (parent) {
      parent.children.push(taskNode);
    } else {
      rootTasks.push(taskNode);
    }
  });

  // Sort children by order
  const sortChildren = (nodes: HierarchyNode[]) => {
    nodes.sort((a, b) => (a.order || 0) - (b.order || 0));
    nodes.forEach((node) => {
      if (node.children.length > 0) {
        sortChildren(node.children);
      }
    });
  };
  sortChildren(rootTasks);

  return rootTasks;
}

// Render hierarchy view
function renderHierarchy(tasks: PlannerExportTask[]): void {
  if (!tasks.length) {
    tasksHierarchyEl.replaceChildren(emptyState("No tasks match your filters"));
    return;
  }

  const tree = buildHierarchyTree(tasks);
  const rows: HTMLElement[] = [];

  function renderNode(node: HierarchyNode, depth = 0): void {
    const status = getTaskStatus(node);
    const statusLabel = getStatusLabel(status);
    const priorityClass = getPriorityClass(node.priority);
    const pct = getPercentComplete(node);
    const indent = depth * 24;
    const hasChildren = node.children && node.children.length > 0;
    const isSummary = node.isSummaryTask;

    // Assigned info
    let assignedText = "";
    if (node.assignedTo && node.assignedTo.length > 0) {
      assignedText = node.assignedTo.slice(0, 2).join(", ");
      if (node.assignedTo.length > 2) assignedText += ` +${node.assignedTo.length - 2}`;
    }

    const item = h(
      "div",
      `hierarchy-item ${isSummary ? "summary-task" : ""}`,
      h(
        "div",
        "hierarchy-row",
        h("span", "hierarchy-toggle", hasChildren ? "▼" : "•"),
        h("span", "hierarchy-number", node.outlineNumber || ""),
        h("span", `priority-indicator ${priorityClass}`),
        h("span", `hierarchy-title ${isSummary ? "bold" : ""}`, node.title || ""),
        h("span", `hierarchy-status ${status}`, `${statusLabel}${pct > 0 && pct < 100 ? ` ${pct}%` : ""}`),
        node.dueDateTime ? h("span", "hierarchy-date", formatDateSafe(node.dueDateTime)) : null,
        assignedText ? h("span", "hierarchy-assigned", assignedText) : null
      )
    );
    item.style.paddingLeft = `${indent}px`;
    rows.push(item);

    if (hasChildren) {
      node.children.forEach((child) => renderNode(child, depth + 1));
    }
  }

  tree.forEach((node) => renderNode(node, 0));
  tasksHierarchyEl.replaceChildren(...rows);
}

// Toggle view
function setView(view: "list" | "hierarchy"): void {
  currentView = view;

  if (view === "list") {
    tasksListEl.classList.remove("hidden");
    tasksHierarchyEl.classList.add("hidden");
    btnViewList.classList.add("active");
    btnViewHierarchy.classList.remove("active");
  } else {
    tasksListEl.classList.add("hidden");
    tasksHierarchyEl.classList.remove("hidden");
    btnViewList.classList.remove("active");
    btnViewHierarchy.classList.add("active");
  }

  // Re-render with current filters
  if (view === "hierarchy") {
    renderHierarchy(filteredTasks);
  }
}

// Event listeners
filterBucketEl.addEventListener("change", applyFilters);
filterStatusEl.addEventListener("change", applyFilters);
searchTasksEl.addEventListener("input", applyFilters);
btnExportJson.addEventListener("click", exportToJson);
btnExportJira.addEventListener("click", exportForJira);
btnExportCsv.addEventListener("click", exportToCsv);
btnExportText.addEventListener("click", exportToText);
btnViewList.addEventListener("click", () => setView("list"));
btnViewHierarchy.addEventListener("click", () => setView("hierarchy"));

// Initialize
void loadData();
