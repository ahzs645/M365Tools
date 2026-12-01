/**
 * Planner side-panel tools (was the Planner Exporter popup): Export, Add task,
 * Import workspace, Jira sync workspace, Leadership view, Review a Jira export
 * and the results viewer.
 *
 * The popup read the page context once when it opened; here it is refreshed
 * when a tool opens, when the active tab changes, and polled only while the
 * Export or Add task tool is shown.
 */
import "./panel.css";

import { formatError } from "../../../core/errors.ts";
import { isModuleMessage } from "../../../core/messages.ts";
import type { PanelContext, PanelModule, PanelTool } from "../../../sidepanel/types.ts";
import { mountPopupReview } from "../sync/popupReview.ts";
import {
  PREMIUM_PLAN_URL,
  plannerMessage,
  type ExtractionProgress,
  type ExtractionState,
  type PlannerTabContext
} from "../protocol.ts";

const TOOL = {
  export: "planner-export",
  addTask: "planner-add-task",
  import: "planner-import",
  jiraSync: "planner-jira-sync",
  leadership: "planner-leadership",
  jiraReview: "planner-jira-review",
  results: "planner-results"
} as const;

const CONTEXT_TOOLS: string[] = [TOOL.export, TOOL.addTask];
const PREMIUM_TOOLS: string[] = [TOOL.jiraSync, TOOL.leadership, TOOL.jiraReview];
const POLL_MS = 5000;
/** Detailed extraction opens every task; allow it plenty of time. */
const EXTRACT_TIMEOUT_MS = 60 * 60 * 1000;

const svg = (body: string) =>
  `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">${body}</svg>`;

const ICONS = {
  export: svg('<path d="M12 3v12"/><path d="m7 10 5 5 5-5"/><path d="M5 21h14"/>'),
  addTask: svg('<rect x="4" y="4" width="16" height="16" rx="2"/><path d="M12 8v8"/><path d="M8 12h8"/>'),
  import: svg('<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/><path d="M12 18v-6"/><path d="m9 15 3-3 3 3"/>'),
  jiraSync: svg('<path d="M4 12a8 8 0 0 1 14-5.3"/><path d="M18 3v4h-4"/><path d="M20 12a8 8 0 0 1-14 5.3"/><path d="M6 21v-4h4"/>'),
  leadership: svg('<path d="M4 20V10"/><path d="M10 20V4"/><path d="M16 20v-7"/><path d="M22 20H2"/>'),
  jiraReview: svg('<path d="M9 5H7a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2"/><rect x="9" y="3" width="6" height="4" rx="1"/><path d="m9 14 2 2 4-4"/>'),
  results: svg('<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18"/><path d="M9 10v10"/>')
};

const tools: PanelTool[] = [
  {
    id: TOOL.export,
    title: "Export",
    subtitle: "Extract the current plan or To Do list.",
    icon: ICONS.export,
    searchTerms: "planner premium basic to do export extract json csv jira tasks"
  },
  {
    id: TOOL.addTask,
    title: "Add task",
    subtitle: "Add a task to the current Basic plan.",
    icon: ICONS.addTask,
    searchTerms: "planner task create new bucket"
  },
  {
    id: TOOL.import,
    title: "Import workspace",
    subtitle: "Create tasks from a CSV file.",
    icon: ICONS.import,
    searchTerms: "planner to do import csv create tasks"
  },
  {
    id: TOOL.jiraSync,
    title: "Jira sync workspace",
    subtitle: "Sync Jira into this Planner Premium plan.",
    icon: ICONS.jiraSync,
    searchTerms: "planner premium jira sync import workspace"
  },
  {
    id: TOOL.leadership,
    title: "Leadership view",
    subtitle: "Summary of this Planner Premium plan.",
    icon: ICONS.leadership,
    searchTerms: "planner premium leadership summary report"
  },
  {
    id: TOOL.jiraReview,
    title: "Review a Jira export",
    subtitle: "Compare a Jira export with this plan.",
    icon: ICONS.jiraReview,
    searchTerms: "planner premium jira review preview csv json"
  },
  {
    id: TOOL.results,
    title: "Results viewer",
    subtitle: "Recent exports and the last export.",
    icon: ICONS.results,
    searchTerms: "planner results history last export view"
  }
];

function byId<T extends HTMLElement = HTMLElement>(id: string): T {
  const element = document.getElementById(id);
  if (!element) throw new Error(`Planner panel element #${id} is missing.`);
  return element as T;
}

type Tone = "info" | "success" | "warning" | "error";

/** Inline status line that hides itself after 5 s, like the popup's. */
function statusLine(element: HTMLElement): (message: string, tone?: Tone) => void {
  let timer: ReturnType<typeof setTimeout> | undefined;
  return (message, tone = "info") => {
    element.textContent = message;
    element.dataset.tone = tone;
    element.hidden = false;
    clearTimeout(timer);
    timer = setTimeout(() => {
      element.hidden = true;
    }, 5000);
  };
}

// Check if we're on a supported page (Planner or To Do)
function isSupportedPage(url: string | undefined): boolean {
  return !!url && (url.includes("planner.cloud.microsoft") || url.includes("tasks.office.com") || url.includes("to-do.office.com"));
}

const EMPTY_CONTEXT: Partial<PlannerTabContext> = { token: null, planId: null, planName: null, planType: null, serviceType: null };

interface HistoryEntry {
  planName: string;
  taskCount: number;
  exportedAt: string;
}

function mount(context: PanelContext): void {
  // Elements
  const exportStatus = statusLine(byId("planner-export-status"));
  const addTaskStatus = statusLine(byId("planner-add-task-status"));
  const exportBtn = byId<HTMLButtonElement>("planner-btn-export");
  const exportProgress = byId("planner-export-progress");
  const progressText = exportProgress.querySelector<HTMLElement>(".planner-progress__text")!;
  const progressBar = byId("planner-progress-bar");
  const progressDetail = byId("planner-progress-detail");
  const modeSelection = byId("planner-mode-selection");
  const jiraExport = byId("planner-jira-export");
  const addTaskBtn = byId<HTMLButtonElement>("planner-btn-add-task");
  const addTaskResult = byId("planner-add-task-result");
  const addTaskForm = byId("planner-add-task-form");
  const addTaskToDo = byId("planner-add-task-todo");
  const taskTitleInput = byId<HTMLInputElement>("planner-task-title");
  const bucketSelect = byId<HTMLSelectElement>("planner-bucket-select");
  const refreshBucketsBtn = byId<HTMLButtonElement>("planner-btn-refresh-buckets");
  const taskDueDateInput = byId<HTMLInputElement>("planner-task-due-date");
  const taskPrioritySelect = byId<HTMLSelectElement>("planner-task-priority");
  const historyList = byId("planner-history-list");
  const jiraSyncStatus = byId("planner-jira-sync-status");
  const leadershipStatus = byId("planner-leadership-status");
  const all = (selector: string) => Array.from(document.querySelectorAll<HTMLElement>(selector));

  // State
  let currentContext: Partial<PlannerTabContext> | null = null;
  let isExtracting = false;
  let pollTimer: ReturnType<typeof setInterval> | undefined;
  let refreshing = false;

  const showResult = statusLine(addTaskResult);

  // ------------------------------------------------------------------------
  // Extraction state and progress (broadcast by the background / content script)
  // ------------------------------------------------------------------------

  function setExtracting(extracting: boolean): void {
    isExtracting = extracting;
    exportBtn.disabled = extracting;
    exportProgress.hidden = !extracting;
  }

  // Update progress display
  function updateProgress(progress: ExtractionProgress): void {
    if (progress.message) {
      progressText.textContent = progress.message;
    }

    if (progress.total && progress.current !== undefined) {
      const percent = Math.round((progress.current / progress.total) * 100);
      progressBar.style.width = `${percent}%`;
      progressDetail.textContent = `${progress.current} of ${progress.total} tasks`;
    } else if (progress.status === "scrolling") {
      progressBar.style.width = "0%";
      progressDetail.textContent = "Loading all tasks...";
    }
  }

  // Check for ongoing extraction when the tool opens
  async function checkExtractionState(): Promise<void> {
    try {
      const state = await context.sendToBackground<ExtractionState>(plannerMessage("getExtractionState"));

      if (state && state.status === "extracting") {
        setExtracting(true);
        if (state.progress) updateProgress(state.progress);
        exportStatus(`Extraction in progress (${state.method || "API"})...`, "info");
      } else if (state && state.status === "complete" && state.completedAt) {
        // Show recent completion
        if (Date.now() - state.completedAt < 30000) {
          exportStatus(`Extracted ${state.taskCount} tasks!`, "success");
        }
      } else if (state && state.status === "error" && state.completedAt) {
        if (Date.now() - state.completedAt < 30000) {
          exportStatus(`Error: ${state.error}`, "error");
        }
      }
    } catch (e) {
      console.log("Could not get extraction state:", e);
    }
  }

  // Listen for extraction state changes from the background and progress from the content script
  chrome.runtime.onMessage.addListener((message: unknown) => {
    if (!isModuleMessage(message) || message.module !== "planner") return false;

    if (message.action === "extractionStateChanged") {
      const state = message.state as ExtractionState;
      if (state.status === "extracting") {
        setExtracting(true);
        if (state.progress) updateProgress(state.progress);
      } else if (state.status === "complete") {
        setExtracting(false);
        exportStatus(`Extracted ${state.taskCount} tasks!`, "success");
        void loadHistory(); // Refresh history
      } else if (state.status === "error") {
        setExtracting(false);
        exportStatus(`Error: ${state.error}`, "error");
      }
    }

    // Also listen for progress updates
    if (message.action === "extractionProgress" && message.progress) {
      updateProgress(message.progress as ExtractionProgress);
    }
    return false;
  });

  // ------------------------------------------------------------------------
  // Page context
  // ------------------------------------------------------------------------

  function setValue(selector: string, text: string, tone?: Tone): void {
    for (const element of all(selector)) {
      element.textContent = text;
      if (tone) element.dataset.tone = tone;
      else delete element.dataset.tone;
    }
  }

  // Update context display
  function updateContextDisplay(ctx: Partial<PlannerTabContext>): void {
    currentContext = ctx;
    const isToDoService = ctx.serviceType === "todo";

    // Update plan/list name
    if (isToDoService) {
      if (ctx.listName) setValue(".planner-plan-name", ctx.listName);
      else if (ctx.listId) setValue(".planner-plan-name", `List: ${ctx.listId.substring(0, 8)}...`);
      else setValue(".planner-plan-name", "All To Do Lists");
    } else {
      if (ctx.planName) setValue(".planner-plan-name", ctx.planName);
      else if (ctx.planId) setValue(".planner-plan-name", `Plan: ${ctx.planId.substring(0, 8)}...`);
      else setValue(".planner-plan-name", "No plan detected");
    }

    // Show plan/service type
    if (isToDoService) setValue(".planner-plan-type", "Microsoft To Do");
    else if (ctx.planType === "premium") setValue(".planner-plan-type", "Premium (Project for the Web)");
    else if (ctx.planType === "basic") setValue(".planner-plan-type", "Basic (Standard Planner)");
    else if (ctx.planId) setValue(".planner-plan-type", "Unknown");
    else setValue(".planner-plan-type", "-");

    if (ctx.token) {
      setValue(".planner-token-status", "Found", "success");
    } else if (isToDoService) {
      // For To Do, give more specific instructions
      setValue(".planner-token-status", "Not found - scroll or click in the list", "warning");
    } else {
      setValue(".planner-token-status", "Not found - interact with page", "error");
    }

    // Show API access status
    if (isToDoService && ctx.token) setValue(".planner-api-status", "Substrate API (To Do)", "success");
    else if (ctx.hasPssAccess) setValue(".planner-api-status", "PSS API (Full)", "success");
    else if (ctx.token && ctx.planType === "basic") setValue(".planner-api-status", "Graph API", "success");
    else if (ctx.planType === "premium") setValue(".planner-api-status", "DOM only - interact with tasks");
    else setValue(".planner-api-status", "-");

    // Enable/disable buttons based on context
    // For To Do, we need a token; for premium plans, we can try DOM extraction even without token
    const canExport = isToDoService ? !!ctx.token : ctx.planType === "premium" || !!(ctx.token && ctx.planId);
    if (!isExtracting) exportBtn.disabled = !canExport && !ctx.planType && !isToDoService;

    // Add task is not supported for To Do or premium plans
    addTaskBtn.disabled = isToDoService || !ctx.token || ctx.planType === "premium";

    // Update UI labels based on service type
    setValue(".planner-plan-label", isToDoService ? "List:" : "Plan:");
    exportBtn.textContent = isToDoService ? "Extract To Do Tasks" : "Extract Plan Data";
    // Extraction mode is API only for To Do, so no mode selection
    modeSelection.hidden = isToDoService;
    // Add task is hidden for To Do
    addTaskForm.hidden = isToDoService;
    addTaskToDo.hidden = !isToDoService;
  }

  // Fetch context from the content script. `quiet` skips status messages (polling).
  async function fetchContext(quiet = false): Promise<void> {
    if (refreshing) return;
    refreshing = true;
    try {
      const tab = await context.activeTab();
      const status = context.currentTool() === TOOL.addTask ? addTaskStatus : exportStatus;
      jiraExport.hidden = !(tab?.url && PREMIUM_PLAN_URL.test(tab.url));

      if (!tab?.id || !isSupportedPage(tab.url)) {
        updateContextDisplay(EMPTY_CONTEXT);
        if (!quiet) status("Please navigate to Microsoft Planner or To Do", "warning");
        return;
      }

      // First, ask the page to refresh its context
      await context.sendToTab(tab.id, plannerMessage("refreshContext"));

      // Small delay to let context refresh
      await new Promise((r) => setTimeout(r, 200));

      const reply = await context.sendToTab<PlannerTabContext>(tab.id, plannerMessage("getContext"));
      if (!reply.ok) {
        console.error("Failed to get context:", reply.error);
        updateContextDisplay(EMPTY_CONTEXT);
        if (!quiet) status("Could not connect to page. Try refreshing.", "error");
        return;
      }
      updateContextDisplay(reply.response || {});
    } finally {
      refreshing = false;
    }
  }

  // Load buckets
  async function loadBuckets(): Promise<void> {
    const tab = await context.activeTab();

    if (!currentContext?.token || !currentContext?.planId || tab?.id === undefined) {
      return;
    }

    const setOnly = (text: string) => {
      const option = document.createElement("option");
      option.value = "";
      option.textContent = text;
      bucketSelect.replaceChildren(option);
    };
    setOnly("Loading...");

    const reply = await context.sendToTab<{ success?: boolean; buckets?: Array<{ id: string; name: string }> }>(
      tab.id,
      plannerMessage("getBuckets")
    );
    if (!reply.ok) {
      console.error("Failed to load buckets:", reply.error);
      setOnly("Error loading buckets");
      return;
    }
    if (reply.response?.success && reply.response.buckets) {
      setOnly("Select a bucket...");
      for (const bucket of reply.response.buckets) {
        const option = document.createElement("option");
        option.value = bucket.id;
        option.textContent = bucket.name;
        bucketSelect.appendChild(option);
      }
    } else {
      setOnly("Failed to load buckets");
    }
  }

  // ------------------------------------------------------------------------
  // Export
  // ------------------------------------------------------------------------

  // Get selected extraction mode
  function getSelectedMode(): string {
    const selected = document.querySelector<HTMLInputElement>('input[name="planner-extraction-mode"]:checked');
    return selected ? selected.value : "quick";
  }

  // Export plan data
  async function exportPlan(): Promise<void> {
    const tab = await context.activeTab();
    if (tab?.id === undefined) return;
    const mode = getSelectedMode();

    setExtracting(true);

    // Reset progress
    progressBar.style.width = "0%";
    progressDetail.textContent = "";

    try {
      const reply = await context.sendToTab<{ success?: boolean; error?: string; data?: { plan?: { title?: string }; tasks?: unknown[] } }>(
        tab.id,
        plannerMessage("extractPlan", { mode }),
        { timeoutMs: EXTRACT_TIMEOUT_MS }
      );
      if (!reply.ok) throw new Error(reply.error);
      const response = reply.response;

      if (response?.success) {
        exportStatus("Plan exported successfully!", "success");

        // Save to history
        await saveToHistory(response.data ?? {});

        // Open results page
        await context.openPage("planner", "results");
      } else {
        exportStatus(response?.error || "Export failed", "error");
      }
    } catch (error) {
      console.error("Export error:", error);
      exportStatus("Export failed: " + formatError(error), "error");
    } finally {
      setExtracting(false);
    }
  }

  // ------------------------------------------------------------------------
  // Add task
  // ------------------------------------------------------------------------

  async function addTask(): Promise<void> {
    const tab = await context.activeTab();
    const title = taskTitleInput.value.trim();
    const bucketId = bucketSelect.value;

    if (!title) {
      showResult("Please enter a task title", "error");
      return;
    }

    if (!bucketId) {
      showResult("Please select a bucket", "error");
      return;
    }
    if (tab?.id === undefined) return;

    addTaskBtn.disabled = true;

    const options: { dueDateTime?: string; priority?: number } = {};
    if (taskDueDateInput.value) {
      options.dueDateTime = new Date(taskDueDateInput.value).toISOString();
    }
    options.priority = parseInt(taskPrioritySelect.value, 10);

    try {
      const reply = await context.sendToTab<{ success?: boolean; error?: string }>(
        tab.id,
        plannerMessage("addTask", { bucketId, title, options })
      );
      if (!reply.ok) throw new Error(reply.error);

      if (reply.response?.success) {
        showResult(`Task "${title}" created successfully!`, "success");
        taskTitleInput.value = "";
        taskDueDateInput.value = "";
      } else {
        showResult(reply.response?.error || "Failed to create task", "error");
      }
    } catch (error) {
      console.error("Add task error:", error);
      showResult("Failed to create task: " + formatError(error), "error");
    } finally {
      addTaskBtn.disabled = false;
    }
  }

  // ------------------------------------------------------------------------
  // History / results
  // ------------------------------------------------------------------------

  // Format date
  function formatDate(isoString: string): string {
    const date = new Date(isoString);
    return date.toLocaleDateString() + " " + date.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
  }

  // Render export history
  function renderHistory(history: HistoryEntry[]): void {
    if (!history || history.length === 0) {
      const empty = document.createElement("p");
      empty.className = "planner-history__empty";
      empty.textContent = "No exports yet";
      historyList.replaceChildren(empty);
      return;
    }

    historyList.replaceChildren(
      ...history.map((item, index) => {
        const row = document.createElement("div");
        row.className = "planner-history__item";
        row.dataset.index = String(index);
        const name = document.createElement("div");
        name.className = "planner-history__name";
        name.textContent = item.planName;
        const date = document.createElement("div");
        date.className = "planner-history__date";
        date.textContent = `${item.taskCount} tasks - ${formatDate(item.exportedAt)}`;
        row.append(name, date);
        return row;
      })
    );
  }

  // Save export to history
  async function saveToHistory(data: { plan?: { title?: string }; tasks?: unknown[] }): Promise<void> {
    const history = await chrome.storage.local.get("plannerExportHistory");
    const exportHistory = (history.plannerExportHistory as HistoryEntry[] | undefined) || [];

    exportHistory.unshift({
      planName: data.plan?.title || "Unknown Plan",
      taskCount: data.tasks?.length || 0,
      exportedAt: new Date().toISOString()
    });

    // Keep only last 10 exports
    if (exportHistory.length > 10) {
      exportHistory.pop();
    }

    await chrome.storage.local.set({ plannerExportHistory: exportHistory });
    renderHistory(exportHistory);
  }

  // Load history
  async function loadHistory(): Promise<void> {
    const history = await chrome.storage.local.get("plannerExportHistory");
    renderHistory((history.plannerExportHistory as HistoryEntry[] | undefined) || []);
  }

  // ------------------------------------------------------------------------
  // Planner Premium tools (Jira export, sync workspace, leadership, review)
  // ------------------------------------------------------------------------

  async function premiumTab(): Promise<chrome.tabs.Tab | undefined> {
    const tab = await context.activeTab();
    return tab?.url && PREMIUM_PLAN_URL.test(tab.url) ? tab : undefined;
  }

  async function refreshPremiumTools(): Promise<void> {
    const tab = await premiumTab();
    for (const hint of all(".planner-premium-hint")) hint.hidden = !!tab;
    byId<HTMLButtonElement>("planner-btn-jira-sync").disabled = !tab;
    byId<HTMLButtonElement>("planner-btn-leadership-view").disabled = !tab;
    byId("planner-popup-review").hidden = !tab;
    jiraExport.hidden = !tab;
  }

  async function openPremiumPage(page: "sync" | "leadership", statusElement: HTMLElement): Promise<void> {
    statusElement.textContent = "";
    try {
      const tab = await premiumTab();
      if (tab?.id === undefined) throw new Error("Start from the destination Planner Premium plan.");
      await context.openPage("planner", page, { tab: String(tab.id) });
    } catch (error) {
      statusElement.textContent = formatError(error);
    }
  }

  byId("planner-btn-browser-jira").addEventListener("click", async () => {
    const tab = await premiumTab();
    if (!tab?.url) return;
    const url = new URL(tab.url);
    url.searchParams.set("plannerJiraExport", "1");
    try {
      await chrome.tabs.create({ url: url.href, windowId: tab.windowId });
    } catch (error) {
      exportStatus(formatError(error), "error");
    }
  });
  byId("planner-btn-jira-sync").addEventListener("click", () => void openPremiumPage("sync", jiraSyncStatus));
  byId("planner-btn-leadership-view").addEventListener("click", () => void openPremiumPage("leadership", leadershipStatus));

  mountPopupReview(byId("planner-popup-review"), context);

  // ------------------------------------------------------------------------
  // Tool lifecycle: refresh on open / tab change, poll only while shown
  // ------------------------------------------------------------------------

  function stopPolling(): void {
    clearInterval(pollTimer);
    pollTimer = undefined;
  }

  function startPolling(): void {
    stopPolling();
    pollTimer = setInterval(() => {
      if (!CONTEXT_TOOLS.includes(context.currentTool() ?? "")) {
        stopPolling();
        return;
      }
      if (!isExtracting) void fetchContext(true);
    }, POLL_MS);
  }

  const toolById = new Map(tools.map((tool) => [tool.id, tool]));
  for (const id of CONTEXT_TOOLS) {
    const tool = toolById.get(id)!;
    tool.onOpen = () => {
      void (async () => {
        if (id === TOOL.export) await checkExtractionState();
        await fetchContext();
        if (id === TOOL.addTask) await loadBuckets();
      })();
      startPolling();
    };
    tool.onClose = stopPolling;
  }
  for (const id of PREMIUM_TOOLS) {
    toolById.get(id)!.onOpen = () => void refreshPremiumTools();
  }
  toolById.get(TOOL.results)!.onOpen = () => void loadHistory();

  context.onActiveTabChanged(() => {
    const current = context.currentTool() ?? "";
    if (CONTEXT_TOOLS.includes(current)) {
      void fetchContext(true).then(() => (current === TOOL.addTask ? loadBuckets() : undefined));
    }
    if (PREMIUM_TOOLS.includes(current) || current === TOOL.export) void refreshPremiumTools();
  });

  // Event listeners
  exportBtn.addEventListener("click", () => void exportPlan());
  addTaskBtn.addEventListener("click", () => void addTask());
  refreshBucketsBtn.addEventListener("click", () => void loadBuckets());
  byId("planner-btn-view-results").addEventListener("click", () => void context.openPage("planner", "results"));

  // Import CSV button
  byId("planner-btn-import-csv").addEventListener("click", () => void context.openPage("planner", "import"));

  taskTitleInput.addEventListener("keypress", (e) => {
    if (e.key === "Enter") {
      void addTask();
    }
  });
}

export const plannerPanel: PanelModule = {
  module: "planner",
  tools,
  mount
};
