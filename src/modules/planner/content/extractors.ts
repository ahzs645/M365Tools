/**
 * DOM extraction of the Planner grid: Quick (grid data only) and Detailed
 * (opens each task panel for checklists, notes…).
 */
import type { ExtractionProgress } from "../protocol.ts";
import { DomUtils } from "./domUtils.ts";

export interface DomTask {
  id: string;
  title: string;
  bucketName: string;
  startDateTime: string | null;
  dueDateTime: string | null;
  assignedTo: string[];
  duration: string;
  percentComplete: number;
  priority: number;
  priorityLabel: string;
  isComplete: boolean;
  isSummaryTask: boolean;
  source: string;
  description?: string;
  checklist?: Array<{ title: string; isChecked: boolean }>;
  bucket?: string;
  labels?: string[];
  assignedUsers?: string[];
  detailsAvailable?: boolean;
  extractionError?: string;
}

export interface DomExtractionResult {
  tasks: DomTask[];
  extractionMethod: "basic" | "detailed";
  extractedAt: string;
  // Fields the API paths also return; absent for DOM extraction.
  plan?: { id?: unknown; title?: unknown };
  buckets?: unknown[];
  bucketMap?: Record<string, unknown>;
  detailsMap?: Record<string, unknown>;
}

type OnProgress = ((progress: ExtractionProgress) => void) | null;

// ============================================
// BASIC EXTRACTOR MODULE (Quick Mode)
// ============================================

export const BasicExtractor = {
  extractTaskFromRow(row: Element, rowIndex: number): DomTask | null {
    const nameCell = row.querySelector('[role="treeitem"]');
    let taskName = "";

    if (nameCell) {
      const input = nameCell.querySelector("input");
      if (input && input.value) {
        taskName = input.value.trim();
      } else {
        const spans = nameCell.querySelectorAll("span");
        for (const span of spans) {
          if (span.closest("button")) continue;
          const text = span.textContent?.trim();
          if (text && !text.includes("Open details") && !text.includes("More options") && text.length > 0) {
            taskName = text;
            break;
          }
        }
      }
    }

    if (!taskName) return null;

    const cells = row.querySelectorAll('[role="gridcell"]');

    const task: DomTask = {
      id: `task-${rowIndex}`,
      title: taskName,
      bucketName: "",
      startDateTime: null,
      dueDateTime: null,
      assignedTo: [],
      duration: "",
      percentComplete: 0,
      priority: 5,
      priorityLabel: "Medium",
      isComplete: false,
      isSummaryTask: false,
      source: "grid"
    };

    const expandIcon = nameCell?.querySelector('[data-icon-name*="Chevron"], [class*="chevron"]');
    task.isSummaryTask = !!expandIcon;

    cells.forEach((cell, cellIndex) => {
      const value = DomUtils.extractCellText(cell);

      switch (cellIndex) {
        case 0: {
          const checkbox = cell.querySelector<HTMLInputElement>('input[type="checkbox"]');
          if (checkbox) {
            task.isComplete = checkbox.checked;
            if (checkbox.checked) task.percentComplete = 100;
          }
          break;
        }
        case 2:
          task.startDateTime = DomUtils.extractDate(value);
          break;
        case 3:
          task.dueDateTime = DomUtils.extractDate(value);
          break;
        case 4:
          if (value && !value.includes("can't change")) {
            task.assignedTo = value
              .split(",")
              .map((s) => s.trim())
              .filter((s) => s && !s.match(/^\+\d+$/));
          }
          break;
        case 5:
          task.duration = DomUtils.extractDuration(value);
          break;
        case 6: {
          const pct = DomUtils.extractPercentage(value);
          if (pct > 0) {
            task.percentComplete = pct;
            task.isComplete = pct === 100;
          }
          break;
        }
        case 7: {
          const priority = DomUtils.mapPriority(value);
          task.priority = priority.value;
          task.priorityLabel = priority.label;
          break;
        }
      }
    });

    return task;
  },

  async extractAllTasks(options: { scrollToLoad?: boolean; onProgress?: OnProgress } = {}): Promise<DomExtractionResult> {
    const { scrollToLoad = false, onProgress = null } = options;

    console.log("[BasicExtractor] Starting quick extraction...");

    if (scrollToLoad) {
      if (onProgress) onProgress({ status: "scrolling", message: "Loading all tasks..." });
      await DomUtils.scrollToLoadAll();
    }

    const rows = DomUtils.getTaskRows();
    const tasks: DomTask[] = [];

    if (onProgress) {
      onProgress({ status: "extracting", message: `Found ${rows.length} tasks`, total: rows.length, current: 0 });
    }

    rows.forEach((row, index) => {
      const task = this.extractTaskFromRow(row, index);
      if (task) tasks.push(task);
    });

    console.log(`[BasicExtractor] Extracted ${tasks.length} tasks`);

    if (onProgress) {
      onProgress({ status: "complete", message: `Done! ${tasks.length} tasks`, total: tasks.length, current: tasks.length });
    }

    return { tasks, extractionMethod: "basic", extractedAt: new Date().toISOString() };
  }
};

// ============================================
// DETAILED EXTRACTOR MODULE (Full Mode)
// ============================================

const PANEL_SELECTOR = '[role="dialog"], [class*="Panel"][class*="isOpen"], [class*="TaskDetails"]';

function valueOrText(el: Element | null): string {
  return (el as HTMLInputElement | null)?.value || el?.textContent?.trim() || "";
}

export const DetailedExtractor = {
  async openTaskDetails(row: Element): Promise<boolean> {
    const nameCell = row.querySelector('[role="treeitem"]');
    if (!nameCell) return false;

    const buttonSelectors = ['i[aria-label*="Open details"]', 'button[aria-label*="Open details"]', 'i[data-icon-name="Info"]'];

    const findButton = (): HTMLElement | null => {
      for (const selector of buttonSelectors) {
        const icon = nameCell.querySelector<HTMLElement>(selector);
        if (icon) return icon.closest("button") || icon;
      }
      return null;
    };

    let button = findButton();

    if (!button) {
      row.dispatchEvent(new MouseEvent("mouseenter", { bubbles: true }));
      await DomUtils.sleep(200);
      button = findButton();
    }

    if (!button) return false;

    button.click();

    try {
      await DomUtils.waitForElement(PANEL_SELECTOR, 3000);
      await DomUtils.sleep(500);
      return true;
    } catch {
      return false;
    }
  },

  async closeTaskDetails(): Promise<boolean> {
    const closeSelectors = [
      'button[aria-label*="Close"]',
      'button[aria-label="Dismiss"]',
      'button i[data-icon-name="ChromeClose"]',
      'button i[data-icon-name="Cancel"]'
    ];

    for (const selector of closeSelectors) {
      const closeBtn = document.querySelector<HTMLElement>(selector);
      if (closeBtn) {
        const button = closeBtn.closest("button") || closeBtn;
        button.click();
        await DomUtils.sleep(300);
        return true;
      }
    }

    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await DomUtils.sleep(300);
    return true;
  },

  extractDetailsFromPanel() {
    const panel = document.querySelector(PANEL_SELECTOR);
    if (!panel) return null;

    const details = {
      description: "",
      checklist: [] as Array<{ title: string; isChecked: boolean }>,
      bucket: "",
      labels: [] as string[],
      assignedUsers: [] as string[]
    };

    // Description/Notes
    const descSelectors = ["textarea", '[contenteditable="true"]', '[aria-label*="Notes"]'];
    for (const selector of descSelectors) {
      const el = panel.querySelector(selector);
      if (el) {
        details.description = valueOrText(el);
        if (details.description) break;
      }
    }

    // Bucket
    const bucketSelectors = ['[aria-label*="Bucket"]', '[class*="bucket"]'];
    for (const selector of bucketSelectors) {
      const el = panel.querySelector(selector);
      if (el) {
        details.bucket = valueOrText(el);
        if (details.bucket && !details.bucket.includes("Bucket")) break;
      }
    }

    // Checklist items
    const checklistItems = panel.querySelectorAll('[class*="checklistItem"], [class*="checklist"] [role="listitem"]');
    checklistItems.forEach((item) => {
      const checkbox = item.querySelector<HTMLInputElement>('input[type="checkbox"]');
      const textEl = item.querySelector('input[type="text"], span, [class*="title"]');
      const text = (textEl as HTMLInputElement | null)?.value || textEl?.textContent?.trim();

      if (text && text.length < 500) {
        details.checklist.push({
          title: text,
          isChecked: checkbox?.checked || false
        });
      }
    });

    // Assigned users
    const personas = panel.querySelectorAll('[class*="persona"], [class*="Persona"]');
    personas.forEach((p) => {
      const name = p.getAttribute("aria-label") || p.textContent?.trim();
      if (name && name.length < 100) {
        details.assignedUsers.push(name);
      }
    });

    return details;
  },

  async extractTaskWithDetails(row: Element, rowIndex: number): Promise<DomTask | null> {
    const basicTask = BasicExtractor.extractTaskFromRow(row, rowIndex);
    if (!basicTask) return null;

    const panelOpened = await this.openTaskDetails(row);
    if (!panelOpened) {
      basicTask.detailsAvailable = false;
      return basicTask;
    }

    const details = this.extractDetailsFromPanel();
    await this.closeTaskDetails();

    return {
      ...basicTask,
      description: details?.description || "",
      checklist: details?.checklist || [],
      bucket: details?.bucket || basicTask.bucketName,
      labels: details?.labels || [],
      assignedUsers: details?.assignedUsers || basicTask.assignedTo,
      detailsAvailable: true,
      source: "detailed"
    };
  },

  async extractAllTasksWithDetails(
    options: { scrollToLoad?: boolean; delayBetweenTasks?: number; onProgress?: OnProgress } = {}
  ): Promise<DomExtractionResult> {
    const { scrollToLoad = true, delayBetweenTasks = 600, onProgress = null } = options;

    console.log("[DetailedExtractor] Starting detailed extraction...");

    if (scrollToLoad) {
      if (onProgress) onProgress({ status: "scrolling", message: "Loading all tasks..." });
      await DomUtils.scrollToLoadAll();
    }

    const rows = DomUtils.getTaskRows();
    const tasks: DomTask[] = [];

    if (onProgress) {
      onProgress({ status: "extracting", message: `Found ${rows.length} tasks`, total: rows.length, current: 0 });
    }

    for (let i = 0; i < rows.length; i++) {
      if (onProgress) {
        onProgress({ status: "extracting", message: `Task ${i + 1} of ${rows.length}`, total: rows.length, current: i });
      }

      try {
        const task = await this.extractTaskWithDetails(rows[i], i);
        if (task) tasks.push(task);
      } catch (error) {
        console.error(`[DetailedExtractor] Error on task ${i}:`, error);
        const basicTask = BasicExtractor.extractTaskFromRow(rows[i], i);
        if (basicTask) {
          basicTask.extractionError = error instanceof Error ? error.message : String(error);
          tasks.push(basicTask);
        }
      }

      if (i < rows.length - 1) {
        await DomUtils.sleep(delayBetweenTasks);
      }
    }

    console.log(`[DetailedExtractor] Extracted ${tasks.length} tasks with details`);

    if (onProgress) {
      onProgress({ status: "complete", message: `Done! ${tasks.length} tasks`, total: tasks.length, current: tasks.length });
    }

    return { tasks, extractionMethod: "detailed", extractedAt: new Date().toISOString() };
  }
};
