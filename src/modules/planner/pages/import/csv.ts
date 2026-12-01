/** CSV parsing and templates for the Planner import page (no DOM). */

export type ImportServiceType = "planner" | "plannerbasic" | "todo";

export interface ParsedImportTask {
  rowNumber: number;
  outlineNumber: string;
  title: string;
  bucket: string;
  priority: string;
  startDate: string;
  dueDate: string;
  assignedTo: string[];
  description: string;
  checklistItems: string[];
  parentOutline: string | null;
  depth: number;
}

export type ParseResult = { ok: false; error: string } | { ok: true; tasks: ParsedImportTask[]; errors: string[] };

const isFlat = (serviceType: ImportServiceType) => serviceType === "todo" || serviceType === "plannerbasic";

export function parseCSV(csvText: string, serviceType: ImportServiceType): ParseResult {
  const lines = csvText.split(/\r?\n/).filter((line) => line.trim());
  if (lines.length < 2) {
    return { ok: false, error: "CSV file must have a header row and at least one data row." };
  }

  const headers = parseCSVLine(lines[0]).map((h) => h.toLowerCase().trim());

  // Different required headers based on service type
  const requiredHeaders = isFlat(serviceType) ? ["title"] : ["outlinenumber", "title"];
  const missingHeaders = requiredHeaders.filter((h) => !headers.includes(h));

  if (missingHeaders.length > 0) {
    return { ok: false, error: `Missing required columns: ${missingHeaders.join(", ")}` };
  }

  const tasks: ParsedImportTask[] = [];
  const errors: string[] = [];

  for (let i = 1; i < lines.length; i++) {
    const values = parseCSVLine(lines[i]);
    const task: Record<string, string> = {};

    headers.forEach((header, index) => {
      task[header] = values[index] || "";
    });

    // Normalize field names
    const normalized: ParsedImportTask = {
      rowNumber: i,
      outlineNumber: task.outlinenumber || task["outline number"] || (isFlat(serviceType) ? String(i) : ""),
      title: task.title || "",
      bucket: task.bucket || "",
      priority: normalizePriority(task.priority || "", serviceType),
      startDate: task.startdate || task["start date"] || "",
      dueDate: task.duedate || task["due date"] || "",
      assignedTo: (task.assignedto || task["assigned to"] || "")
        .split(";")
        .map((e) => e.trim())
        .filter(Boolean),
      description: task.description || task.notes || "",
      checklistItems: (task.checklistitems || task["checklist items"] || task.checklist || "")
        .split(";")
        .map((c) => c.trim())
        .filter(Boolean),
      parentOutline: null,
      depth: 0
    };

    // Validate
    if (!isFlat(serviceType) && !normalized.outlineNumber) {
      errors.push(`Row ${i + 1}: Missing OutlineNumber`);
    }
    if (!normalized.title) {
      errors.push(`Row ${i + 1}: Missing Title`);
    }

    // Calculate parent outline (only relevant for Planner Premium)
    if (!isFlat(serviceType)) {
      normalized.parentOutline = getParentOutline(normalized.outlineNumber);
      normalized.depth = normalized.outlineNumber ? normalized.outlineNumber.split(".").length - 1 : 0;
    }

    tasks.push(normalized);
  }

  // Sort by outline number (only for Planner Premium)
  if (!isFlat(serviceType)) {
    tasks.sort((a, b) => compareOutlineNumbers(a.outlineNumber, b.outlineNumber));

    // Validate hierarchy
    const outlineSet = new Set(tasks.map((t) => t.outlineNumber));
    tasks.forEach((task) => {
      if (task.parentOutline && !outlineSet.has(task.parentOutline)) {
        errors.push(`Row ${task.rowNumber + 1}: Parent outline "${task.parentOutline}" not found for "${task.outlineNumber}"`);
      }
    });
  }

  return { ok: true, tasks, errors };
}

export function parseCSVLine(line: string): string[] {
  const result: string[] = [];
  let current = "";
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    const nextChar = line[i + 1];

    if (inQuotes) {
      if (char === '"' && nextChar === '"') {
        current += '"';
        i++;
      } else if (char === '"') {
        inQuotes = false;
      } else {
        current += char;
      }
    } else if (char === '"') {
      inQuotes = true;
    } else if (char === ",") {
      result.push(current.trim());
      current = "";
    } else {
      current += char;
    }
  }
  result.push(current.trim());
  return result;
}

export function normalizePriority(priority: string, serviceType: ImportServiceType): string {
  const p = priority.toLowerCase().trim();
  if (serviceType === "todo") {
    // To Do uses: High, Normal, Low
    if (p === "high" || p === "urgent" || p === "important") return "high";
    if (p === "low") return "low";
    return "normal";
  }
  // Planner (Premium and Basic) uses: Urgent, Important/High, Medium, Low
  if (p === "urgent" || p === "1") return "urgent";
  if (p === "high" || p === "important" || p === "3") return "important";
  if (p === "low" || p === "9") return "low";
  return "medium";
}

// Note: Graph API uses these priority values:
// 0-1 = Urgent, 2-3 = Important, 4-6 = Medium, 7-9 = Low

export function getParentOutline(outlineNumber: string): string | null {
  if (!outlineNumber) return null;
  const parts = outlineNumber.split(".");
  if (parts.length === 1) return null;
  return parts.slice(0, -1).join(".");
}

export function compareOutlineNumbers(a: string, b: string): number {
  const aParts = a.split(".").map(Number);
  const bParts = b.split(".").map(Number);
  for (let i = 0; i < Math.max(aParts.length, bParts.length); i++) {
    const aVal = aParts[i] || 0;
    const bVal = bParts[i] || 0;
    if (aVal !== bVal) return aVal - bVal;
  }
  return 0;
}

/** Planner Basic (Graph) priority value. */
export function mapBasicPriorityToValue(priority: string): number {
  switch (priority) {
    case "urgent":
      return 1;
    case "important":
      return 3;
    case "low":
      return 9;
    default:
      return 5; // medium
  }
}

/** Planner Premium (PSS) priority value. */
export function mapPriorityToValue(priority: string): number {
  switch (priority) {
    case "urgent":
      return 1;
    case "high":
    case "important":
      return 3;
    case "low":
      return 9;
    default:
      return 5;
  }
}

// CSV Template for Planner Premium
export const CSV_TEMPLATE_PLANNER = `OutlineNumber,Title,Bucket,Priority,StartDate,DueDate,AssignedTo,Description,ChecklistItems
1,Phase 1: Planning,Backlog,High,2025-01-20,2025-01-31,,Project planning phase,
1.1,Define requirements,Backlog,High,2025-01-20,2025-01-22,pm@company.com,Gather requirements from stakeholders,Interview stakeholders;Document requirements;Review with team
1.2,Create project timeline,Backlog,Medium,2025-01-23,2025-01-25,pm@company.com,Build project schedule,
2,Phase 2: Development,Sprint 1,High,2025-02-01,2025-02-28,,Development phase,
2.1,Setup development environment,Sprint 1,Urgent,2025-02-01,2025-02-03,dev@company.com,Configure dev environment,Install tools;Configure CI/CD
2.1.1,Install dependencies,Sprint 1,Medium,2025-02-01,2025-02-02,dev@company.com,Install required packages,
2.2,Implement core features,Sprint 1,High,2025-02-04,2025-02-20,dev@company.com;dev2@company.com,Build main functionality,`;

// CSV Template for Planner Basic
export const CSV_TEMPLATE_BASIC = `Title,Bucket,Priority,DueDate,AssignedTo,Description,ChecklistItems
Define requirements,Backlog,Important,2025-01-22,pm@company.com,Gather requirements from stakeholders,Interview stakeholders;Document requirements;Review with team
Create project timeline,Backlog,Medium,2025-01-25,pm@company.com,Build project schedule,
Setup dev environment,Sprint 1,Urgent,2025-02-03,dev@company.com,Configure dev environment,Install tools;Configure CI/CD
Implement core features,Sprint 1,Important,2025-02-20,dev@company.com;dev2@company.com,Build main functionality,
Write documentation,Done,Low,2025-03-01,,Write user documentation,Draft outline;Write content;Review`;

// CSV Template for To Do
export const CSV_TEMPLATE_TODO = `Title,Priority,DueDate,Description,ChecklistItems
Buy groceries,High,2025-01-25,Weekly shopping,Milk;Bread;Eggs;Butter
Call dentist,Normal,2025-01-26,Schedule appointment,
Finish report,High,2025-01-24,Q4 quarterly report,Review data;Write summary;Add charts
Plan weekend trip,Low,2025-02-01,Research destinations,Check flights;Book hotel;Plan activities
Exercise routine,Normal,,Daily workout,Warm up;Cardio;Strength training;Cool down`;
