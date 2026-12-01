/**
 * Microsoft To Do (Substrate API) helpers shared by the background and the
 * To Do page-world API script.
 */
import type { Json } from "./loose.ts";

export const TODO_SUBSTRATE_API = "https://substrate.office.com/todob2/api/v1";

/** Task fields accepted from the import page / content script. */
export interface ToDoTaskInput {
  title?: string;
  Subject?: string;
  priority?: number | string;
  importance?: number | string;
  status?: string;
  notes?: string;
  description?: string;
  body?: string;
  dueDate?: string | number;
  dueDateTime?: string | number;
  startDate?: string | number;
  startDateTime?: string | number;
  checklist?: unknown[];
  [key: string]: unknown;
}

// Map priority to To Do Importance
export function mapPriorityToImportance(priority: unknown): "High" | "Low" | "Normal" {
  if (typeof priority === "number") {
    if (priority <= 1) return "High";
    if (priority >= 9) return "Low";
    return "Normal";
  }
  if (typeof priority === "string") {
    const p = priority.toLowerCase();
    if (p === "urgent" || p === "high" || p === "important") return "High";
    if (p === "low") return "Low";
  }
  return "Normal";
}

/** The Substrate `POST /taskfolders/{id}/tasks` body for a task. */
export function buildToDoTaskPayload(taskData: ToDoTaskInput): Json {
  const payload: Json = {
    Subject: taskData.title || taskData.Subject || "Untitled Task",
    Importance: mapPriorityToImportance(taskData.priority || taskData.importance),
    Status: taskData.status || "NotStarted"
  };

  // Add body/notes if provided
  if (taskData.notes || taskData.description || taskData.body) {
    payload.Body = {
      Content: taskData.notes || taskData.description || taskData.body,
      ContentType: "Text"
    };
  }

  // Add due date if provided
  if (taskData.dueDate || taskData.dueDateTime) {
    const dueDate = (taskData.dueDate || taskData.dueDateTime) as string | number;
    payload.DueDate = {
      DateTime: typeof dueDate === "string" ? dueDate : new Date(dueDate).toISOString(),
      TimeZone: "UTC"
    };
  }

  // Add start date if provided
  if (taskData.startDate || taskData.startDateTime) {
    const startDate = (taskData.startDate || taskData.startDateTime) as string | number;
    payload.StartDate = {
      DateTime: typeof startDate === "string" ? startDate : new Date(startDate).toISOString(),
      TimeZone: "UTC"
    };
  }

  return payload;
}
