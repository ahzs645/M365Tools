/**
 * Runs before Planner on the dedicated export tab. Let Planner authenticate and
 * load its own records, including subsequent pages, in its normal browser session.
 *
 * Registered as a MAIN-world, document_start content script on
 * planner.cloud.microsoft. On a sync-bound tab (`?plannerJiraSync=<id>`) it
 * provides `globalThis.plannerJiraSync(sessionId, operation)`, which the Jira
 * sync worker calls with `chrome.scripting.executeScript({ world: "MAIN" })`.
 */

type Row = Record<string, unknown> & { id: string };
type Records = Record<string, Row[]>;

interface PageRoute {
  name: string;
  offset: number;
  limit: number;
  base: string;
}

interface HistoryClient {
  base: string;
  headers: Headers;
  credentials: RequestCredentials;
}

type History = { state: "complete"; events: Record<string, unknown>[] } | { state: "failed"; reason: string };

/** Operations accepted by `plannerJiraSync`; every field is validated before use. */
interface SyncOperation {
  type?: string;
  taskId?: string;
  labelId?: string;
  name?: unknown;
  associationId?: string;
  parentId?: string;
  checklistId?: string;
  title?: unknown;
  complete?: unknown;
  start?: string;
  finish?: string;
  bucketId?: string;
  notes?: unknown;
  issueUrl?: string;
}

/** `globalThis` with the sync entry point (not declared globally so the sync worker can type its own view). */
const syncGlobal = globalThis as unknown as {
  plannerJiraSync?: (sessionId: string, operation: SyncOperation) => Promise<unknown>;
};

(() => {
  "use strict";
  const planIdFromUrl = () => location.pathname.match(/\/premiumplan\/([0-9a-f-]{36})(?:\/|$)/i)?.[1].toLowerCase();
  const planId = planIdFromUrl();
  const params = new URL(location.href).searchParams;
  const syncId = params.get("plannerJiraSync");
  if (window !== window.top || !planId || (!syncId && params.get("plannerJiraExport") !== "1")) return;

  const names = [
    "tasks",
    "checklistItems",
    "buckets",
    "labels",
    "labelassociations",
    "assignments",
    "resources",
    "attachments",
    "links",
    "tasks/fields",
    "sprints",
    "goals",
    "goalAssociations"
  ];
  const collections = new Map<string, Map<number, { rows: Row[]; hasMore: boolean }>>(names.map((name) => [name, new Map()]));
  let status: HTMLParagraphElement | undefined;
  let button: HTMLButtonElement;
  let historyButton: HTMLButtonElement;
  let historyStatus: HTMLParagraphElement;
  let historyClient: HistoryClient | undefined;
  let readingHistory = false;
  let historyMessage = "";
  const histories = new Map<string, History>();
  const optionalRecords = new Map<string, unknown>();
  const extraNames = ["views/grid/default", "conditionalColoringRules", "ProjectTeamsChannelMappings"];
  const sessionHeader = /^(authorization|accept|content-type|x-project-sessioncluster|x-project-client-flavor|x-project-client-type)$/i;

  function route(raw: unknown, method: unknown): PageRoute | undefined {
    if (String(method).toUpperCase() !== "GET") return;
    let url: URL;
    try {
      url = new URL(raw as string | URL, location.href);
    } catch {
      return;
    }
    if (url.protocol !== "https:" || !/(^|\.)project\.microsoft\.com$/.test(url.hostname)) return;
    const match = url.pathname.match(/^\/pss\/api\/v1\.0\/projects\(msxrm_[^/()]+_([0-9a-f-]{36})\)\/(.+?)\/?$/i);
    if (!match || match[1].toLowerCase() !== planId || (!collections.has(match[2]) && !extraNames.includes(match[2]))) return;
    const q = url.searchParams;
    if (q.has("$filter") || q.has("$skiptoken")) return;
    const offset = Number(q.get("$skip") || 0);
    const limit = Number(q.get("$top") || 0);
    if (![offset, limit].every((n) => Number.isSafeInteger(n) && n >= 0)) return;
    return { name: match[2], offset, limit, base: url.origin + url.pathname.slice(0, url.pathname.indexOf(")/") + 2) };
  }

  function receive(page: PageRoute, body: unknown): void {
    if (extraNames.includes(page.name)) {
      optionalRecords.set(page.name, body);
      return;
    }
    const payload = body as { value?: unknown; "@odata.nextLink"?: unknown } | null;
    const rows = Array.isArray(body) ? (body as unknown[]) : payload?.value;
    if (!Array.isArray(rows) || rows.some((row) => !row || typeof (row as { id?: unknown }).id !== "string")) return;
    const hasMore = Boolean(payload?.["@odata.nextLink"] || (page.limit && rows.length >= page.limit));
    collections.get(page.name)!.set(page.offset, { rows: rows as Row[], hasMore });
    render();
  }

  interface PatchedXhr extends XMLHttpRequest {
    setRequestHeader: XMLHttpRequest["setRequestHeader"];
  }

  const open = XMLHttpRequest.prototype.open;
  XMLHttpRequest.prototype.open = function (this: PatchedXhr, method: string, url: string | URL, ...rest: unknown[]) {
    // `open` has overloads (2 or 5 arguments); forward exactly what the page passed.
    const result = (open as (...args: unknown[]) => void).call(this, method, url, ...rest);
    const page = route(url, method);
    // Bind read access to the same plan that returned the task list. Session
    // headers stay in this tab and are never serialized or logged.
    if (page?.name === "tasks") {
      const headers = new Headers();
      const setter = XMLHttpRequest.prototype.setRequestHeader;
      this.setRequestHeader = function (this: XMLHttpRequest, name: string, value: string) {
        if (sessionHeader.test(name)) headers.set(name, value);
        return setter.call(this, name, value);
      };
      this.addEventListener(
        "loadend",
        () => {
          delete (this as Partial<PatchedXhr>).setRequestHeader;
          if (this.status === 200 && route(this.responseURL, method)?.base === page.base) {
            historyClient = { base: page.base, headers, credentials: this.withCredentials ? "include" : "same-origin" };
          }
        },
        { once: true }
      );
    }
    if (page)
      this.addEventListener(
        "loadend",
        () => {
          if (this.status !== 200 || !route(this.responseURL, method)) return;
          try {
            receive(page, this.responseType === "json" ? (this.response as unknown) : (JSON.parse(this.responseText) as unknown));
          } catch {
            /* An unreadable page remains pending. */
          }
        },
        { once: true }
      );
    return result;
  } as typeof XMLHttpRequest.prototype.open;

  const fetch = window.fetch;
  window.fetch = function (this: unknown, input: RequestInfo | URL, init?: RequestInit) {
    // eslint-disable-next-line prefer-rest-params
    const promise = fetch.apply(this, arguments as unknown as [RequestInfo | URL, RequestInit?]);
    const request = input as Partial<Request>;
    const method = init?.method || request?.method || "GET";
    const page = route(request?.url || input, method);
    if (page)
      promise
        .then((response) => {
          if (response.status !== 200 || route(response.url, method)?.base !== page.base) return;
          if (page.name === "tasks") {
            const headers = new Headers();
            new Headers(init?.headers ?? request?.headers).forEach((value, name) => {
              if (sessionHeader.test(name)) headers.set(name, value);
            });
            historyClient = { base: page.base, headers, credentials: init?.credentials ?? request?.credentials ?? "same-origin" };
          }
          return response
            .clone()
            .json()
            .then((body: unknown) => receive(page, body));
        })
        .catch(() => {});
    return promise;
  };

  // Only count a collection as ready after its contiguous final page arrived.
  function rowsFor(pages: Map<number, { rows: Row[]; hasMore: boolean }>): Row[] | undefined {
    const rows: Row[] = [];
    let more = true;
    for (const [offset, page] of [...pages].sort((a, b) => a[0] - b[0])) {
      if (offset !== rows.length) return;
      rows.push(...page.rows);
      more = page.hasMore;
    }
    if (!more && new Set(rows.map((row) => row.id)).size === rows.length) return rows;
  }

  function indexed(rows: Row[], key: string): Map<unknown, Row[]> {
    const result = new Map<unknown, Row[]>();
    for (const row of rows) {
      if (!result.has(row[key])) result.set(row[key], []);
      result.get(row[key])!.push(row);
    }
    return result;
  }

  function noteText(notes: string): string {
    if (!/<(?:p|br|div|a|li|b|i|span|strong|em|ul|ol)\b/i.test(notes)) return notes;
    // Preserve the original markup as notesHtml as well as the readable Jira text.
    const entities: Record<string, string> = { nbsp: " ", amp: "&", quot: '"', lt: "<", gt: ">", apos: "'", "#39": "'" };
    return notes
      .replace(/<a\b[^>]*href=["'](https?:\/\/[^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi, "$2 ($1)")
      .replace(/<\/?(?:p|br|div|li)\b[^>]*>/gi, "\n")
      .replace(/<[^>]+>/g, "")
      .replace(/&(nbsp|amp|quot|lt|gt|apos|#39);/g, (_, e: string) => entities[e])
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  function errorText(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
  }

  async function readTaskHistory(id: string): Promise<Record<string, unknown>[]> {
    const client = historyClient!;
    const first = new URL("tasks(" + encodeURIComponent(id) + ")/taskHistories", client.base);
    const seen = new Set<string>();
    const events: Record<string, unknown>[] = [];
    let next: URL | null = first;
    while (next) {
      if (planIdFromUrl() !== planId) throw new Error("Plan changed");
      if (
        next.origin !== first.origin ||
        next.pathname.toLowerCase() !== first.pathname.toLowerCase() ||
        next.username ||
        next.password ||
        seen.has(next.href)
      )
        throw new Error("Unexpected continuation");
      seen.add(next.href);
      const response = await fetch.call(window, next, {
        method: "GET",
        headers: client.headers,
        credentials: client.credentials,
        redirect: "error",
        signal: AbortSignal.timeout(30000)
      });
      if (!response.ok) throw new Error("HTTP " + response.status);
      const payload = (await response.json()) as {
        value?: Array<Record<string, unknown> & { taskId?: string }>;
        "@odata.nextLink"?: string;
        pagetoken?: unknown;
        secondarypagetoken?: unknown;
      };
      if (!Array.isArray(payload.value) || payload.value.some((e) => e.taskId?.toLowerCase() !== id.toLowerCase()))
        throw new Error("Unexpected history response");
      events.push(...payload.value);
      const link = payload["@odata.nextLink"];
      if (!link && (payload.pagetoken || payload.secondarypagetoken)) throw new Error("Missing continuation link");
      next = link ? new URL(link, next) : null;
    }
    return events;
  }

  async function collectHistory(): Promise<void> {
    const data = render();
    if (!data || !historyClient || readingHistory) return;
    readingHistory = true;
    historyMessage = "";
    render();
    try {
      for (const task of data.tasks) {
        if (histories.get(task.id)?.state === "complete") continue;
        try {
          histories.set(task.id, { state: "complete", events: await readTaskHistory(task.id) });
        } catch (error) {
          const message = errorText(error);
          histories.set(task.id, { state: "failed", reason: message });
          // A shared session failure or throttle affects all subsequent cards.
          if (/HTTP (401|403|429|5\d\d)|Plan changed|Failed to fetch|Timeout/i.test(message)) {
            historyMessage = "Stopped at " + message + ". Retry to resume.";
            break;
          }
        }
        render();
      }
    } finally {
      readingHistory = false;
      render();
    }
  }

  function formatHistory(
    history: History | undefined,
    resources: Map<string, unknown>,
    actors: Map<string, unknown>,
    buckets: Map<string, unknown>
  ): History | { state: "unrequested" } {
    if (history?.state !== "complete") return history || { state: "unrequested" };
    return {
      state: "complete",
      events: history.events.map((event) => {
        let changes = event.details;
        if (typeof changes === "string") {
          try {
            changes = JSON.parse(changes);
          } catch {
            /* Keep original detail text. */
          }
        }
        const fields = (changes as { fields?: Record<string, unknown> } | undefined)?.fields;
        const bucket = fields?.bucketId as { previous?: string; updated?: string } | undefined;
        const assignees = Array.isArray(fields?.assignments)
          ? (fields.assignments as Array<Record<string, unknown> & { resourceId?: string }>).map((a) => ({
              ...a,
              resourceName: resources.get(a.resourceId?.toLowerCase() as string)
            }))
          : undefined;
        return {
          ...event,
          details: changes,
          actor: actors.get((event.userAadId as string | undefined)?.toLowerCase() as string),
          bucketChange: bucket
            ? {
                previous: buckets.get(bucket.previous?.toLowerCase() as string) || bucket.previous,
                updated: buckets.get(bucket.updated?.toLowerCase() as string) || bucket.updated
              }
            : undefined,
          assignments: assignees
        };
      })
    };
  }

  function buildExport(data: Records) {
    const group: Record<string, Map<unknown, Row[]>> = {};
    for (const name of ["checklistItems", "assignments", "labelassociations", "attachments", "goalAssociations"])
      group[name] = indexed(data[name], "taskId");
    const dependencies = indexed(data.links, "successorId");
    const lookup = (rows: Row[], field: string) => new Map<unknown, unknown>(rows.map((row) => [row.id, row[field]]));
    const buckets = lookup(data.buckets, "name"),
      resources = lookup(data.resources, "name");
    const labels = lookup(data.labels, "text"),
      sprints = lookup(data.sprints, "name"),
      goals = lookup(data.goals, "name");
    const byLowerId = (rows: Row[], id: string) =>
      new Map<string, unknown>(rows.filter((r) => r[id]).map((r) => [String(r[id]).toLowerCase(), r.name]));
    const historyResources = byLowerId(data.resources, "id"),
      actors = byLowerId(data.resources, "aadId");
    const historyBuckets = byLowerId(data.buckets, "id");
    const fields = data["tasks/fields"].filter((f) => f.custom && f.name);
    const tasks = data.tasks.map((t) => {
      const attached = (key: string) => group[key].get(t.id) || [];
      const checklist = [...attached("checklistItems")]
        .sort((a, b) => (a.order as number) - (b.order as number))
        .map((c) => ({ id: c.id, title: c.name, isChecked: c.completed ?? c.checked ?? null }));
      const notes = t.notes as string | undefined;
      const parent = t.parent as { id?: string } | undefined;
      return {
        id: t.id,
        plannerTaskId: t.plannerTaskId,
        title: t.name,
        description: noteText(notes || ""),
        notesHtml: notes?.includes("<") ? notes : undefined,
        bucket: buckets.get(t.bucketId),
        percentComplete: t.percentComplete,
        startDateTime: t.start,
        dueDateTime: t.finish,
        duration: t.duration,
        priority: ({ 1: "Urgent", 3: "High", 5: "Medium", 9: "Low" } as Record<string, string>)[String(t.priority)],
        outlineNumber: t.outlineNumber,
        parentId: parent?.id || t.parentId,
        isSummaryTask: t.summary,
        isMilestone: t.milestone,
        isCritical: t.critical,
        assignedTo: attached("assignments").map((a) => resources.get(a.resourceId) || a.resourceId),
        labels: attached("labelassociations").map((a) => labels.get(a.labelId) || a.labelId),
        checklist,
        customFields: Object.fromEntries(fields.map((f) => [f.name, t[f.id] ?? null])),
        attachments: attached("attachments"),
        history: formatHistory(histories.get(t.id), historyResources, actors, historyBuckets),
        predecessors: (dependencies.get(t.id) || []).map(({ predecessorId, linkType, delay, delayUnits }) => ({
          predecessorId,
          linkType,
          delay,
          delayUnits
        })),
        sprint: sprints.get(t.sprintId),
        goals: attached("goalAssociations").map((a) => goals.get(a.goalId) || a.goalId),
        conversationReferences: t.conversations,
        work: t.work,
        actualWork: t.actualWork,
        remainingWork: t.remainingWork
      };
    });
    const url = new URL(location.href);
    url.searchParams.delete("plannerJiraExport");
    return {
      serviceType: "planner",
      source: "planner-browser",
      exportedAt: new Date().toISOString(),
      plan: { id: planId, title: document.title || planId!, url: url.href },
      tasks,
      plannerRecords: { ...data, ...Object.fromEntries(optionalRecords) },
      coverage: {
        historyComplete: tasks.filter((t) => t.history.state === "complete").length,
        historyFailed: tasks.filter((t) => t.history.state === "failed").length,
        historyUnrequested: tasks.filter((t) => t.history.state === "unrequested").length,
        optionalCollectionsNotObserved: extraNames.filter((name) => !optionalRecords.has(name))
      }
    };
  }

  function render(): Records | undefined {
    if (!status) return;
    const data = Object.fromEntries([...collections].map(([name, pages]) => [name, rowsFor(pages)])) as Record<string, Row[] | undefined>;
    const pending = names.filter((name) => !data[name]);
    const changed = planIdFromUrl() !== planId;
    button.disabled = Boolean(changed || pending.length || !data.tasks!.length);
    status.textContent = changed
      ? "The plan changed. Start a new export from its toolbar popup."
      : pending.length
        ? "Waiting for Planner to load " + pending.join(", ") + ". Reload this export tab to retry."
        : data.tasks!.length + " cards and " + data.checklistItems!.length + " checklist items";
    const completed = [...histories.values()].filter((h) => h.state === "complete").length;
    const failed = [...histories.values()].filter((h) => h.state === "failed").length;
    historyButton.disabled = button.disabled || !historyClient || readingHistory || completed === data.tasks?.length;
    historyButton.textContent = readingHistory ? "Collecting history…" : histories.size ? "Resume task history" : "Collect all task histories";
    historyStatus.textContent = data.tasks
      ? "History collected for " +
        completed +
        " of " +
        data.tasks.length +
        " cards." +
        (failed ? " Failed: " + failed + "." : "") +
        (historyMessage ? " " + historyMessage : "")
      : "";
    return button.disabled ? undefined : (data as Records);
  }

  function mount(): void {
    const panel = document.createElement("aside");
    panel.style.cssText = "position:fixed;right:20px;bottom:20px;z-index:2147483647";
    const root = panel.attachShadow({ mode: "open" });
    const wrap = document.createElement("section");
    wrap.style.cssText =
      "box-sizing:border-box;width:min(340px,90vw);background:#fff;color:#172b4d;border:1px solid #acb9c9;border-radius:10px;padding:16px;box-shadow:0 4px 18px #0003;font:14px/1.45 system-ui,sans-serif";
    const heading = document.createElement("strong");
    heading.textContent = "Planner export for Jira";
    status = document.createElement("p");
    status.setAttribute("role", "status");
    button = document.createElement("button");
    button.textContent = "Download Jira Toolkit JSON";
    button.style.cssText = "padding:7px 14px;font:inherit;border-radius:5px;cursor:pointer";
    button.onclick = () => {
      const data = render();
      if (!data) return;
      const result = buildExport(data);
      const blob = URL.createObjectURL(new Blob([JSON.stringify(result, null, 2)], { type: "application/json" }));
      const link = document.createElement("a");
      link.href = blob;
      link.download = (result.plan.title.replace(/[^\w.-]+/g, "-").slice(0, 70) || planId) + "-planner-browser.json";
      link.click();
      setTimeout(() => URL.revokeObjectURL(blob), 60000);
    };
    historyButton = document.createElement("button");
    historyButton.style.cssText = button.style.cssText;
    historyButton.onclick = () => void collectHistory();
    historyStatus = document.createElement("p");
    historyStatus.setAttribute("role", "status");
    wrap.append(heading, status, historyButton, historyStatus, button);
    root.append(wrap);
    document.body.append(panel);
    render();
  }

  if (syncId) {
    const guid = /^[0-9a-f-]{36}$/i;
    syncGlobal.plannerJiraSync = async function (sessionId: string, operation: SyncOperation): Promise<unknown> {
      if (
        sessionId !== syncId ||
        planIdFromUrl() !== planId ||
        new URL(location.href).searchParams.get("plannerJiraSync") !== syncId
      ) {
        throw new Error("The bound Planner Premium plan changed.");
      }
      if (!historyClient) throw new Error("Planner has not opened the task session. Open Grid in the bound tab or reload it.");
      const { base, headers, credentials } = historyClient;
      async function request(path: string, { method = "GET", body }: { method?: string; body?: unknown } = {}): Promise<Record<string, unknown>> {
        const target = new URL(path, base + "/");
        const anchor = new URL(base);
        const relative = target.pathname.slice(anchor.pathname.length);
        if (
          target.origin !== anchor.origin ||
          !target.pathname.startsWith(anchor.pathname + "/") ||
          !/^\/(?:tasks\/?|buckets\/?|labels\/?|labels\([0-9a-f-]{36}\)|labelassociations\/?|labelassociations\([0-9a-f-]{36}\)|checklistItems\/?|checklistItems\([0-9a-f-]{36}\)|tasks\([0-9a-f-]{36}\)(?:\/checklistItems(?:\([0-9a-f-]{36}\))?)?)$/i.test(
            relative
          )
        ) {
          throw new Error("Planner returned a URL outside the bound plan.");
        }
        const requestHeaders = new Headers(headers);
        if (body) requestHeaders.set("Content-Type", "application/json");
        const response = await fetch.call(window, target.href, {
          method,
          headers: requestHeaders,
          credentials,
          redirect: "error",
          signal: AbortSignal.timeout(12000),
          ...(body ? { body: JSON.stringify(body) } : {})
        });
        if (!response.ok) {
          const problem = (await response.json().catch(() => ({}))) as { error?: { code?: unknown }; code?: unknown };
          const code = String(problem?.error?.code ?? problem?.code ?? "")
            .replace(/[^\w.-]/g, "")
            .slice(0, 80);
          throw new Error(`Planner ${method} ${relative} failed (HTTP ${response.status}${code ? ", " + code : ""}).`);
        }
        if (response.status === 204) return {};
        return (await response.json()) as Record<string, unknown>;
      }
      async function list(path: string): Promise<Row[]> {
        const rows: Row[] = [];
        const seen = new Set<string>();
        let cursor: string | undefined = path;
        do {
          if (seen.has(cursor) || rows.length > 10000) throw new Error("Planner repeated a collection page.");
          seen.add(cursor);
          const data = await request(cursor);
          const page = Array.isArray(data) ? (data as unknown[]) : data.value;
          if (!Array.isArray(page)) throw new Error("Planner did not return a collection.");
          rows.push(...(page as Row[]));
          cursor = data["@odata.nextLink"] as string | undefined;
        } while (cursor);
        if (new Set(rows.map((row) => row.id)).size !== rows.length) throw new Error("Planner returned duplicate rows.");
        return rows;
      }
      const taskDetails = (task: Record<string, unknown>) => ({
        id: task.id,
        name: task.name,
        bucketId: task.bucketId ?? (task.bucket as { id?: unknown } | undefined)?.id ?? null,
        notes: typeof task.notes === "string" ? task.notes : "",
        parentId: task.parentId ?? (task.parent as { id?: unknown } | undefined)?.id ?? null,
        start: task.start ?? null,
        finish: task.finish ?? null
      });
      const checklistDetails = (item: Row) => ({
        id: item.id,
        taskId: item.taskId,
        name: item.name,
        completed: item.completed ?? item.checked ?? false
      });
      const checklists = async () => (await list("checklistItems")).map(checklistDetails);
      const isGuid = (value: unknown): value is string => typeof value === "string" && guid.test(value);
      switch (operation.type) {
        case "read": {
          const [tasks, buckets, checks] = await Promise.all([list("tasks/"), list("buckets"), checklists()]);
          return {
            planId,
            tasks: tasks.map(taskDetails),
            buckets: buckets.map((bucket) => ({ id: bucket.id, name: bucket.name })),
            checklists: checks
          };
        }
        case "readTask":
          if (!isGuid(operation.taskId)) break;
          return taskDetails(await request("tasks(" + operation.taskId + ")"));
        case "readChecklists":
          return checklists();
        case "readLabels": {
          const [labels, associations] = await Promise.all([list("labels"), list("labelassociations")]);
          return {
            labels: labels.map(({ id, text, color, colorIndex }) => ({ id, text, color, colorIndex })),
            associations: associations.map(({ id, labelId, taskId }) => ({ id, labelId, taskId }))
          };
        }
        case "nameLabel":
          if (!isGuid(operation.labelId) || typeof operation.name !== "string" || !operation.name.trim() || operation.name.length > 50) break;
          return request("labels(" + operation.labelId + ")", { method: "PATCH", body: { text: operation.name } });
        case "addLabel":
          if (!isGuid(operation.taskId) || !isGuid(operation.labelId)) break;
          return request("labelassociations", { method: "POST", body: { taskId: operation.taskId, labelId: operation.labelId } });
        case "removeLabel":
          if (!isGuid(operation.associationId)) break;
          return request("labelassociations(" + operation.associationId + ")", { method: "DELETE" });
        case "createChecklist":
        case "updateChecklist": {
          const { parentId, checklistId, title, complete } = operation;
          if (!isGuid(parentId) || typeof title !== "string" || !title.trim() || title.length > 255 || typeof complete !== "boolean") break;
          const body = { name: title, completed: complete };
          if (operation.type === "createChecklist") {
            return request("tasks(" + parentId + ")/checklistItems", { method: "POST", body });
          }
          if (!isGuid(checklistId)) break;
          return request("tasks(" + parentId + ")/checklistItems(" + checklistId + ")", { method: "PATCH", body });
        }
        case "removeLegacyTask":
          if (!isGuid(operation.taskId)) break;
          return request("tasks(" + operation.taskId + ")", { method: "DELETE" });
        case "renameLegacyTask":
          if (!isGuid(operation.taskId) || typeof operation.title !== "string" || !operation.title.trim() || operation.title.length > 255)
            break;
          return request("tasks(" + operation.taskId + ")", { method: "PATCH", body: { name: operation.title } });
        case "scheduleTask": {
          const { taskId, start, finish } = operation;
          const date = /^\d{4}-\d{2}-\d{2}$/;
          if (!isGuid(taskId) || (!start && !finish) || (start && !date.test(start)) || (finish && !date.test(finish))) break;
          const body = { ...(start ? { start: start + "T16:00:00Z" } : {}), ...(finish ? { finish: finish + "T23:00:00Z" } : {}) };
          return request("tasks(" + taskId + ")", { method: "PATCH", body });
        }
        case "createBucket":
          if (typeof operation.name !== "string" || !operation.name.trim() || operation.name.length > 100) break;
          return request("buckets", { method: "POST", body: { name: operation.name } });
        case "createTask":
        case "updateTask": {
          const { title, bucketId, notes } = operation;
          if (typeof title !== "string" || !title.trim() || title.length > 255 || !isGuid(bucketId) || typeof notes !== "string" || notes.length > 12000)
            break;
          const body = { name: title, bucketId, notes };
          if (operation.type === "updateTask") {
            if (!isGuid(operation.taskId)) break;
            return request("tasks(" + operation.taskId + ")", { method: "PATCH", body });
          }
          const url = new URL(operation.issueUrl as string);
          if (url.protocol !== "https:" || url.username || url.password || !/^\/browse\/[A-Z][A-Z0-9_]*-\d+$/.test(url.pathname)) break;
          return request("tasks/", { method: "POST", body });
        }
      }
      throw new Error("Invalid Planner Premium sync operation.");
    };
  } else if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", mount, { once: true });
  else mount();
})();

export {};
