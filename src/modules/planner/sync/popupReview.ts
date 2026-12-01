/**
 * "Review a Jira export" in the Planner side panel (was the popup's Jira
 * review). Compares a Jira JSON or CSV export with the Planner Premium plan in
 * the active tab, shows a summary, and opens the full sync workspace.
 *
 * The Planner panel shows this only on a Planner Premium plan and calls
 * {@link mountPopupReview} once with the element to render into.
 */
import { formatError } from "../../../core/errors.ts";
import type { PanelContext } from "../../../sidepanel/types.ts";
import { plannerMessage } from "../protocol.ts";
import { fromJiraCsv } from "./jira-csv.ts";
import type { ImportSummary } from "./review-summary.ts";

type Reply<T> = { ok: true; data: T } | { ok: false; error?: string } | undefined;

interface PopupPreview {
  reviewId: string;
  planId: string;
  summary: ImportSummary;
}

function element<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  props: Partial<HTMLElementTagNameMap[K]> = {},
  ...children: Array<Node | string>
): HTMLElementTagNameMap[K] {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...children);
  return node;
}

function field(id: string, label: string, input: HTMLInputElement): HTMLDivElement {
  input.id = id;
  input.classList.add("input");
  return element("div", { className: "field" }, element("label", { className: "field__label", htmlFor: id }, label), input);
}

export function mountPopupReview(root: HTMLElement, context: PanelContext): void {
  const file = element("input", { type: "file", accept: ".json,.csv,application/json,text/csv" });
  const origin = element("input", { type: "url", placeholder: "https://example.atlassian.net" });
  const projectId = element("input", { inputMode: "numeric" });
  const timeZone = element("input", { value: Intl.DateTimeFormat().resolvedOptions().timeZone });
  const csvFields = element(
    "div",
    { className: "field-group", hidden: true },
    field("planner-jira-origin", "Jira site origin", origin),
    field("planner-jira-project-id", "Jira project ID", projectId),
    field("planner-jira-time-zone", "Jira CSV time zone", timeZone)
  );
  const previewButton = element("button", { type: "button", className: "button button--primary", disabled: true }, "Preview import");
  const status = element("p", { className: "flow-status" });
  status.setAttribute("role", "status");
  const counts = element("dl", { hidden: true });
  // Laid out as a grid only while shown: an inline `display` would override `hidden`.
  const showCounts = (show: boolean) => {
    counts.hidden = !show;
    counts.style.display = show ? "grid" : "";
  };
  Object.assign(counts.style, {
    gridTemplateColumns: "1fr auto",
    gap: "4px 12px",
    margin: "0",
    fontSize: "var(--mt-font-size-200)"
  });
  const examples = element("ul", { className: "utility-card__list", hidden: true });
  const workspaceButton = element("button", { type: "button", className: "button button--secondary" }, "Open import workspace");
  const details = element(
    "details",
    { className: "flow-disclosure" },
    element("summary", {}, "Review a Jira export"),
    field("planner-jira-import-file", "Jira export", file),
    csvFields,
    previewButton,
    status,
    counts,
    examples
  );
  root.replaceChildren(details, element("div", { className: "button-row" }, workspaceButton));

  let reviewId: string | undefined;
  let reviewTabId: number | undefined;
  const csv = () => !!file.files?.[0]?.name.toLowerCase().endsWith(".csv");

  function resetReview() {
    reviewId = undefined;
    reviewTabId = undefined;
    showCounts(false);
    examples.hidden = true;
    workspaceButton.textContent = "Open import workspace";
  }

  context.onActiveTabChanged((tab) => {
    if (reviewTabId !== undefined && tab?.id !== reviewTabId) {
      resetReview();
      status.textContent = "";
    }
  });

  file.addEventListener("change", () => {
    resetReview();
    csvFields.hidden = !csv();
    previewButton.disabled = !file.files?.length;
    status.textContent = "";
  });

  previewButton.addEventListener("click", async () => {
    const selected = file.files?.[0];
    if (!selected || selected.size > 5_000_000) {
      status.textContent = "Choose a Jira export under 5 MB.";
      return;
    }
    resetReview();
    previewButton.disabled = file.disabled = workspaceButton.disabled = true;
    status.textContent = "Comparing the export with this Planner plan…";
    try {
      const tab = await context.activeTab();
      if (tab?.id === undefined) throw new Error("Start from the destination Planner Premium plan.");
      const text = await selected.text();
      const snapshot = csv()
        ? fromJiraCsv(text, origin.value.trim(), projectId.value.trim(), timeZone.value.trim())
        : JSON.parse(text);
      const result = await context.sendToBackground<Reply<PopupPreview>>(
        plannerMessage("plannerSync:popupPreview", { tabId: tab.id, snapshot, fileName: selected.name })
      );
      if (!result?.ok) throw new Error((result && !result.ok && result.error) || "The Planner extension did not respond.");
      const { summary } = result.data;
      counts.replaceChildren();
      for (const [label, value] of [
        ["New cards", summary.newCards],
        ["Existing card changes", summary.existingCards],
        ["Checklist changes", summary.checklistChanges],
        ["Needs review", summary.needsReview],
        ["Unchanged", summary.unchanged],
        ["Excluded", summary.exclusions.count],
        ["Excluded cards already on the plan", summary.exclusions.existingCards]
      ] as const) {
        const count = element("dd", { textContent: String(value) });
        Object.assign(count.style, { margin: "0", fontWeight: "600", fontVariantNumeric: "tabular-nums" });
        counts.append(element("dt", { textContent: label }), count);
      }
      examples.replaceChildren(
        ...summary.examples.map((row) => element("li", { textContent: `${row.key} · ${row.title} · ${row.description}` }))
      );
      showCounts(true);
      examples.hidden = !summary.examples.length;
      reviewId = result.data.reviewId;
      reviewTabId = tab.id;
      workspaceButton.textContent = "Open full review";
      status.textContent = "Open the full review to select changes or compare dates and labels.";
    } catch (error) {
      status.textContent = formatError(error);
    } finally {
      previewButton.disabled = file.disabled = workspaceButton.disabled = false;
    }
  });

  workspaceButton.addEventListener("click", async () => {
    try {
      const tab = await context.activeTab();
      if (tab?.id === undefined) throw new Error("Start from the destination Planner Premium plan.");
      const query: Record<string, string> = { tab: String(tab.id) };
      if (reviewId && reviewTabId === tab.id) query.review = reviewId;
      await context.openPage("planner", "sync", query);
    } catch (error) {
      status.textContent = formatError(error);
    }
  });
}
