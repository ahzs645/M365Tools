import { connectionCheck, openServicePage } from "../../../background/servicePages.ts";
import type { McpToolHandler } from "../../../background/types.ts";
import { matchingTabs, optionalInt } from "../../teams/mcp/shared.ts";
import { inspectOutlookMail } from "../page.ts";
import { outlookMailUrl } from "../site.ts";

const accessHelp = "Open M365 Tools → Outlook Mail and choose Grant Outlook access for this Chrome profile.";
const activeSearches = new Set<number>();

async function hasAccess(origin: string) {
  return chrome.permissions.contains({ origins: [origin + "/*"] });
}

async function readOutlook(input: Record<string, unknown>, action: "snapshot" | "message" | "search") {
  const tabId = optionalInt(input, "tabId", { min: 0, max: Number.MAX_SAFE_INTEGER });
  if (tabId === undefined) throw new Error("Choose an Outlook tab with outlook_list_tabs or outlook_open_page.");
  const tab = await chrome.tabs.get(tabId);
  const url = outlookMailUrl(tab.pendingUrl ? undefined : tab.url);
  if (!url) throw new Error("The selected tab is not a signed-in Outlook Mail page.");
  const check = connectionCheck("outlook");
  if (!await hasAccess(url.origin)) throw new Error(accessHelp);
  check();
  const limit = optionalInt(input, "limit", { min: 1, max: 50, fallback: 25 })!;

  async function inspect(operation: "snapshot" | "message" | "search", query?: string) {
    check();
    const [frame] = await chrome.scripting.executeScript({
      target: { tabId: tabId!, frameIds: [0] },
      world: "ISOLATED", func: inspectOutlookMail, args: query === undefined ? [url!.origin, limit, operation] : [url!.origin, limit, operation, query]
    });
    check();
    return frame?.result;
  }

  if (action === "message") {
    const result = await inspect("message");
    if (!result?.message) throw new Error("Open a message in Outlook's reading pane, then retry.");
    return { tabId, ...result.message };
  }
  const initial = await inspect("snapshot");
  if (!initial?.ready) throw new Error("Open your signed-in Outlook inbox and wait for the mail view to load.");
  if (action === "snapshot") {
    if (!initial.messageListVisible && !initial.noMatches) throw new Error("Open an Outlook folder or search results before reading messages.");
    return { tabId, ...initial };
  }

  const query = typeof input.query === "string" ? input.query.trim() : "";
  if (!query || query.length > 300) throw new Error("Enter an Outlook search query of up to 300 characters.");
  if (activeSearches.has(tabId)) throw new Error("An Outlook search is already running in this tab.");
  activeSearches.add(tabId);
  try {
    const started = await inspect("search", query);
    if (!started?.submitted) throw new Error("Use Outlook's search box, then call outlook_list_messages.");
    const originalRows = JSON.stringify(initial.messages);
    const deadline = Date.now() + 8_000;
    let sawLoading = false;
    do {
      const result = await inspect("snapshot");
      sawLoading ||= !!result?.loading;
      const changed = !!result && (!initial.searching || sawLoading ||
        result.noMatches !== initial.noMatches || JSON.stringify(result.messages) !== originalRows);
      if (result?.searching && !result.loading && changed &&
          (result.displayedQuery === query || result.displayedQuery === null) &&
          (result.noMatches || result.messages?.length)) {
        return { tabId, status: "ready", query, ...result };
      }
      await new Promise(resolve => setTimeout(resolve, 250));
    } while (Date.now() < deadline);
    return { tabId, status: "search_unverified", message: "Finish the search in Outlook, then call outlook_list_messages." };
  } finally {
    activeSearches.delete(tabId);
  }
}

export const outlookHandlers: Record<string, McpToolHandler> = {
  async outlook_list_tabs() {
    const tabs = await matchingTabs(url => !!outlookMailUrl(url));
    return { tabs: await Promise.all(tabs.map(async tab => {
      const url = outlookMailUrl(tab.url)!;
      return { tabId: tab.id, origin: url.origin, active: !!tab.active, access: await hasAccess(url.origin) };
    })) };
  },
  outlook_open_page: input => openServicePage("outlook", input),
  outlook_list_messages: input => readOutlook(input, "snapshot"),
  outlook_search_mail: input => readOutlook(input, "search"),
  outlook_read_open_message: input => readOutlook(input, "message")
};
