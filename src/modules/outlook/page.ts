/** Runs in the selected Outlook tab's isolated world. Keep helpers local to this function. */
export function inspectOutlookMail(expectedOrigin: string, limit: number, action: "snapshot" | "search" | "message", query?: string) {
  if (location.origin !== expectedOrigin || !/^\/mail(?:\/|$)/i.test(location.pathname)) return null;
  const visible = (node: Element) => node.getClientRects().length > 0 && !node.closest('[aria-hidden="true"],[hidden]');
  const first = <T extends HTMLElement>(selector: string, parent: ParentNode = document) =>
    Array.from(parent.querySelectorAll<T>(selector)).find(visible);
  const clean = (value?: string | null, max = 800) => value?.trim().slice(0, max) || null;
  const named = (selector: string, parent: ParentNode) => clean(first(selector, parent)?.innerText);

  const findSearchInput = () => first<HTMLInputElement>(
    '#searchBoxId-Mail input, input[role="searchbox"], input[type="search"], input[aria-label="Search" i], input[aria-label="Search box" i], input[data-testid="search-input"]'
  );
  const searchInput = findSearchInput();
  const pane = first('[data-app-section="SearchResults"], [data-testid="search-results"], [aria-label="Search results" i]');
  const list = first('[data-app-section="MessageList"], [data-testid="message-list"], [aria-label="Message list" i]', pane ?? document) ?? pane;
  // Current Outlook web uses the same /mail/ route and displays a Results heading inside the inbox region.
  const heading = list && Array.from(list.querySelectorAll<HTMLElement>('[role="heading"], h1, h2'))
    .some(node => visible(node) && /^(?:search results|top results|all results|results)$/i.test(node.innerText.trim()));
  const searching = !!pane || !!heading || /\/search(?:\/|$)/i.test(location.pathname);
  const folder = named('[data-testid="folder-title"], [data-app-section="MessageList"] [role="heading"], [aria-label="Message list" i] h1', document);
  const displayedQuery = clean(searchInput?.value, 500);
  const ready = !!(searchInput || list) && !first('input[type="password"]');
  const noMatches = searching && /\b(?:no results|we couldn.t find any|no matches)\b/i.test((pane ?? list)?.innerText.slice(0, 200) ?? "");
  const loading = !!list?.closest('[aria-busy="true"]') || !!(list && first('[role="progressbar"]', list));

  if (action === "search") {
    if (!searchInput || !query) return { ready, searching, submitted: false };
    searchInput.focus();
    searchInput.click();
    const target = findSearchInput();
    if (!target) return { ready, searching, submitted: false };
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value")?.set;
    if (!setter) return { ready, searching, submitted: false };
    setter.call(target, query);
    target.dispatchEvent(new InputEvent("input", { bubbles: true, data: query, inputType: "insertText" }));
    const form = target.closest("form");
    const button = first<HTMLButtonElement>('button[type="submit"],button[aria-label="Search" i]', form ?? target.closest('[role="search"]') ?? target);
    if (button && !button.disabled) button.click();
    else {
      target.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", code: "Enter", bubbles: true, cancelable: true }));
      target.dispatchEvent(new KeyboardEvent("keyup", { key: "Enter", code: "Enter", bubbles: true }));
    }
    return { ready, searching, submitted: true };
  }

  if (action === "message") {
    const reader = first('[data-app-section="ReadingPane"], [data-testid="reading-pane"], [aria-label="Reading pane" i]');
    const body = reader && first('[data-testid="message-body"], [role="document"]', reader);
    return {
      ready, searching,
      message: body ? {
        subject: named('[role="heading"], h1, h2, [data-testid="message-subject"]', reader),
        text: clean(body.innerText, 12_000),
        truncated: body.innerText.trim().length > 12_000
      } : null
    };
  }

  const rowSelector = '[role="option"], [role="row"], [data-testid="message-row"]';
  const rows = list ? [...list.querySelectorAll<HTMLElement>(rowSelector)].filter(row =>
    visible(row) && !row.parentElement?.closest(rowSelector) && !row.querySelector('[role="columnheader"]')
  ) : [];
  const messages = rows.slice(0, limit).flatMap(row => {
    const label = clean(row.getAttribute("aria-label") ?? row.innerText);
    if (!label) return [];
    const time = row.querySelector("time");
    return [{
      label,
      subject: named('[data-testid="message-subject"], [data-app-section="Subject"]', row),
      sender: named('[data-testid="message-sender"], [data-app-section="Sender"]', row),
      received: clean(time?.getAttribute("datetime") ?? time?.textContent, 100)
    }];
  });
  return { ready, searching, loading, noMatches, folder, displayedQuery, messageListVisible: !!list, messages, truncated: rows.length > limit };
}

export type OutlookPage = NonNullable<ReturnType<typeof inspectOutlookMail>>;
