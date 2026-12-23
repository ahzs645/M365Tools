import type { PanelModule } from "../../../sidepanel/types.ts";
import { OUTLOOK_MAIL_HOME, OUTLOOK_ORIGINS, outlookMailUrl } from "../site.ts";

const tool: PanelModule["tools"][number] = {
  id: "outlook-mail",
  title: "Outlook Mail",
  subtitle: "Connect Outlook on the web for read-only mail tools.",
  searchTerms: "outlook mail email inbox search",
  icon: '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="3"/><path d="m4 7 8 6 8-6"/></svg>'
};

export const outlookPanel: PanelModule = {
  module: "outlook",
  tools: [tool],
  mount(context) {
    const grant = document.querySelector<HTMLButtonElement>("#outlook-grant")!;
    const status = document.querySelector<HTMLElement>("#outlook-connection")!;
    document.querySelector<HTMLAnchorElement>("#outlook-open")!.href = OUTLOOK_MAIL_HOME;
    async function refresh() {
      const tab = await context.activeTab();
      const url = outlookMailUrl(tab?.url);
      const origin = (url ?? new URL(OUTLOOK_MAIL_HOME)).origin + "/*";
      const allowed = await chrome.permissions.contains({ origins: [origin] });
      grant.dataset.origin = origin;
      grant.hidden = allowed;
      status.textContent = allowed
        ? url ? "Outlook access is available in this tab." : "Open Outlook and sign in to use mail tools."
        : "Grant Chrome access to the Outlook website before reading mail.";
    }

    grant.addEventListener("click", () => {
      const origin = grant.dataset.origin;
      if (!origin || !OUTLOOK_ORIGINS.includes(origin)) return;
      void chrome.permissions.request({ origins: [origin] }).then(refresh, error => {
        status.textContent = error instanceof Error ? error.message : "Chrome could not grant Outlook access.";
      });
    });
    tool.onOpen = () => void refresh();
    context.onActiveTabChanged(() => {
      if (context.currentTool() === tool.id) void refresh();
    });
  }
};
