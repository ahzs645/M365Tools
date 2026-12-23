import type { Result } from "../../../core/messages.ts";
import type { PanelModule, PanelTool } from "../../../sidepanel/types.ts";

const tool: PanelTool = {
  id: "excel-workbooks",
  title: "Shared workbooks",
  subtitle: "Check or stop read-only Excel sharing.",
  searchTerms: "Office.js sheets ranges formulas links MCP",
  icon: '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18M3 14h18M10 9v11"/></svg>'
};

export const excelPanel: PanelModule = {
  module: "excel",
  tools: [tool],
  mount(context) {
    document.querySelector("#excel-id")!.textContent = chrome.runtime.id;
    const books = document.querySelector("#excel-books")!;
    async function update(action = "list") {
      try {
        const result = await context.sendToBackground<Result<{ workbooks: string[] }>>({ module: "excel", action });
        if (!result.ok) throw new Error();
        books.textContent = result.data.workbooks.join(" · ") || "No workbooks shared.";
      } catch { books.textContent = "Unable to check sharing. Verify the Excel module and refresh."; }
    }
    tool.onOpen = () => void update();
    tool.onClose = () => books.replaceChildren();
    document.querySelector("#excel-refresh")!.addEventListener("click", () => void update());
    document.querySelector("#excel-stop")!.addEventListener("click", () => void update("stopSharing"));
  }
};
