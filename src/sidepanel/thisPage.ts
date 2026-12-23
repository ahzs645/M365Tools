import { outlookMailUrl } from "../modules/outlook/site.ts";
import { siteOfPage } from "../modules/sharepoint/extraction.ts";
import type { PanelContext } from "./types.ts";
import { formatError } from "../core/errors.ts";
import { isPlannerUrl, plannerMessage, PREMIUM_PLAN_URL, type PlannerPageSummary } from "../modules/planner/protocol.ts";
import { classifyUrl, teamsMessage, sharepointMessage, type ChatStateReply, type TranscriptStatusReply, type RecordingInfoReply } from "../modules/teams/protocol.ts";
import { ackFailed, element, unreachableMessage } from "../modules/teams/panel/tabSupport.ts";
import { extractChatFromLauncher } from "../modules/teams/panel/index.ts";
import { directoryPortal } from "../modules/teams/pages/org/portal.ts";
import { saveTranscript } from "../modules/sharepoint/panel/index.ts";
import { openJiraExport } from "../modules/planner/panel/index.ts";

interface PageAction {
  label: string;
  run(): void | Promise<void>;
}

async function describePage(ctx: PanelContext, tab: chrome.tabs.Tab | undefined) {
  const modules = ctx.settings().modules;
  const tabId = tab?.id;
  const site = classifyUrl(tab?.url).site;
  const portal = directoryPortal(tab?.url);
  const actions: PageAction[] = [];
  let name = "";
  let identity = tab?.url ?? "";
  const add = (label: string, run: PageAction["run"]) => actions.push({ label, run });
  const tool = (label: string, id: string) => add(label, () => ctx.openTool(id));

  if (modules.teams && portal) {
    name = portal;
    add("Org explorer", () => ctx.openPage("teams", "org"));
  } else if (tabId !== undefined && modules.outlook && outlookMailUrl(tab?.url)) {
    name = "Outlook Mail";
    tool("Outlook Mail tools", "outlook-mail");
  } else if (tabId !== undefined && tab && modules.planner && isPlannerUrl(tab.url)) {
    const reply = await ctx.sendToTab<PlannerPageSummary>(tabId, plannerMessage("getPageSummary"), { frameId: 0 });
    const page = reply.ok ? reply.response : undefined;
    identity += page?.id ?? "";
    if (page?.serviceType === "todo" || tab.url?.startsWith("https://to-do.office.com/")) {
      name = page?.name || "Microsoft To Do";
      tool("Export tasks", "planner-export");
    } else if (PREMIUM_PLAN_URL.test(tab.url ?? "")) {
      name = page?.name || tab.title || "Planner Premium";
      add("Export plan for Jira", () => openJiraExport(tab));
      tool("Review a Jira export", "planner-jira-review");
      add("Leadership view", () => ctx.openPage("planner", "leadership", { tab: String(tabId) }));
    } else if (page?.planType === "basic" && page.id) {
      name = page.name || tab.title || "Planner Basic";
      tool("Export plan", "planner-export");
      tool("Add task", "planner-add-task");
    }
  } else if (tabId !== undefined && site !== "other" && (modules.teams || modules.sharepoint)) {
    const chatOn = modules.teams && site === "teams";
    const [state, status, info, top] = await Promise.all([
      chatOn && ctx.sendToTab<ChatStateReply>(tabId, teamsMessage("getState"), { frameId: 0 }),
      modules.sharepoint && ctx.sendToTab<TranscriptStatusReply>(tabId, sharepointMessage("getTranscriptStatus")),
      modules.sharepoint && ctx.sendToTab<RecordingInfoReply>(tabId, sharepointMessage("getRecordingInfo")),
      modules.sharepoint && site === "teams" && ctx.sendToTab<Pick<TranscriptStatusReply, "recap" | "series">>(tabId, sharepointMessage("getRecapContext"), { frameId: 0 })
    ]);
    const chat = state && state.ok ? state.response : undefined;
    const transcript = status && status.ok ? status.response : undefined;
    const recording = info && info.ok ? info.response : undefined;
    const recap = top && top.ok ? top.response : undefined;
    const series = recap?.series || transcript?.series;
    const meetingPage = series || recap?.recap || transcript?.recap || recording?.isVideoPage;
    const standalonePlayer = recording?.hasPlayer && !chat?.chatOpen && !chat?.calendar;
    if (meetingPage || standalonePlayer || (site === "stream" && transcript?.available)) {
      name = recording?.file?.name || (chat?.chatOpen && chat.currentChat) || recording?.title || tab?.title || "Meeting recap";
      if (transcript?.available) {
        for (const [label, format] of [["Copy transcript", "copy"], ["Download subtitles", "vtt"]] as const) {
          add(label, async () => ctx.toast("success", label, await saveTranscript(tabId, format)));
        }
      }
      const method = recording?.modules?.find(m => m.available);
      if (method) add("Download recording", async () => {
        const reply = await ctx.sendToTab(tabId, sharepointMessage("downloadVideo", { data: { method: method.name } }));
        if (ackFailed(reply)) throw new Error(unreachableMessage(reply));
        ctx.toast("success", "Recording download started", "Progress is shown on the recording page.");
      });
      if (series) add("Series transcripts", async () => {
        const reply = await ctx.sendToTab(tabId, sharepointMessage("startBatchTranscript"));
        if (ackFailed(reply)) throw new Error(unreachableMessage(reply));
        ctx.toast("success", "Series transcripts", "The transcript panel is open on the meeting page.");
      });
      if (!actions.length) tool("Check transcript status", "sharepoint-transcript");
    } else if (chat?.calendar) {
      name = "Teams Calendar";
    } else if (chat?.chatOpen && chat.currentChat && !/^no chat (open|selected)$/i.test(chat.currentChat)) {
      name = chat.currentChat;
      add("Extract this chat", async () => {
        ctx.openTool("teams-chat-export");
        await extractChatFromLauncher(tabId);
      });
      add("History limits", () => {
        ctx.openTool("teams-chat-export");
        const settings = element<HTMLDetailsElement>("teams-advanced");
        settings.open = true;
        settings.scrollIntoView({ block: "nearest" });
      });
    }
    const spSite = modules.sharepoint && siteOfPage(tab?.url);
    if (spSite) {
      if (!name) name = tab?.title || spSite;
      tool("Browse lists & libraries", "sharepoint-lists");
    }
    if (chatOn) {
      add("My meetings", () => ctx.openPage("teams", "meetings", { tab: String(tabId) }));
      tool("Recently saved chats", "teams-chat-viewer");
    }
  }
  const quickAccess = actions.length === 0;
  if (quickAccess) {
    if (modules.teams) {
      add("Chat viewer", () => ctx.openPage("teams", "results"));
      tool("Recently saved chats", "teams-chat-viewer");
    }
    if (modules.planner) tool("Recent Planner exports", "planner-results");
  }
  return { name, identity, tabId, actions, quickAccess };
}

export function mountThisPage(ctx: PanelContext, visible: () => boolean) {
  const section = element("this-page");
  const title = element("this-page-name");
  const buttons = element("this-page-actions");
  let version = 0;
  let snapshot = "";
  let busy = false;
  let pending = false;
  const read = async () => describePage(ctx, await ctx.activeTab());
  const key = (page: Awaited<ReturnType<typeof read>>) =>
    JSON.stringify([page.tabId, page.identity, page.name, page.actions.map(a => a.label)]);

  async function refresh(invalidate = false) {
    if (invalidate) {
      version++;
      pending = false;
      snapshot = "";
      section.hidden = true;
    }
    if (!visible() || pending) return;
    const start = version;
    pending = true;
    try {
      const page = await read();
      if (version !== start || !visible()) return;
      const signature = key(page);
      if (signature === snapshot) return;
      snapshot = signature;
      element("this-page-heading").textContent = page.quickAccess ? "Quick access" : "This page";
      title.textContent = page.name;
      title.hidden = !page.name;
      buttons.replaceChildren(...page.actions.map(({ label }, index) => {
        const button = document.createElement("button");
        button.type = "button";
        button.className = "button " + (index === 0 ? "button--primary" : "button--subtle");
        button.textContent = label;
        button.addEventListener("click", async () => {
          if (busy) return;
          busy = true;
          button.setAttribute("aria-busy", "true");
          try {
            const current = await read();
            if (version !== start || !visible() || key(current) !== signature) {
              await refresh(true);
              return;
            }
            await current.actions[index].run();
          } catch (error) {
            ctx.toast("error", label, formatError(error));
          } finally {
            busy = false;
            button.removeAttribute("aria-busy");
          }
        });
        return button;
      }));
      section.hidden = !page.actions.length;
    } finally {
      if (version === start) pending = false;
    }
  }
  const update = () => void refresh(true).catch(console.error);
  document.addEventListener("visibilitychange", update);
  ctx.onActiveTabChanged(update);
  ctx.onSettingsChanged(update);
  window.setInterval(() => { if (visible()) void refresh().catch(console.error); }, 2500);
  return update;
}
