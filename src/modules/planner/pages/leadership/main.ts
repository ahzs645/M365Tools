/**
 * Planner leadership view (src/modules/planner/pages/leadership/index.html),
 * opened from the Planner side panel with `?tab=<Planner tab id>`.
 */
import { formatError } from "../../../../core/errors.ts";
import { sendToBackground } from "../../../../shared/chrome.ts";
import { plannerMessage } from "../../protocol.ts";
import type { LeadershipView } from "../../sync/leadership.ts";
import type { SyncTarget } from "../../sync/worker.ts";

type Reply<T> = { ok: true; data: T } | { ok: false; error?: string } | undefined;
type View = LeadershipView & { planId: string; title?: string; url?: string };

const tabId = Number(new URL(location.href).searchParams.get("tab"));
const refresh = document.getElementById("refresh") as HTMLButtonElement;
const status = document.getElementById("status") as HTMLElement;
const plan = document.getElementById("plan") as HTMLAnchorElement;
const table = document.querySelector("table") as HTMLTableElement;

async function send<T>(action: "connect" | "leadership"): Promise<T> {
  const result = await sendToBackground<Reply<T>>(plannerMessage(`plannerSync:${action}`, { tabId }));
  if (!result?.ok) throw new Error((result && !result.ok && result.error) || "The Planner extension did not respond.");
  return result.data;
}

async function load() {
  refresh.disabled = true;
  status.textContent = "Loading Planner cards…";
  try {
    const bound = await send<SyncTarget>("connect");
    const view = await send<View>("leadership");
    if (view.planId !== bound.planId) throw new Error("The connected Planner plan changed.");
    plan.href = view.url ?? "";
    plan.target = "_blank";
    plan.rel = "noopener";
    plan.textContent = view.title || "Open Planner plan";
    plan.hidden = false;
    const body = table.tBodies[0];
    body.replaceChildren();
    for (const card of view.cards) {
      const row = body.insertRow();
      for (const value of [card.title, card.bucket, card.start, card.finish]) row.insertCell().textContent = value ?? "—";
    }
    table.hidden = !view.cards.length;
    status.textContent = `${view.cards.length} cards in In Progress and Review and Assessment`;
  } catch (error) {
    table.hidden = true;
    status.textContent = formatError(error);
  } finally {
    refresh.disabled = false;
  }
}

refresh.addEventListener("click", load);
void load();
