import { formatError } from "../../../../core/errors.ts";
import type { Result } from "../../../../core/messages.ts";
import { sendToBackground } from "../../../../shared/chrome.ts";
import { teamsMessage, type TeamsAction } from "../../protocol.ts";
import { autoRefreshMs, deviceSignInUrl, graphOrigins, type OrgStatus } from "./connection.ts";
import { count, element } from "./elements.ts";

const configKey = "m365-tools-org-graph-client";

export async function orgRequest<T>(action: TeamsAction, input?: Record<string, unknown>): Promise<T> {
  const reply = await sendToBackground<Result<T>>(teamsMessage(action, input));
  if (!reply?.ok) throw new Error(reply?.error || "M365 Tools could not reach the directory service.");
  return reply.data as T;
}

export function mountGraphControls(): () => Promise<void> {
  const setup = element<HTMLDetailsElement>("graph-setup");
  const form = element<HTMLFormElement>("connect-form");
  const tenant = element<HTMLInputElement>("tenant");
  const client = element<HTMLInputElement>("client");
  const connect = element<HTMLButtonElement>("connect");
  const sync = element<HTMLButtonElement>("sync");
  const disconnect = element<HTMLButtonElement>("disconnect");
  const signIn = element("sign-in");
  const progress = element("graph-status");
  let signInTimer: number | undefined;
  let signInVersion = 0;
  let reading = false;
  let busy = false;
  let notice = "";
  let autoAttempt: string | undefined;

  element<HTMLAnchorElement>("device-link").href = deviceSignInUrl;
  void chrome.storage.local.get(configKey).then(stored => {
    const config = stored[configKey] as { tenantId?: string; clientId?: string } | undefined;
    if (!tenant.value && config?.tenantId) tenant.value = config.tenantId;
    if (!client.value && config?.clientId) client.value = config.clientId;
  }).catch(() => {});

  function status(message: string, error = false): void {
    if (progress.textContent !== message) progress.textContent = message;
    progress.classList.toggle("error", error);
  }

  async function update(): Promise<void> {
    if (reading || busy) return;
    reading = true;
    try {
      const current = await orgRequest<OrgStatus>("org:status");
      if (busy) return;
      setup.hidden = current.connected;
      element("graph-actions").hidden = !current.connected;
      sync.disabled = current.sync.state === "running";
      if (current.sync.state === "running") status(`Reading Microsoft Graph · ${count.format(current.sync.count)} accounts received…`);
      else if (current.sync.state === "error") status(current.sync.message, true);
      else if (notice) status(notice, true);
      else if (current.connected) status("Microsoft Graph connected for this Chrome session.");
      else if (!signIn.hidden) status("Waiting for Microsoft sign-in…");
      else status("");
      const snapshot = current.snapshot;
      if (current.sync.state === "idle" && snapshot?.source.type === "graph" &&
          current.tenantId === snapshot.source.tenantId && autoAttempt !== snapshot.id &&
          Date.now() - Date.parse(snapshot.savedAt) >= autoRefreshMs) {
        autoAttempt = snapshot.id;
        await orgRequest("org:refreshIfStale");
      }
    } catch (error) {
      status(formatError(error), true);
    } finally {
      reading = false;
    }
  }

  function stopWaiting(): void {
    window.clearTimeout(signInTimer);
    signInVersion++;
    signIn.hidden = true;
    element("device-code").textContent = "";
    connect.disabled = false;
  }

  async function poll(version: number): Promise<void> {
    let currentVersion = version;
    try {
      const result = await orgRequest<{ connected: boolean; pollMs?: number }>("org:pollSignIn");
      if (version !== signInVersion) return;
      if (result.connected) {
        stopWaiting();
        currentVersion = signInVersion;
        await orgRequest("org:sync");
        await update();
      } else {
        signInTimer = window.setTimeout(() => void poll(version), result.pollMs ?? 5000);
      }
    } catch (error) {
      if (currentVersion !== signInVersion) return;
      stopWaiting();
      notice = formatError(error);
      status(notice, true);
    }
  }

  form.addEventListener("submit", async event => {
    event.preventDefault();
    if (connect.disabled) return;
    notice = "";
    connect.disabled = true;
    busy = true;
    const version = ++signInVersion;
    try {
      const permission = await chrome.permissions.request({ origins: graphOrigins });
      if (!permission) throw new Error("Microsoft sign-in and Graph site access is required to connect.");
      const ids = { tenantId: tenant.value.trim(), clientId: client.value.trim() };
      const result = await orgRequest<{ code: string; pollMs: number }>("org:connect", ids);
      void chrome.storage.local.set({ [configKey]: ids }).catch(() => {});
      element("device-code").textContent = result.code;
      signIn.hidden = false;
      status("Waiting for Microsoft sign-in…");
      signInTimer = window.setTimeout(() => void poll(version), result.pollMs);
    } catch (error) {
      stopWaiting();
      notice = formatError(error);
      status(notice, true);
    } finally {
      busy = false;
    }
  });

  const disconnectAccount = async () => {
    stopWaiting();
    notice = "";
    busy = true;
    try { await orgRequest("org:disconnect"); }
    catch (error) { notice = formatError(error); }
    finally { busy = false; await update(); }
  };
  disconnect.addEventListener("click", disconnectAccount);
  element("cancel-sign-in").addEventListener("click", disconnectAccount);
  sync.addEventListener("click", async () => {
    if (busy) return;
    notice = "";
    sync.disabled = true;
    busy = true;
    try {
      if (!(await chrome.permissions.request({ origins: graphOrigins }))) throw new Error("Allow Microsoft Graph site access to sync.");
      await orgRequest("org:sync");
    } catch (error) {
      notice = formatError(error);
    } finally {
      busy = false;
      await update();
    }
  });
  document.addEventListener("visibilitychange", () => { if (!document.hidden) void update(); });
  window.setInterval(() => { if (!document.hidden) void update(); }, 2500);
  void update();
  return update;
}
