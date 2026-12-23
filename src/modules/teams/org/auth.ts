import { graphOrigins } from "../pages/org/connection.ts";

const sessionKey = "m365-tools-org-graph-session";
const deviceKey = "m365-tools-org-graph-device";
const authLock = "m365-tools-org-graph-auth";
const scope = "https://graph.microsoft.com/User.Read.All offline_access";
const guid = /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i;

interface Client { tenantId: string; clientId: string }
interface Session extends Client { access: string; refresh: string; expiresAt: number }
interface Device extends Client { deviceCode: string; expiresAt: number; interval: number; nextPoll: number }

async function read<T>(key: string): Promise<T | undefined> {
  return (await chrome.storage.session.get(key))[key] as T | undefined;
}

async function request(client: Client, route: "devicecode" | "token", params: Record<string, string>) {
  const response = await fetch(`https://login.microsoftonline.com/${client.tenantId}/oauth2/v2.0/${route}`, {
    method: "POST",
    body: new URLSearchParams({ client_id: client.clientId, ...params }),
    redirect: "error",
    signal: AbortSignal.timeout(20_000)
  });
  const data = await response.json() as Record<string, unknown>;
  return { ok: response.ok, data };
}

function signInError(data: Record<string, unknown>): Error {
  const codes = Array.isArray(data.error_codes) ? data.error_codes : [];
  if (codes.includes(65001) || codes.includes(65004) || data.error === "consent_required") {
    return new Error("Microsoft Graph needs administrator consent for the delegated User.Read.All permission.");
  }
  if (codes.includes(53003) || codes.includes(530036)) {
    return new Error("Your organization's Conditional Access policy blocked this sign-in. Contact your Microsoft 365 administrator.");
  }
  if (codes.includes(700016) || data.error === "invalid_client" || data.error === "unauthorized_client") {
    return new Error("Check the tenant and application IDs and enable public client flows on the approved Entra app.");
  }
  if (data.error === "authorization_declined" || data.error === "access_denied") return new Error("Microsoft sign-in was declined.");
  return new Error("Microsoft sign-in could not be completed. Check the approved Entra app and try connecting again.");
}

async function saveToken(client: Client, data: Record<string, unknown>, existingRefresh = ""): Promise<Session> {
  const access = typeof data.access_token === "string" ? data.access_token : "";
  const refresh = typeof data.refresh_token === "string" ? data.refresh_token : existingRefresh;
  const expires = Number(data.expires_in);
  const granted = typeof data.scope === "string" ? data.scope.toLowerCase().split(/\s+/) : [];
  if (!granted.some(value => value === "user.read.all" || value === "https://graph.microsoft.com/user.read.all")) {
    throw new Error("The connected account must grant Microsoft Graph's delegated User.Read.All permission.");
  }
  if (!access || !refresh || !Number.isFinite(expires) || expires <= 0) throw new Error("Microsoft returned an incomplete Graph session.");
  const session = { tenantId: client.tenantId, clientId: client.clientId, access, refresh, expiresAt: Date.now() + expires * 1000 };
  await chrome.storage.session.set({ [sessionKey]: session });
  return session;
}

export async function orgConnection(): Promise<{ connected: boolean; tenantId?: string }> {
  const session = await read<Session>(sessionKey);
  return session ? { connected: true, tenantId: session.tenantId } : { connected: false };
}

export async function beginOrgSignIn(tenantId: unknown, clientId: unknown): Promise<{ code: string; pollMs: number }> {
  if (typeof tenantId !== "string" || typeof clientId !== "string" || !guid.test(tenantId) || !guid.test(clientId)) {
    throw new Error("Enter the Directory (tenant) ID and Application (client) ID from your approved Entra app.");
  }
  if (!(await chrome.permissions.contains({ origins: graphOrigins }))) throw new Error("Grant access to Microsoft sign-in and Graph to connect.");
  return navigator.locks.request(authLock, async () => {
    if (await read<Session>(sessionKey)) throw new Error("Disconnect the current Graph account before connecting another.");
    const client = { tenantId: tenantId.toLowerCase(), clientId: clientId.toLowerCase() };
    const { ok, data } = await request(client, "devicecode", { scope });
    if (!ok) throw signInError(data);
    const interval = Math.max(5, Number(data.interval) || 5) * 1000;
    const expires = Number(data.expires_in);
    if (typeof data.device_code !== "string" || typeof data.user_code !== "string" || !Number.isFinite(expires) || expires <= 0) {
      throw new Error("Microsoft returned an incomplete sign-in code.");
    }
    const device: Device = { ...client, deviceCode: data.device_code, expiresAt: Date.now() + expires * 1000, interval, nextPoll: Date.now() + interval };
    await chrome.storage.session.set({ [deviceKey]: device });
    return { code: data.user_code, pollMs: interval };
  });
}

export async function pollOrgSignIn(): Promise<{ connected: true } | { connected: false; pollMs: number }> {
  return navigator.locks.request(authLock, async () => {
    const device = await read<Device>(deviceKey);
    if (!device || device.expiresAt <= Date.now()) {
      await chrome.storage.session.remove(deviceKey);
      throw new Error("The Microsoft sign-in code expired. Get a new code to continue.");
    }
    if (device.nextPoll > Date.now()) return { connected: false, pollMs: device.nextPoll - Date.now() };
    const { ok, data } = await request(device, "token", {
      grant_type: "urn:ietf:params:oauth:grant-type:device_code", device_code: device.deviceCode
    });
    if (ok) {
      await saveToken(device, data);
      await chrome.storage.session.remove(deviceKey);
      return { connected: true };
    }
    if (data.error === "authorization_pending" || data.error === "slow_down") {
      if (data.error === "slow_down") device.interval += 5000;
      device.nextPoll = Date.now() + device.interval;
      await chrome.storage.session.set({ [deviceKey]: device });
      return { connected: false, pollMs: device.interval };
    }
    await chrome.storage.session.remove(deviceKey);
    if (data.error === "expired_token") throw new Error("The Microsoft sign-in code expired. Get a new code to continue.");
    throw signInError(data);
  });
}

export async function disconnectOrg(): Promise<void> {
  return navigator.locks.request(authLock, () => chrome.storage.session.remove([sessionKey, deviceKey]));
}

export async function graphToken(tenantId: string, force = false): Promise<string> {
  return navigator.locks.request(authLock, async () => {
    const session = await read<Session>(sessionKey);
    if (!session || session.tenantId !== tenantId) throw new Error("Connect Microsoft Graph in Org explorer to refresh the directory.");
    if (!force && session.expiresAt > Date.now() + 60_000) return session.access;
    const { ok, data } = await request(session, "token", { grant_type: "refresh_token", refresh_token: session.refresh, scope });
    if (!ok) {
      if (data.error === "invalid_grant" || data.error === "interaction_required") {
        await chrome.storage.session.remove(sessionKey);
        throw new Error("Microsoft requires you to reconnect in Org explorer before refreshing the directory.");
      }
      throw signInError(data);
    }
    return (await saveToken(session, data, session.refresh)).access;
  });
}
