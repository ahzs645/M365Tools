import type { PanelModule, PanelTool } from "../../../sidepanel/types.ts";
import { eligible, LIFETIME, MAX_IMAGE, PORT, SESSION_MS } from "../protocol.ts";

class PreviewError extends Error {}

function captureError(error: unknown) {
  const reason = error instanceof Error ? error.message : "";
  // Chrome errors can contain the page URL. Only display fixed, local messages.
  if (/activeTab|<all_urls>|permission|cannot access contents/i.test(reason)) {
    return new PreviewError("Chrome needs access to this tab. Click the M365 Tools toolbar icon on the Windows App tab, then retry Preview.");
  }
  if (/quota|MAX_CAPTURE_VISIBLE_TAB_CALLS/i.test(reason)) {
    return new PreviewError("Chrome limited capture requests. Wait a moment before retrying.");
  }
  if (/disabled|policy|protected|blocked/i.test(reason)) {
    return new PreviewError("Chrome blocked capture. Check your capture policy. Protected content cannot be shared.");
  }
  return new PreviewError("Chrome could not capture the visible tab. Keep the window in front and check for capture restrictions.");
}

// Encode the actual review image once. Reduce resolution locally for busy or high-DPI desktops.
async function capture(windowId: number) {
  const source = new Image();
  source.src = await chrome.tabs.captureVisibleTab(windowId, { format: "jpeg", quality: 90 })
    .catch(error => { throw captureError(error); });
  await source.decode().catch(() => { throw new PreviewError("Chrome returned an unreadable image."); });
  const canvas = document.createElement("canvas");
  const ctx = canvas.getContext("2d")!;
  const longest = Math.max(source.naturalWidth, source.naturalHeight);
  for (const limit of [1920, 1440, 1024]) {
    const scale = Math.min(1, limit / longest);
    canvas.width = Math.round(source.naturalWidth * scale);
    canvas.height = Math.round(source.naturalHeight * scale);
    ctx.drawImage(source, 0, 0, canvas.width, canvas.height);
    const url = canvas.toDataURL("image/jpeg", 0.82);
    if (url.startsWith("data:image/jpeg;base64,") && url.length <= MAX_IMAGE) return url;
  }
  throw new PreviewError("Image exceeds the bridge limit. Try a smaller Chrome window.");
}

const tool: PanelTool = {
  id: "windows-frame",
  title: "Share a visible tab",
  subtitle: "Share an image or start a Windows App session.",
  icon: '<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="2" y="3" width="20" height="14" rx="2"/><path d="M12 17v4M7 21h10"/></svg>'
};

export const windowsPanel: PanelModule = {
  module: "windows",
  tools: [tool],
  mount(context) {
    const preview = document.querySelector<HTMLButtonElement>("#windows-preview")!;
    const share = document.querySelector<HTMLButtonElement>("#windows-share")!;
    const cancel = document.querySelector<HTMLButtonElement>("#windows-cancel")!;
    const image = document.querySelector<HTMLImageElement>("#windows-image")!;
    const review = document.querySelector<HTMLElement>("#windows-review")!;
    const zoom = document.querySelector<HTMLInputElement>("#windows-zoom")!;
    const reviewed = document.querySelector<HTMLInputElement>("#windows-reviewed")!;
    zoom.onchange = () => { image.style.width = zoom.checked ? "auto" : "100%"; };

    const options = document.querySelector<HTMLElement>("#windows-session-options")!;
    const duration = document.querySelector<HTMLSelectElement>("#windows-duration")!;
    const control = document.querySelector<HTMLInputElement>("#windows-control")!;
    const mode = document.querySelector<HTMLElement>("#windows-mode")!;
    const consent = document.querySelector<HTMLInputElement>("#windows-consent")!;
    const start = document.querySelector<HTMLButtonElement>("#windows-start")!;
    const status = document.querySelector<HTMLElement>("#windows-status")!;
    let port: chrome.runtime.Port | undefined;
    let generation = 0;
    let shared = false;
    let sessionUntil = 0;
    function updateButtons() {
      start.textContent = control.checked ? "Start interactive session" : "Start read-only session";
      share.disabled = !reviewed.checked || consent.checked;
      start.disabled = !reviewed.checked || !consent.checked;
    }
    reviewed.onchange = consent.onchange = updateButtons;
    control.onchange = duration.onchange = () => {
      consent.checked = false;
      updateButtons();
    };

    function clear(message = "") {
      generation++;
      shared = false;
      sessionUntil = 0;
      cancel.textContent = "Cancel";
      options.hidden = start.disabled = true;
      duration.value = "timed";
      control.checked = true;
      mode.hidden = true;
      start.textContent = "Start interactive session";
      consent.checked = false;
      share.hidden = preview.hidden = false;
      port?.disconnect();
      port = undefined;
      reviewed.checked = zoom.checked = false;
      image.style.width = "100%";
      review.hidden = true;
      image.removeAttribute("src");
      share.disabled = cancel.disabled = true;
      preview.disabled = false;
      status.textContent = message;
    }
    function cancelReview() {
      try {
        port?.postMessage({ action: "cancel" });
      } catch {
        // The worker already closed the review.
      }
      clear("Sharing canceled.");
    }
    tool.onClose = () => {
      if (port && !sessionUntil) cancelReview();
      else clear();
    };
    window.addEventListener("pagehide", () => clear());
    document.addEventListener("visibilitychange", () => {
      if (!document.hidden) return;
      if (sessionUntil) port?.postMessage({ action: "pause" });
      else if (preview.disabled && !shared) clear();
    });
    cancel.onclick = cancelReview;

    const popup = new URLSearchParams(window.location?.search).get("surface") === "popup";
    tool.onOpen = () => {
      if (!popup && !port) void open(true);
    };
    preview.onclick = event => {
      if (event.isTrusted && !document.hidden && context.currentTool() === tool.id) return open(false);
    };

    async function open(restore: boolean, autoOpen = false) {
      clear(restore ? "" : "Checking the active tab…");
      const attempt = generation;
      preview.disabled = true;
      cancel.disabled = false;
      try {
        const tab = await context.activeTab();
        if (generation !== attempt) return;
        if (restore && (document.hidden || (autoOpen && context.currentTool() !== null))) return clear();
        if (!eligible(tab) || !tab.active || tab.status !== "complete") {
          return clear(restore ? "" : "Select a loaded Windows App tab at windows.cloud.microsoft.");
        }
        const session = chrome.runtime.connect({ name: PORT });
        const deadline = new Date(Date.now() + LIFETIME).toLocaleTimeString();
        port = session;
        let requested = !restore;
        let restoring = restore;
        let activeRequest: number | undefined;
        let count = 0;
        let interactive = false;
        let inputs = 0;
        const showSession = (paused?: string) => {
          const end = Number.isFinite(sessionUntil) ? new Date(sessionUntil).toLocaleTimeString() : "stopped (no time limit)";
          mode.textContent = paused
            ? interactive ? "Interactive session paused" : "Read-only session paused"
            : interactive ? "Mouse and keyboard control active" : "Read-only session";
          const hint = paused ? paused + " Return to the original tab and request a fresh image to continue."
            : "Bring Chrome to the front for requests.";
          status.textContent = `Session ${paused ? "paused" : "active"} for tab ${tab.id} until ${end}. Images sent: ${count}. ${interactive ? `Inputs sent: ${inputs}. ` : ""}${hint}`;
        };
        const sessionRequest = async (requestId: number, input?: string, reconnect?: boolean) => {
          activeRequest = requestId;
          const live = () => session === port && activeRequest === requestId && Date.now() < sessionUntil;
          const foreground = async () => {
            const [win, current] = await Promise.all([chrome.windows.getLastFocused(), context.activeTab()]);
            return win.focused && win.id === tab.windowId && win.state !== "minimized" &&
              !document.hidden && context.currentTool() === tool.id &&
              eligible(current) && current.active && current.status === "complete" &&
              current.id === tab.id && current.url === tab.url && current.windowId === tab.windowId ? current : undefined;
          };
          const interrupted = () => {
            if (live()) session.postMessage({ action: "interrupted", requestId });
          };
          try {
            const until = Math.min(sessionUntil, Date.now() + 20_000);
            status.textContent = `MCP requested ${input || "an image"}. Bring the original tab to the front within 20 seconds.`;
            while (live() && Date.now() < until && !await foreground()) {
              await new Promise(resolve => setTimeout(resolve, 300));
            }
            if (!live()) return;
            if (Date.now() >= until) return interrupted();
            if (reconnect) {
              status.textContent = "Reconnecting mouse and keyboard control…";
              session.postMessage({ action: "reattach", requestId });
              return;
            }
            status.textContent = input
              ? `Sending ${input} in 2 seconds. Stop session to cancel.`
              : "MCP requested an image. Capturing in 2 seconds. Stop session to cancel.";
            status.scrollIntoView({ block: "nearest" });
            await new Promise(resolve => setTimeout(resolve, 2000));
            if (!live()) return;
            const current = await foreground();
            if (!live() || !current || Date.now() > until + 3000) return interrupted();
            if (input) {
              status.textContent = `Sending ${input}…`;
              session.postMessage({ action: "inputReady", requestId });
              return;
            }
            status.textContent = "Capturing one requested image…";
            const url = await capture(current.windowId);
            if (!live()) return;
            const after = await foreground();
            if (!live() || !after || after.width !== current.width || after.height !== current.height) return interrupted();
            session.postMessage({ action: "frame", requestId, width: current.width, height: current.height, data: url.split(",")[1] });
          } catch {
            interrupted();
          }
        };
        session.onDisconnect.addListener(() => {
          if (port === session) clear(restoring ? "" : "Review ended or image consumed. Check the tab, window focus and MCP bridge before starting again.");
        });
        session.onMessage.addListener(async step => {
          if (session !== port) return;
          try {
            if (step === "none" && restoring) return clear();
            if (step === "ready" && requested) {
              requested = false;
              const current = await context.activeTab();
              if (session !== port) return;
              if (!eligible(current) || !current.active || current.status !== "complete" ||
                  current.id !== tab.id || current.windowId !== tab.windowId || current.url !== tab.url ||
                  !document.hasFocus() || document.hidden) {
                return clear("Tab or focus changed.");
              }
              const url = await capture(tab.windowId);
              if (session !== port) return;
              image.src = url;
              await image.decode();
              if (session === port) session.postMessage({ action: "previewed" });
            } else if (step === "review") {
              review.hidden = false;
              options.hidden = popup;
              status.textContent = `Review the image for tab ${tab.id}. Expires at ${deadline}.`;
              reviewed.checked = false;
            } else if (step === "attachFailed") {
              clear("Chrome could not attach to this tab. Check the debugger permission or start a read-only session.");
            } else if (step === "session" || step === "unlimited" || step?.interactive === true || step?.restored) {
              restoring = false;
              if (autoOpen && step.restored) {
                if (context.currentTool() !== null || document.hidden) return clear();
                context.openTool(tool.id);
              }
              interactive = step?.interactive === true;
              mode.hidden = false;
              count = step.images ?? 0;
              inputs = step.inputs ?? 0;
              sessionUntil = step.restored ? step.expires ?? Infinity
                : step === "unlimited" || step?.unlimited === true ? Infinity : Date.now() + SESSION_MS;
              image.removeAttribute("src");
              options.hidden = review.hidden = share.hidden = preview.hidden = true;
              cancel.textContent = "Stop session";
              showSession(step.restored ? "Session restored." : undefined);
            } else if (step?.paused && sessionUntil) {
              activeRequest = undefined;
              showSession(step.paused);
            } else if (step?.requestId && sessionUntil && (!step.input || interactive)) {
              await sessionRequest(step.requestId, step.input, step.reconnect);
            } else if (step === "sent" && sessionUntil && interactive) {
              activeRequest = undefined;
              inputs++;
              showSession();
            } else if (step === "delivered" && sessionUntil) {
              count++;
              activeRequest = undefined;
              showSession();
            } else if (step === "shared") {
              options.hidden = true;
              shared = true;
              image.removeAttribute("src");
              review.hidden = true;
              status.textContent = `Ready. Switch to Codex and ask “Get my shared Windows App image for tab ${tab.id}” before ${deadline}.`;
            }
          } catch (error) {
            if (session === port) clear(error instanceof PreviewError ? error.message : "Unable to prepare the image. Check the panel and bridge, then retry.");
          }
        });
        session.postMessage({ action: restore ? "restore" : "begin", tabId: tab.id, windowId: tab.windowId });
      } catch {
        if (attempt === generation) clear("Unable to start review.");
      }
    }

    // On a newly opened side panel, recover only a matching, unbound session.
    // The restore handshake never takes an image or attaches the debugger.
    if (!popup && context.settings().modules.windows && context.settings().mcp.windows.enabled &&
        !window.location.search) void open(true, true);

    start.onclick = event => {
      if (!event.isTrusted || !port || !reviewed.checked || !consent.checked || options.hidden ||
          review.hidden || document.hidden || start.disabled) return;
      start.disabled = true;
      try {
        port.postMessage({ action: "startSession", duration: duration.value, control: control.checked });
      } catch {
        clear("Review ended.");
      }
    };
    share.onclick = event => {
      if (!event.isTrusted || !port || !reviewed.checked || review.hidden || document.hidden || share.disabled) return;
      share.disabled = true;
      try {
        port.postMessage({ action: "share", data: image.src.split(",")[1] });
      } catch {
        clear("Review ended.");
      }
    };
  }
};
