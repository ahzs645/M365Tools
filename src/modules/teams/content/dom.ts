/** Small DOM helpers shared by the in-page panels. */
import { getTceUI } from "../lib/tceUI.ts";

export const saveBlob = (blob: Blob, filename: string): void => {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
};

export const downloadFile = (content: string, filename: string): void => {
  saveBlob(new Blob([content], { type: "text/plain;charset=utf-8" }), filename);
};

export const formatDuration = (sec: number): string => {
  const s = Math.max(0, Math.floor(sec || 0));
  const hh = Math.floor(s / 3600);
  const mm = Math.floor((s % 3600) / 60);
  const ss = String(s % 60).padStart(2, "0");
  return hh ? `${hh}:${String(mm).padStart(2, "0")}:${ss}` : `${mm}:${ss}`;
};

export type StatusKind = "error" | "warning" | "success";

/** Status line helper (aria-live region inside a panel). */
export const makeStatus = (text: string): { el: HTMLElement; set(message: string, kind?: StatusKind): void } => {
  const el = getTceUI().h("div", { class: "tce-status", role: "status", "aria-live": "polite", text });
  const set = (message: string, kind?: StatusKind) => {
    el.textContent = message;
    el.className = "tce-status" + (kind ? ` tce-status--${kind}` : "");
  };
  return { el, set };
};

export const statRow = (label: string, valueEl: HTMLElement): HTMLElement[] => {
  const UI = getTceUI();
  return [UI.h("dt", { text: label }), UI.h("dd", null, [valueEl])];
};

/** Hidden command div read by page-world scripts. */
export const commandDiv = (id: string): HTMLElement => {
  let div = document.getElementById(id);
  if (!div) {
    div = document.createElement("div");
    div.id = id;
    div.style.display = "none";
    document.body.appendChild(div);
  }
  return div;
};

/** JSON from an attribute of a hidden bridge div written by page-world scripts. */
export const readJsonAttribute = <T>(id: string, attribute: string, fallback: T): T => {
  const div = document.getElementById(id);
  if (!div) return fallback;
  try {
    return JSON.parse(div.getAttribute(attribute) || "null") ?? fallback;
  } catch {
    return fallback;
  }
};

export const isVideoPage = (): boolean =>
  window.location.href.includes("stream.aspx") ||
  window.location.href.includes("/recordings/") ||
  window.location.href.includes("streamContent") ||
  document.querySelector('video[src*="stream"]') !== null;

export const isTeamsPage = (): boolean => {
  const { hostname } = window.location;
  return hostname === "teams.cloud.microsoft" || hostname === "teams.microsoft.com" || hostname.endsWith(".teams.microsoft.com");
};
