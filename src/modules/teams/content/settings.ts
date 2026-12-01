/**
 * Module switches as seen from a content script: reads the shared settings
 * from chrome.storage.local and follows later changes.
 */
import { SETTINGS_STORAGE_KEY, loadSettings, mergeSettings } from "../../../core/featureFlags.ts";
import { chromeStore } from "../../../shared/chrome.ts";

/** The two modules served by the Teams Chat Exporter content bundle. */
export interface ContentFlags {
  /** Chat export and My meetings. */
  teams: boolean;
  /** Transcripts, recordings and series batch export. */
  sharepoint: boolean;
}

export async function readFlags(): Promise<ContentFlags> {
  const settings = await loadSettings(chromeStore(chrome.storage.local));
  return { teams: settings.modules.teams, sharepoint: settings.modules.sharepoint };
}

/** Calls `listener` whenever the stored module switches change. */
export function onFlagsChanged(listener: (flags: ContentFlags) => void): void {
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== "local" || !(SETTINGS_STORAGE_KEY in changes)) return;
    const settings = mergeSettings(changes[SETTINGS_STORAGE_KEY].newValue);
    listener({ teams: settings.modules.teams, sharepoint: settings.modules.sharepoint });
  });
}
