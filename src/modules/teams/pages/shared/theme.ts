/**
 * Applies the side panel's theme choice (Settings → Theme) to a Teams page.
 * "system" (or nothing stored) follows prefers-color-scheme, like the
 * original Teams Chat Exporter pages; tokens.css honours [data-theme].
 */
import { THEME_STORAGE_KEY } from "../../../../core/messages.ts";

function apply(theme: unknown): void {
  if (theme === "light" || theme === "dark") document.documentElement.dataset.theme = theme;
  else delete document.documentElement.dataset.theme;
}

export function followShellTheme(): void {
  try {
    // Same extension origin as the side panel, so this is available synchronously.
    apply(localStorage.getItem(THEME_STORAGE_KEY));
  } catch {
    // Storage blocked; fall through to chrome.storage.
  }
  void chrome.storage.local.get(THEME_STORAGE_KEY).then((stored) => apply(stored[THEME_STORAGE_KEY]));
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === "local" && changes[THEME_STORAGE_KEY]) apply(changes[THEME_STORAGE_KEY].newValue);
  });
}
