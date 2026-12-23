import { readFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";
import { NATIVE_HOST_NAME } from "../core/mcp.ts";

export async function nativeRegistration() {
  const home = homedir();
  const override = process.env.M365_TOOLS_NATIVE_DIR;
  const locations = override ? [override] : process.platform === "darwin"
    ? ["Google/Chrome", "Google/ChromeForTesting", "Chromium"].map(browser => join(home, "Library", "Application Support", browser, "NativeMessagingHosts"))
    : ["google-chrome", "google-chrome-for-testing", "chromium"].map(browser =>
      join(process.env.XDG_CONFIG_HOME ?? join(home, ".config"), browser, "NativeMessagingHosts"));
  const entries = await Promise.all(locations.map(async location => {
    try {
      const manifest = JSON.parse(await readFile(join(location, NATIVE_HOST_NAME + ".json"), "utf8"));
      return manifest.name === NATIVE_HOST_NAME && Array.isArray(manifest.allowed_origins) && manifest.allowed_origins.length > 0;
    } catch {
      return false;
    }
  }));
  return entries.some(Boolean);
}
