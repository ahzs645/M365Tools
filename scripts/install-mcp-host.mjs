// Registers the M365 Tools native messaging host for one Chrome profile's
// extension ID and prints the MCP server configuration to paste into an MCP
// client.
//
//   npm run mcp:install -- <extension-id> [chrome|chrome-for-testing|chromium] [--modules teams,sharepoint,planner,outlook,windows,excel]
import { existsSync } from "node:fs";
import { randomUUID } from "node:crypto";
import { mkdir, rename, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const HOST_NAME = "com.m365tools.bridge"; // keep in step with src/core/mcp.ts
const MODULE_IDS = ["teams", "sharepoint", "planner", "outlook", "windows", "excel"]; // keep in step with src/core/modules.ts

const args = process.argv.slice(2);
const modulesFlag = args.indexOf("--modules");
const modules = modulesFlag >= 0 ? args.splice(modulesFlag, 2)[1] : undefined;
const [extensionId, browser = "chrome"] = args;

if (!/^[a-p]{32}$/.test(extensionId ?? "")) {
  throw new Error("Supply the M365 Tools extension ID from chrome://extensions.");
}
if (modulesFlag >= 0) {
  if (!modules?.trim()) throw new Error("Supply at least one module after --modules.");
  const unknown = modules.split(",").filter((id) => !MODULE_IDS.includes(id.trim()));
  if (unknown.length) throw new Error(`Unknown module(s): ${unknown.join(", ")}. Use ${MODULE_IDS.join(", ")}.`);
}
const [major, minor] = process.versions.node.split(".").map(Number);
if (major < 22 || (major === 22 && minor < 18)) {
  throw new Error("Node 22.18 or newer is required (it runs the TypeScript bridge directly).");
}

const mac = { chrome: "Google/Chrome", "chrome-for-testing": "Google/ChromeForTesting", chromium: "Chromium" };
const linux = { chrome: "google-chrome", "chrome-for-testing": "google-chrome-for-testing", chromium: "chromium" };
if (!["darwin", "linux"].includes(process.platform) || !Object.hasOwn(mac, browser)) {
  throw new Error("Use Chrome, Chrome for Testing or Chromium on macOS or Linux.");
}

const nativeDir =
  process.env.M365_TOOLS_NATIVE_DIR ??
  (process.platform === "darwin"
    ? join(homedir(), "Library", "Application Support", mac[browser], "NativeMessagingHosts")
    : join(process.env.XDG_CONFIG_HOME ?? join(homedir(), ".config"), linux[browser], "NativeMessagingHosts"));
const launchDir = process.env.M365_TOOLS_LAUNCH_DIR ?? join(homedir(), ".m365-tools");
const launcher = join(launchDir, "native-host");
const bundled = existsSync(new URL("./server.mjs", import.meta.url));
const host = fileURLToPath(new URL(bundled ? "./host.mjs" : "../src/mcp/host.ts", import.meta.url));
const server = fileURLToPath(new URL(bundled ? "./server.mjs" : "../src/mcp/server.ts", import.meta.url));
const quote = (text) => "'" + text.replaceAll("'", "'\\''") + "'";

await mkdir(nativeDir, { recursive: true });
await mkdir(launchDir, { recursive: true, mode: 0o700 });

async function save(path, text, mode) {
  const staged = `${path}-${randomUUID()}`;
  await writeFile(staged, text, { mode, flag: "wx" });
  await rename(staged, path);
}

const socketDir = process.env.M365_TOOLS_SOCKET_DIR;
await save(
  launcher,
  "#!/bin/sh\n" +
    (socketDir ? `export M365_TOOLS_SOCKET_DIR=${quote(socketDir)}\n` : "") +
    `exec ${quote(process.execPath)} ${quote(host)} "$@"\n`,
  0o700
);
await save(
  join(nativeDir, `${HOST_NAME}.json`),
  JSON.stringify(
    {
      name: HOST_NAME,
      description: "M365 Tools MCP bridge",
      path: launcher,
      type: "stdio",
      allowed_origins: [`chrome-extension://${extensionId}/`]
    },
    null,
    2
  ) + "\n",
  0o600
);

console.log(
  JSON.stringify(
    {
      mcpServers: {
        m365_tools: {
          command: process.execPath,
          ...(socketDir ? { env: { M365_TOOLS_SOCKET_DIR: socketDir } } : {}),
          args: [server, ...(modules ? ["--modules", modules] : [])]
        }
      }
    },
    null,
    2
  )
);
