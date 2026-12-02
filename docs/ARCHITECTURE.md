# M365 Tools architecture

M365 Tools merges **Teams Chat Exporter** (`ahzs645/TeamsChatExport`) and
**Planner Exporter** (`ahzs645/plannerpremium`) into one Manifest V3 extension,
laid out like AC Tools: a side-panel launcher, optional modules, a single
background router, and a shared core. Everything is TypeScript.

## Modules

| Module id    | Covers | Source |
| ------------ | ------ | ------ |
| `teams`      | Chat/channel export, chat viewer, My meetings | TeamsChatExport |
| `sharepoint` | Site and list discovery, preset-based item exports, meeting transcripts and recording downloads | extraction-extension and TeamsChatExport |
| `planner`    | Planner/Planner Premium/To Do export, import, Jira ⇄ Planner Premium sync, leadership view | plannerpremium |

Each module can be switched off in **Settings → Modules** (`src/core/featureFlags.ts`).
When a module is off:

- its content scripts are **unregistered** (the background registers them with
  `chrome.scripting.registerContentScripts`, not the manifest);
- its launcher tiles are hidden;
- the background router refuses its messages (`{ ok: false, error, disabled: true }`);
- its MCP tools are refused.

MCP access is a second, per-module opt-in in **Settings → MCP bridge**, off by
default, with a separate **Allow reviewed writes** switch for modules that can
write (Planner).

## Layout

```text
sidepanel.html                  Shell page; includes each module's panel/panels.html
src/core/                       Host-agnostic (no chrome.*, DOM or Node): modules, settings, messages, MCP contract
src/shared/chrome.ts            Extension helpers: sendToBackground, sendToTab (never rejects), pageUrl, chromeStore
src/background/                 Service worker: router, content-script registration, surface, MCP bridge
src/sidepanel/                  Launcher, settings, toasts/tooltips/subViews, styles.css (Fluent tokens --mt-*)
src/mcp/                        Node: MCP server (stdio), native host, framing, tool registry
src/modules/<id>/
  background.ts                 export const <id>Background: BackgroundModule   (src/background/types.ts)
  panel/index.ts                export const <id>Panel: PanelModule             (src/sidepanel/types.ts)
  panel/panels.html             <div id="panel-<tool id>" class="tool-panel">…</div> per launcher tile
  protocol.ts                   Action names and typed message helpers
  content/<name>.entry.ts       → dist/<id>/content/<name>.js   isolated-world content script (IIFE)
  page/**/<name>.entry.ts       → dist/<id>/page/**/<name>.js   page-world (MAIN) script (IIFE)
  pages/<page>/index.html       Full-tab extension page (Vite); open with context.openPage(id, page)
  static/**                     Copied to dist/<id>/** (e.g. CSS injected by content scripts)
  mcp/tools.ts                  Node side: zod schemas  → export const <id>Tools
  mcp/handlers.ts               Extension side: handlers → used by background.ts as `mcp`
  manifest.fragment.json        permissions / host_permissions / web_accessible_resources merged into the manifest
test/**/*.test.ts               node --test (Node runs .ts directly)
```

Anything else inside a module folder (e.g. `lib/`, `sync/`) is ordinary TS
that entries import; esbuild/Vite bundle it.

## Messages

Every runtime message is an envelope `{ module, action, ...payload }`
(`src/core/messages.ts`). Modules keep their original action names; the tag
prevents collisions (both source extensions had `openResults`, `extractionProgress`…).

- Content script / extension page → background: `chrome.runtime.sendMessage(envelope)`.
  The shell's single listener routes it to `<id>Background.onMessage` if the
  module is on. Return a value or a promise; throw for `{ ok: false, error }`;
  return `NOT_HANDLED` to stay silent (e.g. a broadcast meant for pages).
- Panel / page / background → tab: `sendToTab(tabId, envelope, { frameId, timeoutMs })`.
  Content scripts must ignore envelopes for other modules.
- Shell messages use `module: "shell"` and are only accepted from extension pages.

Validate `sender` where the original code did (e.g. Planner's sync actions
only from the sync page / popup / leadership page).

## Build

`npm run build` → `dist/` (load unpacked). `npm run dev` watches.
`npm run typecheck`, `npm test`. Relative imports use the `.ts` extension
(`allowImportingTsExtensions`, `erasableSyntaxOnly`: no enums, namespaces or
parameter properties), so Node can run the MCP server and tests directly.

Extension pages are served at `src/modules/<id>/pages/<page>/index.html`;
build URLs with `pageUrl(id, page, query)`. Web-accessible files (page-world
scripts injected with `<script src>`, CSS) must be listed in the module's
`manifest.fragment.json`.

## MCP bridge

```text
MCP client ⇄ stdio ⇄ src/mcp/server.ts ⇄ ~/.m365-tools/bridge.sock ⇄ src/mcp/host.ts
          ⇄ Chrome native messaging (com.m365tools.bridge) ⇄ src/background/mcpBridge.ts ⇄ <id>Background.mcp
```

- Tool names start with the module id (`teams_`, `sharepoint_`, `planner_`).
- `mcp/tools.ts` (zod, Node only) and `mcp/handlers.ts` (no zod) must list the
  same tool names. `BackgroundMcp.isWrite(tool, input)` decides whether a call
  writes; writes need **Allow reviewed writes**.
- `npm run mcp:install -- <extension id> [--modules teams,sharepoint]` registers
  the native host and prints the MCP client config. `--modules` limits the
  tools the client sees; the extension enforces its own settings regardless.
- Results must fit in ~900 KB: page or truncate large payloads and say so.

## TypeScript conventions

- `strict` is on. Avoid `any`; type Microsoft API payloads as loose interfaces
  with optional fields, or `unknown` plus narrowing.
- Keep behaviour identical to the source extensions unless a change is needed
  for the module/envelope structure. Keep their user-facing wording.
- No inline `<script>` in pages (MV3 CSP). Pages load one module script.
- DOM-built UI uses `textContent`, never `innerHTML` with data.
