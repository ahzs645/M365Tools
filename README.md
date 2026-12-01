# M365 Tools

One Chrome extension for Microsoft 365 on the web. It combines **Teams Chat Exporter** and
**Planner Exporter** into a single side-panel toolkit with optional modules and an optional,
local MCP bridge. It uses your normal Microsoft 365 sign-in; no Azure AD app registration or
admin consent is needed.

| Module | What it does |
| --- | --- |
| **Teams** | Extract a chat or channel, browse and export saved chats (JSON, CSV, TXT, HTML), find meetings with **My meetings** |
| **SharePoint & Stream** | Copy or download meeting transcripts (VTT/TXT) with speaker names, batch-download a recurring series, download recordings |
| **Planner** | Export Planner, Planner Premium and To Do; import tasks; sync Jira into Planner Premium; leadership view |

Each module is optional (**Settings → Modules**). A module that is off does not run on any
page: its content scripts are unregistered, its tools are hidden, and its requests and MCP
tools are refused.

## Install

1. Download a build from [Releases](https://github.com/ahzs645/M365Tools/releases):
   - **[Latest versioned release](https://github.com/ahzs645/M365Tools/releases/latest)**: `m365-tools-vX.Y.Z.zip`, recommended.
   - **[Latest build from main](https://github.com/ahzs645/M365Tools/releases/download/latest/m365-tools-latest.zip)**: rebuilt on every push to `main`.
2. Unzip it to a folder you keep (Chrome reads the files from it on every load).
3. Open `chrome://extensions`, turn on **Developer mode**, choose **Load unpacked**, and select the unzipped folder.
4. Pin **M365 Tools**. Clicking the icon opens the side panel (switch to a popup in **Settings → Open in**).
5. Reload any Teams, SharePoint or Planner tabs that were already open.

To update, replace the folder's contents with a newer zip and click the reload icon on the M365 Tools card.
To build it yourself instead: `npm ci && npm run build`, then load `dist/`.

## Use

Open the side panel on a signed-in Teams, SharePoint/Stream or Planner tab and pick a tool
from the launcher. Search finds tools across modules. See
[docs/teams.md](docs/teams.md) and [docs/planner.md](docs/planner.md) for each module's workflows.

## MCP bridge (optional)

The bridge lets a local MCP client (for example Claude Code) use the signed-in tabs through
the extension. Nothing leaves your computer: the MCP server talks to the extension through a
Chrome native messaging host and a private unix socket (`~/.m365-tools/bridge.sock`).
macOS and Linux, Node 22.18 or newer.

1. `npm ci`
2. Copy the extension ID from `chrome://extensions` and run
   `npm run mcp:install -- <extension id>`.
   Add `--modules teams,sharepoint` (any subset of `teams`, `sharepoint`, `planner`) to expose only some modules.
3. Paste the printed `mcpServers` entry into your MCP client's configuration.
4. In **Settings → MCP bridge**, turn on MCP access for each module you want, then choose **Start bridge**.
   For Planner, **Allow reviewed writes** lets the client apply previewed changes; leave it off for read-only access.

| Module | Tools | Writes |
| --- | --- | --- |
| Teams | `teams_*`: list tabs, current chat, export the open chat, saved chats | No |
| SharePoint & Stream | `sharepoint_*`: list tabs, transcript status, get a transcript, recording info, hosts with a captured sign-in (never the token) | No |
| Planner | `planner_*`: sync plan, Jira previews, apply reviewed changes, dates, labels, checklist and title audits | With **Allow reviewed writes** |

The extension checks the module toggle, the MCP toggle and the write permission on every call,
whatever the MCP client was configured with.

## Coming from the separate extensions

M365 Tools is a new extension with its own storage. Chats saved in Teams Chat Exporter and
Planner sync history stay in those extensions: export them first if you need them (the chat
viewer can load an exported JSON file). The Planner MCP host is now `com.m365tools.bridge`; run
`npm run mcp:install` again and replace the old `planner_premium` MCP entry with `m365_tools`
(tool names are unchanged).

## Development

```bash
npm ci
npm run dev        # watch build into dist/
npm run build      # one-off build
npm run typecheck
npm test           # node --test: core, MCP bridge, Planner sync
npm run package    # releases/m365-tools-v<version>.zip
```

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for the module layout, message envelopes,
build conventions and the MCP bridge.

### Releases

`.github/workflows/build.yml` typechecks, tests and packages on every push and pull request.

- Every push to `main` replaces the **latest** pre-release with `m365-tools-latest.zip`.
- To publish a version: `npm version patch` (or `minor` / `major`), then `git push --follow-tags`.
  The tag must match `package.json`; the workflow publishes `m365-tools-vX.Y.Z.zip` as the newest release.

## License

MIT
