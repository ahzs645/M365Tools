# M365 Tools

One Chrome extension for Microsoft 365 on the web. It combines **Teams Chat Exporter** and
**Planner Exporter** into a single side-panel toolkit with optional modules and an optional,
local MCP bridge. It uses your normal Microsoft 365 sign-in; no Azure AD app registration or
admin consent is needed.

| Module | What it does |
| --- | --- |
| **Teams** | Extract a chat or channel, browse and export saved chats (JSON, CSV, TXT, HTML), find meetings with **My meetings** |
| **SharePoint & Stream** | Browse sites, lists and libraries, export selected fields with reusable presets, copy meeting transcripts, download a series or recording |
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

Open the side panel on a signed-in Microsoft 365 tab. **This page** follows the active chat,
calendar, recap, SharePoint site, plan, or To Do list and shows its available actions. Other pages show **Quick access**. **All tools**
searches across enabled modules. Open **Recently saved chats** to browse recent exports. See
[docs/teams.md](docs/teams.md) and [docs/planner.md](docs/planner.md) for each module's workflows.

## MCP bridge (optional)

The bridge lets a local MCP client (for example Claude Code) use the signed-in tabs through
the extension. The MCP server connects to the extension through a
Chrome native messaging host and a private unix socket (`~/.m365-tools/bridge.sock`).
macOS and Linux, Node 22.18 or newer.

1. Open a terminal in the unzipped extension folder.
2. Copy the extension ID from `chrome://extensions` and run
   `node companion/mcp/install-mcp-host.mjs <extension id>`.
   From a source checkout, use `npm ci` and `npm run mcp:install -- <extension id>`.
   Add `--modules teams,sharepoint` (any subset of `teams`, `sharepoint`, `planner`) to expose only some modules.
3. Paste the printed `mcpServers` entry into your MCP client's configuration.
4. In **Settings → MCP bridge**, turn on MCP access for each module you want, then choose **Start bridge**.
   For Planner, **Allow reviewed writes** lets the client apply previewed changes; leave it off for read-only access.

| Module | Tools | Writes |
| --- | --- | --- |
| Teams | `teams_*`: list tabs, current chat, export the open chat, saved chats, current Calendar meetings | No |
| SharePoint & Stream | `sharepoint_*`: browse sites, lists and columns, pull items with presets, read transcripts and recording info | No |
| Planner | `planner_*`: list tabs, connected sync plan, Jira previews, apply reviewed changes, dates, labels, checklist and title audits | With **Allow reviewed writes** |

The extension checks the module toggle, the MCP toggle and the write permission on every call,
whatever the MCP client was configured with. A tab change updates the launcher. The MCP tool list
stays stable for the client session. Use the module’s list-tabs tool to discover the current
page. Teams and SharePoint page tools accept a tab ID. Planner sync uses the destination
connected in the Jira sync workspace.

### Open a service through MCP

Start the bridge once. You can close the side panel. Chrome must keep running in the profile
where you installed the extension. Each open tool returns a tab ID for follow-up calls.

| Request | Tool sequence |
| --- | --- |
| Read my Errands list | Call `planner_open_page` with `{"service":"todo"}`, then `planner_read_tasks` with the returned `tabId` and `"name":"Errands"`. Duplicate names return list IDs to choose from. |
| Read a Basic plan | Call `planner_open_page` with `service: "planner"` and the plan URL. Pass the returned `tabId` and `resourceId` to `planner_read_tasks`. Follow `nextOffset` for additional tasks. |
| Read my Teams Calendar | Call `teams_open_page` with `{"view":"calendar"}`, then `teams_list_calendar_meetings` with its `tabId`. |
| Read a recording transcript | Call `sharepoint_open_recording` with its SharePoint or Stream URL, then `sharepoint_get_transcript` with the returned `tabId` and desired format. |

New service tabs open in the background. If several tabs match, select a returned candidate.
If Microsoft redirects to sign-in, complete it in the tab the extension brings forward and
retry the open call. **Settings → MCP bridge → Connected pages** shows pages opened through
these tools and lets you bring one forward. The list lasts for the current bridge session.

### SharePoint lists and extraction presets

Open a signed-in SharePoint page and choose **Browse lists & libraries** under **This page**. Pick the site and list, or use **Search sites** to find another site you can access. Personal OneDrive lists can also be selected from an open personal SharePoint site tab.

1. Choose columns from the live list schema. **ID** is always included. Optionally match an exact text or choice value and set inclusive creation dates in UTC.
2. **Preview first page** shows up to five matches. **Export items** reads every page and downloads JSON or CSV. **Items per request** controls page size. A filtered page can have zero matches while more pages remain.
3. Enter a name and choose **Save preset locally** to make the selection available to MCP in this Chrome profile. Saving the same name updates it. **Download preset** shares the settings as a JSON file. **Import preset file** loads those settings against the selected list and lets you match missing column names before applying them. A preset contains internal column names, filters, page size and file format. You choose its destination each time.
4. The ZIP includes an example in `sharepoint/presets/accepted-articles.json`. It uses the original OTE Articles status, volume and issue columns. On another list you can create a preset with that list’s own column names.

For MCP, use `sharepoint_list_site_tabs` to find an open tab or `sharepoint_open_site` with a site URL. Call `sharepoint_browse_lists` with the tab ID and collection `sites`, `lists` or `columns`. Use `siteUrl` for lists and columns and supply the selected `listId` for columns. Discover saved settings with `sharepoint_list_presets`. Call `sharepoint_read_list` with `tabId`, `siteUrl`, `listId` and either `presetName` or an inline `preset`. Repeat the same call with the returned `nextCursor` as `cursor` until it is null. JSON pages return `values`. Each CSV page includes a header. The panel combines the full export under one header.

#### Article preset view

Open **Lists & libraries** on the Articles library. When SharePoint returns its library URL and matching OTE columns, the panel opens **OTE Articles** directly. Otherwise select the library in **Browse**. The four cards count all article folders across the library. The status and inclusive UTC creation dates update the matching count for article exports. **Refresh** reads the library again.

| Action in the preset | Output |
| --- | --- |
| Export metadata JSON | One record per matching article with the selected article fields |
| Export JSON with file lists | JSON with each article’s direct files in `_files`, `_images` and `_documents`, including selected file metadata |
| Export CSV | Selected article columns and ID for the matching folders |
| Download photos / Download documents | The chosen files grouped by article under Downloads |
| Download JSON, photos and documents | Full JSON with file lists plus the matching image and document files |
| Export payment report JSON | All accepted, unpaid articles, author and payment details where available, and total owed |

The Unpaid card counts blank payment status across all articles. The payment report uses the complete library regardless of the active filters and requires the amount and payment-status columns. Enter **Browse** to save or download your preset with its current filters and field selections. Keep the panel open during file transfers.

#### Build and share a dashboard preset

1. In **Lists & libraries → Browse**, select the destination list or library and choose **Build a preset**. To start with an existing dashboard, open it and choose **Edit preset**. Saving under a new name creates a copy.
2. Give it a name and choose its item fields. In a document library, choose **Folders and document sets** to include file metadata and downloads, or **All library items** to work with individual list rows.
3. Add up to eight statistics. Each card counts all records, blanks in a column, or matches for a value. Choose an optional filter column, default value and creation-date range. Statistics cover the whole collection. The matching count follows the filters.
4. Choose which exports appear. Lists offer metadata JSON, CSV and an optional payment report. Folder views also offer JSON with file lists, photo downloads, document downloads and the combined download. To enable a payment report, choose the filter column, accepted value, payment-status column and amount column.
5. **Save and open preset** opens the dashboard and saves it in this browser profile for reuse by name, including from MCP. **Download preset file** creates a shareable settings file, including any default filter values you entered.
6. The recipient selects a compatible list or library in **Browse**, chooses **Import preset file**, and opens the downloaded file. The dashboard reads their selected list using their own SharePoint access. Choose **Save preset locally** to keep it. Columns with the same internal name match automatically. If a name differs, choose its local equivalent under **Match imported columns**.

#### Download article-folder files

In **Lists & libraries**, select the document library and apply a preset such as **Accepted articles**. Expand **Article folders and files** and choose **Preview article folders**. The panel scans matching folders and document sets across all pages, lists each folder with its photo, document and other-file counts, and shows totals. It includes empty folders. Counts cover direct files in each folder.

Choose **Metadata only** for the matching folders’ selected columns in JSON or CSV, **Photos only** for images, **Documents only** for text, PDF and office documents, or **Everything** for the metadata and all direct files, including other types. Choose **Download from preview** to save to a dated folder under `Downloads/M365 Tools`. Each article has its own folder. **Save preset locally** and **Download preset** retain your download choice. Existing list presets continue to work.

Keep the panel open during the download. You can cancel and retry from the same preview. Completed files are skipped. Changing the filters or selecting another library requires a fresh preview.

MCP can inspect the same inventory. Call `sharepoint_preview_folders` with the list reader’s tab, site, list and preset arguments. Call `sharepoint_list_folder_files` with the same destination and a returned `folderId`. Follow each tool’s `nextCursor` for further pages. Use a signed-in tab on the destination host, which `sharepoint_open_site` can open. The panel handles saving files to disk.

The standalone extractor also has automatic personal-site lookup, list creation and CSV write-back.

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
npm run test:package  # verify the ZIP installer, native host and MCP server
npx playwright install chromium
npm run test:browser  # test the built extension on local browser fixtures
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
