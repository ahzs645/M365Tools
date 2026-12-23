# M365 Tools

One Chrome extension for Microsoft 365 on the web. It combines **Teams Chat Exporter** and
**Planner Exporter** into a single side-panel toolkit with optional modules and an optional,
local MCP bridge. Most tools use your normal Microsoft 365 sign-in. Org explorer's optional
live directory sync uses a separately approved Microsoft Graph connection. The optional Excel
workflow also requires an approved Office add-in.

| Module | What it does |
| --- | --- |
| **Teams** | Extract and browse chats, find meetings, and compare directory positions across companies in **Org explorer** |
| **SharePoint & Stream** | Browse sites, lists and libraries, export selected fields with reusable presets, copy meeting transcripts, download a series or recording |
| **Planner** | Export Planner, Planner Premium and To Do; import tasks; sync Jira into Planner Premium; leadership view |
| **Excel** | [Read shared Excel web workbooks through Office.js](docs/excel.md). Requires the separate local add-in server. Off by default. |
| **Windows App** | List web client tabs, share a reviewed image or start a read-only or interactive session. Off by default. |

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

### Org explorer

Open **Org explorer** under **All tools → Teams**, or from **This page** on Azure or Entra.
Search by job title, department, company, name, email, or office. Select a position to see who has it. **Compare authorities** charts account counts and shows a job-title-by-company heatmap. Choose the companies to compare, filter by job title, or select a cell to open the matching accounts. The comparison uses the directory's **Company name** field and groups titles after normalizing case and spacing. Counts describe directory accounts and cover only the source you loaded. Accounts with a missing company or title are omitted from the cross-company matrix.

**Find a person in Teams** searches a signed-in Teams web tab by name or work email. Results show job title, department, company, and office when Teams supplies them. **Organization only** keeps results that Teams classifies as organization users. Select a person to see the profile or open their Teams chat. Selecting a name in the live Graph directory also shows their manager chain and the first page of direct reports. The Teams search works before a Graph connection is available.

**Connect Microsoft Graph** for live data. Use an organization-approved Entra app registered for your directory with **Allow public client flows** enabled and Microsoft Graph delegated **User.Read.All** granted by a tenant administrator. Enter its Directory (tenant) ID and Application (client) ID, then complete the device sign-in on Microsoft's page. Tenant policy must allow device-code sign-in. The extension refreshes tokens during the Chrome session and reads every Graph page. Opening Org explorer or starting a new MCP search or comparison refreshes Graph snapshots over six hours old when the connection is available. **Sync full directory** starts a sync on demand. The last completed snapshot stays usable during a sync. [Microsoft Graph users](https://learn.microsoft.com/en-us/graph/api/user-list?view=graph-rest-1.0) · [Microsoft device sign-in](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-device-code)

For a new registration, the tenant administrator can register a single-tenant app named **M365 Tools Org Explorer**, enable **Authentication → Advanced settings → Allow public client flows**, and grant admin consent to **API permissions → Microsoft Graph → Delegated permissions → User.Read.All**. Share the Directory (tenant) ID and Application (client) ID so the user can connect in Org explorer. [Register an Entra app](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app) · [Grant admin consent](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-admin-consent)

**Import user CSV** also works with **Entra ID → Users → All users → Download users**. Apply an appropriate scope in Entra. For customized exports include **Job title**, **Display name**, **Company name** for authority comparison, and **Department** for department browsing. The imported or synced snapshot is stored locally in this Chrome profile until replaced or cleared. **Download full CSV** exports the entire snapshot as accounts, position totals, or company/title counts. Downloads include all saved results regardless of the visible page or filters.

With **Teams tools** enabled under **Settings → MCP bridge**, use `teams_org_status` to check the connection, `teams_org_refresh` to sync in the background, `teams_org_search` to discover positions, departments, companies, and people, `teams_org_profile` for an individual directory profile and their Graph reporting lines, `teams_org_compare` to compare selected companies, or `teams_org_download` to export the full CSV. Use `teams_find_people` with `organizationOnly: true` for an immediate Teams lookup. Poll `teams_org_status` until a requested sync ends. For a paged search or comparison, pass the returned `nextOffset` and `snapshot.id` as `snapshotId` on the next call.

## MCP bridge (optional)

The bridge lets a local MCP client (for example Claude Code) use the signed-in tabs through
the extension. The MCP server connects to the extension through a
Chrome native messaging host and a private unix socket (`~/.m365-tools/bridge.sock`).
macOS and Linux, Node 22.18 or newer.

1. Open a terminal in the unzipped extension folder.
2. Copy the extension ID from `chrome://extensions` and run
   `node companion/mcp/install-mcp-host.mjs <extension id>`.
   From a source checkout, use `npm ci` and `npm run mcp:install -- <extension id>`.
   The installer includes every module's tools by default. Use `--modules teams,sharepoint` (any subset of `teams`, `sharepoint`, `planner`, `outlook`, `windows`, `excel`) to limit the tool list to those modules.
3. Paste the printed `mcpServers` entry into your MCP client's configuration.
4. In **Settings → MCP bridge**, choose **Enable all available MCP tools** or turn on modules individually, then choose **Start bridge**.
   For Planner, **Allow reviewed writes** lets the client apply previewed changes; leave it off for read-only access.

| Module | Tools | Writes |
| --- | --- | --- |
| Teams | `teams_*`: live message search, recent and unread chats, paged messages and threads, channel and people discovery, meetings and transcript search, chat export and bridge status | No |
| SharePoint & Stream | `sharepoint_*`: search indexed content, browse sites, lists and columns, pull items with presets, read transcripts and recording info | No |
| Planner | `planner_*`: list tabs, connected sync plan, Jira previews, apply reviewed changes, dates, labels, checklist and title audits | With **Allow reviewed writes** |
| Outlook | `outlook_*`: open mail, search the Outlook web view, list visible messages and read the open message | No |
| Excel | `excel_list_workbooks`, `excel_list_sheets`, `excel_read_range`, `excel_search`, `excel_list_links`, `excel_get_formulas` | No |
| Windows App | `windows_list_tabs`, `windows_take_shared_frame`, `windows_request_session_frame`, `windows_send_input` | Interactive sessions only |

The extension checks the module toggle, the MCP toggle and the write permission on every call,
whatever the MCP client was configured with. A tab change updates the launcher. The MCP tool list
stays stable for the client session. Use the module’s list-tabs tool to discover the current
page. Teams and SharePoint page tools accept a tab ID. Planner sync uses the destination
connected in the Jira sync workspace.

### Excel for the web

Use the [Excel setup guide](docs/excel.md) to run the separate HTTPS task pane from source. Enable the Excel module and its MCP switch, start the bridge, then choose **Share this workbook** in the add-in. Each approved workbook is readable while its pane is connected. Stop from Excel or **Excel → Shared workbooks**. Microsoft requires the add-in to declare `ReadWriteDocument` even for these reads. Check organizational policy before installing or sharing.

### Windows App for the web

Both switches start off. If you filter MCP tools, include `windows` in the existing `--modules` list or `M365_TOOLS_MODULES`. With no filter the server advertises all tools. The extension still enforces both switches.

1. Enable **Settings → Modules → Windows App**, then **Settings → MCP bridge → Windows App tools**. Start the bridge.
2. Call `windows_list_tabs` with `{}`. It returns only `tabId`, `windowId` and `active` for regular tabs on [Windows App for the web](https://windows.cloud.microsoft/). Active means selected in that window. A landing page can match. Verify the desktop connection yourself.
3. With the Windows App tab selected, click the **M365 Tools** toolbar icon, even if the panel is already open. This gives Chrome a direct extension action for temporary `activeTab` access. Select **Windows App → Share a visible tab → Preview visible tab**. Inspect the whole image using **Actual size**, then check the review box. Cancel if the image is blank, protected or sensitive.

**Share once** works in either the side panel or the toolbar popup. Choose **Share once**, wait for **Ready**, and switch to Codex. Ask “Get my shared Windows App image for tab 12” using the displayed ID. `windows_take_shared_frame` with `{"tabId":12}` returns the approved JPEG once, even when Chrome loses focus. It expires 60 seconds after preview. Leave the side panel open. The toolbar popup can close automatically after approval.

**Session mode** requires the side panel. After reviewing the preview, choose **15 minutes** (default) or **Until stopped (no time limit)** under **Session duration**. **Allow mouse and keyboard control** starts checked. Uncheck it for read-only access. Check **Allow access for the selected duration**, then click **Start interactive session** or **Start read-only session**. Changing control or duration clears consent. Each new preview defaults to 15 minutes. Any local MCP client with access can request new images of this tab during the session, including content that changes. No further approval is required during that session. Avoid displaying secrets. Keep the side panel open while working.

- Ask Codex “Get a fresh Windows App session image for tab 12” and bring Chrome to the front within 20 seconds. The client calls `windows_request_session_frame` with `{"tabId":12}`. Leave the source tab selected and the window visible.
- The panel warns for two seconds before each capture or input action. Use **Stop session** to cancel. Each request captures one image. There is no scheduled capture or recording. Requests cannot start a session.
- Switching tabs or windows, losing focus, a request timeout, or closing the panel pauses the session. Return to the same Windows App tab and reopen the side panel if needed. If you left the tool, open **Share a visible tab**. The next requested image resumes the session automatically. Returning to the tab alone never captures an image. The original 15-minute deadline keeps running during a pause.
- A temporary debugger disconnect triggers a reconnect attempt on the next requested image. If the native host drops, the bridge retries after 1, 2 and 4 seconds while the grant remains valid. If it stays offline, use **Start bridge**. A browser, extension or service worker restart loses the in-memory grant.
- An interrupted input may have partially completed. The extension discards that request and the previous coordinates. Check a fresh image before deciding whether to send another action. Clicks, typing and drags are never replayed automatically.
- **Stop session**, **Stop bridge**, disabling either switch, explicitly canceling Chrome debugging, reloading or navigating the source, moving it to a different window, closing the tab or starting a new review ends the grant. A new session requires a new review.

**Interactive control** uses Chrome’s `debugger` permission, which Chrome grants to the extension as a whole. Use this build only if you trust the extension with that permission. Only an interactive session attaches the debugger to the selected Windows App tab. Chrome displays a debugging notice. Choosing **Cancel** on that notice ends the session. Share once and read-only sessions never attach.

Any local MCP client with bridge access can send input during an interactive session, including actions that modify data. Keep the window in front and watch the panel. To test, ask “Open the MOIS - Dev shortcut and stop at the first screen.” The client should request a fresh session image, locate the shortcut, send one double-click and request another image to check the result. Use a non-sensitive test desktop. Never send passwords, codes or other secrets through input tools.

`windows_send_input` requires a session image less than 90 seconds old and an unchanged viewport. For example, `{"tabId":12,"action":{"kind":"doubleClick","x":0.5,"y":0.5}}` targets the center of the full image. Coordinates range from 0 to 1 from the upper left. Other actions include click, rightClick, move, drag, scroll, type (up to 120 printable US ASCII characters) and key (selected navigation keys and shortcuts). A successful response means Chrome accepted the events. Verify the remote result before repeating any action.

Only one review or session can exist at a time. The extension keeps images in memory. Clients may retain delivered images. The module cannot bypass capture restrictions or detect every masked region. It has no clipboard tool and requires no Windows-side software.

If Chrome reports missing access, click the extension toolbar icon again on the selected source tab. If the panel still shows the older generic “Preview unavailable” message, check that the extension and MCP server are both running the updated build. The offline UI check is `node test/browser/windows.mjs` with an existing Chrome installation. It uses a fresh headless profile with synthetic pixels and mocked extension APIs.

### Open a service through MCP

Start the bridge once. You can close the side panel. Chrome must keep running in the profile
where you installed the extension. Each open tool returns a tab ID for follow-up calls.

| Request | Tool sequence |
| --- | --- |
| Read my Errands list | Call `planner_open_page` with `{"service":"todo"}`, then `planner_read_tasks` with the returned `tabId` and `"name":"Errands"`. Duplicate names return list IDs to choose from. |
| Read a Basic plan | Call `planner_open_page` with `service: "planner"` and the plan URL. Pass the returned `tabId` and `resourceId` to `planner_read_tasks`. Follow `nextOffset` for additional tasks. |
| Read my Teams Calendar | Call `teams_open_page` with `{"view":"calendar"}`, then `teams_list_calendar_meetings` with its `tabId`. |
| Search a SharePoint site | Call `sharepoint_list_site_tabs` or `sharepoint_open_site` with the site address. Pass its `tabId` and `query` to `sharepoint_search`. |
| Read a recording transcript | Call `sharepoint_open_recording` with its SharePoint or Stream URL, then `sharepoint_get_transcript` with the returned `tabId` and desired format. |

New service tabs open in the background. If several tabs match, select a returned candidate.
If Microsoft redirects to sign-in, complete it in the tab the extension brings forward and
retry the open call. **Settings → MCP bridge → Connected pages** shows pages opened through
these tools and lets you bring one forward. The list lasts for the current bridge session.

### Outlook Mail

Open **Outlook Mail** in the M365 Tools launcher and choose **Grant Outlook access** if Chrome asks for site access. Open the work or school Outlook web app in that Chrome profile, finish signing in, and turn on **Outlook tools** under **Settings → MCP bridge**.

- Use `outlook_open_page` or `outlook_list_tabs` to pick the Outlook tab.
- Use `outlook_search_mail` to search from that tab. If Outlook does not verify the result view, run the query in Outlook and call `outlook_list_messages`.
- Use `outlook_list_messages` for the messages rendered in the current folder or results view. Open a message in Outlook and call `outlook_read_open_message` for the visible reading-pane text.

These tools use the signed-in Outlook web interface. The results reflect what the browser renders. Message data is read from the selected tab without a separate Microsoft Graph app registration.

### Search and browse Teams

Open **Search & browse Teams** in the extension or use the Teams MCP tools with a signed-in Teams tab. Choose **Messages**, **Recent chats**, **Teams & channels**, **People**, **Meetings**, or **Transcripts**. Open a result to see its conversation or meeting occurrences. **Load more** continues searches and history when more results are available.

- `teams_connection_status` checks the local native host registration, browser bridge connection and Teams services available in each tab. Reload or use Teams to refresh its sign-in. Use the Teams search box once if message or people search has no session.
- `teams_search_messages`, `teams_list_chats`, and `teams_list_teams` return conversation IDs. Pass an ID to `teams_read_messages` and continue with `nextCursor`. A cursor belongs to the originating Teams tab and account.
- `teams_list_meetings` finds meeting chats and `teams_get_meeting` lists calls, attendees and recordings. `teams_search_transcripts` gives timestamped matches from recent calls, with partial coverage reported when needed. Open a signed-in SharePoint tab on the transcript's host if the tool reports one is missing.

The live tools use Teams' web endpoints and browser session. Teams can throttle or change those endpoints. The extension keeps captured session headers in browser session storage, scoped to the requesting tab. Search does not send those headers to Codex. The adapted read-only parsers carry the [mcp-teams MIT notice](src/modules/teams/static/mcp-teams-LICENSE.txt).

### SharePoint content search

`sharepoint_search` returns links and metadata for indexed files, pages, and list items that SharePoint returns for the signed-in account. By default, it searches the site associated with the tab, including when the tab is open to a library or folder. Pass `siteUrl` with a site address on the same host, or use `scope: "tenant"` to search across accessible sites on that host. Use `nextOffset` as `offset` to get the next page. Search can lag recent changes. Use the list and library tools below to browse current items directly.

### SharePoint lists and extraction presets

Open a signed-in SharePoint page and choose **Browse lists & libraries** under **This page**. Pick the site and list, or use **Search sites** to find another site you can access. Personal OneDrive lists can also be selected from an open personal SharePoint site tab.

1. Choose columns from the live list schema. **ID** is always included. Optionally match an exact text or choice value and set inclusive creation dates in UTC.
2. **Preview first page** shows up to five matches. **Export items** reads every page and downloads JSON or CSV. **Items per request** controls page size. A filtered page can have zero matches while more pages remain.
3. Enter a name and choose **Save preset locally** to make the selection available to MCP in this Chrome profile. Saving the same name updates it. **Download preset** shares the settings as a JSON file. **Import preset file** loads those settings against the selected list and lets you match missing column names before applying them. A preset contains internal column names, filters, page size and file format. You choose its destination each time.
4. The ZIP includes an example in `sharepoint/presets/accepted-articles.json`. It uses the original OTE Articles status, volume and issue columns. On another list you can create a preset with that list’s own column names.

For MCP, use `sharepoint_list_site_tabs` to find an open tab or `sharepoint_open_site` with a site URL. Call `sharepoint_browse_lists` with the tab ID and collection `sites`, `lists` or `columns`. Use `siteUrl` for lists and columns and supply the selected `listId` for columns. Discover saved settings with `sharepoint_list_presets`. Call `sharepoint_read_list` with `tabId`, `siteUrl`, `listId` and either `presetName` or an inline `preset`. Repeat the same call with the returned `nextCursor` as `cursor` until it is null. JSON pages return `values`. Each CSV page includes a header. The panel combines the full export under one header.

#### Article preset view

Open **Lists & libraries** on the Articles library. When SharePoint returns its library URL and matching OTE columns, the panel opens **OTE Articles** directly. Otherwise select the library in **Browse**. The built-in article selection uses every visible column except the system fields omitted by the original OTE extractor. File metadata defaults to Title, Caption, Author, Keywords, Picture Width, Picture Height, Created, and Modified when available. **Default** restores the corresponding selection. Saved and shared copies retain the fields you chose. The four cards count all article folders across the library. The status and inclusive UTC creation dates update the matching count for article exports. **Refresh** reads the library again.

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
npm test           # node --test: core, MCP bridge and module fixtures
node test/browser/excel.mjs # offline Excel add-in and Chrome messaging fixture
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
