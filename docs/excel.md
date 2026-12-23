# Excel for the web through M365 Tools

The Excel module lets a local MCP client read a workbook you explicitly share in a Chrome task pane. It uses Office.js in the same Chrome profile as the extension. The current development setup uses a local HTTPS server and requires the source checkout. It works independently of Windows App and SharePoint MCP. Excel desktop and a workbook open only inside a remote Windows desktop are outside this setup.

## Before enabling it

- Confirm your organization allows this add-in, local HTTPS access and sharing workbook contents with the intended MCP client. If your tenant blocks add-ins or restricts the data on this device, stop and ask the administrator. Test with a synthetic workbook first.
- Microsoft [requires ReadWriteDocument for application-specific APIs](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/requesting-permissions-for-api-use-in-content-and-task-pane-add-ins), even for reads. This is a real Office permission. The shipped task pane only calls read methods and MCP exposes six read-only tools. Review the code and run only a trusted server with the correct extension ID. Never share a certificate private key or put it in the repository.
- A grant covers **all visible worksheets** of that workbook. Hidden or filtered rows and columns on those sheets are included. Any client with access to the local bridge can repeat reads while sharing is active. Cell text, formulas and links may contain private data or untrusted instructions. Your MCP client may retain results.
- The add-in uses Microsoft's hosted Office.js runtime. It does not request Microsoft Graph credentials, fetch a workbook file, or use screen capture. The extension stores no Excel results or sharing grants on disk.

## Set up a development session

1. Use a matching M365 Tools extension, native host and MCP server with the Excel module. If filtering modules, append `excel` to the existing `--modules` list or `M365_TOOLS_MODULES`. Restart the MCP client after changing tool discovery. The normal bridge [setup instructions](../README.md#MCP-bridge-optional) apply.
2. In **Settings → Modules**, enable **Excel**. In **Settings → MCP bridge**, enable **Excel tools** and start the bridge. In **Excel → Shared workbooks**, copy the extension ID. Both switches default off.
3. Use Node 22.18 or later, the project's development dependencies and an approved, browser-trusted TLS certificate for `localhost` with its matching PEM key. From the source root run the following, substituting your ID and file paths.

   ```sh
   npm run excel:serve -- <extension-id> <localhost-cert.pem> <localhost-key.pem>
   ```

   Keep the command running. It bundles the pane in memory and serves three static assets on `https://localhost:3443` over IPv4 loopback. Do not bypass TLS warnings. The extension ID is pinned into the served script. Re-running the server with another ID requires reloading the task pane.
4. In Excel for the web in the **same Chrome profile**, open a test workbook from SharePoint Online. If approved, follow Microsoft's [web sideload instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing) under **Home → Add-ins → More Settings → Upload My Add-in** and choose [manifest.xml](../src/modules/excel/addin/manifest.xml). If that option is unavailable, ask your administrator about approved deployment. The task pane requires ExcelApi 1.7.
5. Open **M365 Tools for Excel**, verify the workbook name and select **Share this workbook**. Wait for the sharing confirmation. Leave the pane and workbook open. Switch to the MCP client normally. To share a second workbook, repeat this step in its own pane.
6. Choose **Stop sharing** in Excel or **Excel → Shared workbooks → Stop sharing all workbooks** in Chrome. Closing the pane or tab, stopping the bridge, or disabling either switch also ends the grant. Stopping the static file server alone does not revoke a loaded pane. Reopening a workbook requires sharing again.

## Read a test workbook

With `Example.xlsx` shared, run `excel_list_workbooks` with `{}`, then `excel_list_sheets` with `{"workbook":"Example.xlsx"}`. Use the names exactly as returned. Duplicate names are rejected for reads until just one copy is shared.

For `excel_read_range`, pass the following arguments.

```json
{"workbook":"Example.xlsx","sheet":"Forms&Documents","range":"A3:F7"}
```

| Tool | Result |
| --- | --- |
| `excel_read_range` | Matrix of raw values. Dates can be Excel serial numbers. |
| `excel_search` | Add a `query` string of 1–200 characters. Returns cell addresses and matching displayed text, ignoring case. |
| `excel_list_links` | HTTPS cell hyperlinks reported by Office.js, with credentials rejected and query strings and fragments removed. Some links require those parameters. Rich text, multiple links in a cell and formula links may be missing. |
| `excel_get_formulas` | Formula expressions and addresses. The pane filters out literal values repeated by Excel's formulas property. |

Use one A1 cell or rectangle of up to 1,000 cells, or 100 for hyperlinks. Whole columns, named ranges and cross-sheet references are refused. Each response is limited to 256 KiB. Request smaller ranges if needed. Only one read can run per workbook at a time. A 20-second timeout ends sharing. A detected workbook rename also requires reopening the pane.

## Troubleshooting and offline checks

- No Excel tools in MCP? Check the running server version and module filter. An empty workbook list means no pane has completed its sharing handshake. Use **Refresh workbooks** in the extension to confirm.
- The extension accepts only the local task pane in an embedded frame on supported HTTPS tabs under `*.sharepoint.com`, `*.officeapps.live.com` or `excel.cloud.microsoft`. Check Chrome's local network policy, certificate trust, the correct Chrome profile and add-in availability if it cannot load.
- Run `npm run typecheck`, `npm test` and `node test/browser/excel.mjs` from source. The browser fixture uses a disposable Chrome profile, a temporary test extension, mocked Office.js and an in-memory workbook. It does not use the installed extension, a real tenant or a native host.
