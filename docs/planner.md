# Planner

The **Planner** module is Planner Exporter, ported into M365 Tools. It exports Planner, Planner Premium and To Do, imports tasks (Import workspace), syncs Jira into Planner Premium, and shows a leadership view. The AI import prompt and the Excel adapter live in `src/modules/planner/tools/`.

## Export a plan for Jira

1. Install M365 Tools (see the [README](../README.md)) with the Planner module on.
2. Open the Premium plan in the Chrome profile where you use Planner. In the M365 Tools side panel, open **Planner → Export** and choose **Export plan for Jira**.
3. A fresh tab opens the same plan. After the card and checklist totals appear, choose **Collect all task histories** for dated changes. Keep the tab open until the history count reaches the card count, then choose **Download Jira Toolkit JSON**. You can also download a snapshot at any point. **Resume task history** retries incomplete cards in the same tab.
4. In Confluence Toolkit, choose **Open Planner importer**, connect a signed-in Jira tab, select the JSON and enter the destination project key. Compare the preview counts and choose **Import directly into [project]**. For a repeat pass on existing issues choose **Match existing Jira work items only**. The toolkit also offers a CSV download for the Jira import wizard. See the [destination setup and verification guide](https://github.com/ahzs645/confluence-toolkit/blob/main/docs/planner-transfer.md).

The export uses the plan data loaded by the signed-in browser. It preserves individual checklist states, notes, dates, assignments, bucket and label names, custom fields, dependencies and attachment references. The JSON includes the original plan collections under `plannerRecords`, including custom field definitions, blank values, resource and assignment records, scheduling fields, checklist order and attachment metadata. Grid view settings, channel mappings and conditional coloring rules are included when the app loads them. Each card’s `history.state` distinguishes an empty successful read from an unrequested or failed one. History contains the events returned by Planner, with timestamps, actor IDs, changes and names where the plan can resolve them. File contents and conversation messages require separate access. If a response or subsequent page is missing, the export panel shows which collection is pending. Reload the export tab to retry.

For Planner Premium’s English **Export to Excel** file, the following alternative produces the same input format. It includes custom columns such as ticket numbers. Excel reports checklist completion as a count per card. Mixed checklists carry unknown individual states for review. The detailed JSON export can carry each item’s checked state.

```sh
python3 -m venv .venv
.venv/bin/pip install openpyxl
.venv/bin/python src/modules/planner/tools/planner_xlsx.py "My plan.xlsx" --plan-url "https://planner.cloud.microsoft/..." > plan.json
```

For a manual return, select **Download Planner CSV** in the toolkit with a Jira tab connected. The file contains the current headings and Jira links. Review it against existing cards. Importing the CSV creates new Planner tasks.

## Sync Jira changes into Planner Premium

1. In Confluence Toolkit, connect Jira, open **Planner conversion**, enter the project key and choose **Download Planner sync JSON**. Select **Include all active project issues** for a full project export. In Jira search, an English **Export CSV (all fields)** file also works. The CSV needs the issue ID, key, type, summary, status and updated timestamp. Supply the Jira site origin, numeric project ID and the time zone Jira used to write the CSV. The time zone accepts a name such as `America/Vancouver` or a fixed offset such as `-08:00`.
2. Open the destination Premium plan in Chrome and open **Planner → Jira sync workspace** in the side panel. Click **Connect destination plan**. For the first sync, start with a new plan or review its existing buckets and tasks.
3. Use **Check buckets** and **Add missing buckets** to set up the built-in Jira board preset in batches of ten. The optional original buckets include the earlier Planner names retained for reference. The transformed buckets are **To Do**, **Up Next**, **In Progress**, **Blocked**, **Review and Assessment**, **Paused**, **Frozen**, **Implementation**, **Operational**, **Meetings** and **Done**.
4. Choose the export and click **Preview changes**. Select which rows to apply. The preview compares titles, buckets, Jira notes and checklist details and flags independent Planner edits for review. Apply parents first, then run a new preview for deferred checklist items. Repeat with a fresh Jira file to update linked cards and checklist items. Local sync history links each Jira issue ID to its Planner task or checklist item ID.

The preset uses Jira workflow status for Done, Paused, Frozen, Blocked and Review and Assessment. It uses the Up Next label for queued priorities and uses the Jira work category to group other cards. Planner card titles use the Jira summary. The Jira key, link and issue description go in the notes with category, priority, EMR, planned dates, actual finish, statements of work and labels. Jira subtasks with a numeric parent ID become items in the parent card’s **Checklist**, with completed Jira subtasks checked off. Jira completion appears as the Done bucket for parent tasks.

After syncing the cards, use **Preview combined labels** with the same export. The preset combines EMR, work category and Jira labels into one list of native Planner labels. Names that differ only by case or surrounding whitespace share a slot. The preview prioritizes EMRs, work categories, reporting labels and then the most frequently used remaining values. Review **Prepare next label slots** and apply selected cards. Planner supplies 25 labels per plan. Existing slot names are preserved, and workflow-only categories, test labels and values beyond capacity are listed under **Values retained in card notes**. Repeating the preview matches the same Planner task and label IDs. The sync removes an association only when its journal shows that the sync applied it.

Use **Preview planned dates** to populate native **Start** and **Finish** on synced parent cards. The preset uses Jira’s planned start and due dates. Actual finish stays in Notes. Blank source dates are omitted from writes, and the preview flags invalid dates. Each write reads back the schedule Planner saved.

### Edit and reimport a static export

On the destination plan, open **Planner → Review a Jira export** in the side panel. Choose the exported JSON or CSV and select **Preview import**. The panel counts new cards, updates, checklist changes, exclusions, and issues that need review. **Open full review** carries the same file into the workspace and refreshes the preview before you select changes. Review native dates and combined labels from that workspace with the same file.

Keep the downloaded Jira sync JSON as your baseline and edit a copy. In `tasks`, change `title` to rename a card or checklist item, `description` to update the description in Notes, or `complete` to change a checklist item's checked state. Use `plannedStart` and `plannedDue` with `YYYY-MM-DD` for dates. Preserve `format`, `source`, the Jira IDs, `issueUrl` and `sourceUpdated`. Select the edited file in **Jira to Planner Premium** and choose **Preview changes**. Review current and proposed titles, bucket or checked state, and notes. Use **Show unchanged rows** to see the rest of the snapshot. Select the intended changes and choose **Apply selected**. Upload the edited file again to verify that the applied rows now show as unchanged.

This import writes to Planner. A later sync using the original Jira values can propose those values again. Use the live Jira export as the input when Jira should control the next sync.

### Import exclusions

The preset excludes issues in the Jira **Meetings** category and issues with the `meeting`, `meetings`, or `exclude-from-planner` label. Category and label matching ignores case and surrounding whitespace. A Jira issue title containing “meeting” remains eligible unless its category or labels match a rule. Checklist items inherit exclusions from their Jira parent, so include the parent in a partial export or targeted `--issues` run.

Chrome previews and MCP previews list excluded issues with their reasons. The main preview also reports matching cards already on the connected plan and counts their checklist items and native subtasks. Existing excluded cards remain available for a separate cleanup decision. Card syncs, planned date updates, and label updates skip these rows.

Use **Planner → Leadership view** in the side panel to reopen a live, read-only view of the **In Progress** and **Review and Assessment** Planner buckets. It includes the saved Planner dates. The same view is available through `planner_get_leadership_view`.

In the unzipped release, use `companion/planner/planner_xlsx.py` in the Excel command above. The AI import prompt is beside it in `companion/planner/AI_IMPORT_PROMPT.md`.

### MCP and repeat runs

Set up the shared MCP bridge as described in the [README](../README.md#mcp-bridge-optional) (`npm run mcp:install -- EXTENSION_ID`, optionally `--modules planner`). In **Settings → MCP bridge**, turn on **Planner tools**, and turn on **Allow reviewed writes** only when you want to apply a preview. In **Jira sync workspace**, connect the plan; the workspace shows the bridge state and can start it. Existing Planner Exporter tool names still work. Replace an old `planner_premium` MCP entry with `m365_tools`.

| MCP tool | Purpose |
| --- | --- |
| `planner_open_page` | Reuse a Planner or To Do tab, or open one in the background. |
| `planner_read_tasks` | Read tasks from the selected Basic plan or an exact To Do list, with pagination. |
| `planner_list_tabs` | Discover open plans and To Do lists. Sync tools use the destination connected in the Jira sync workspace. |
| `planner_get_sync_plan` | Verify the connected Premium plan and list its buckets. |
| `planner_setup_sync_buckets` | Preview the preset and add approved missing buckets. |
| `planner_preview_jira_sync` | Compare a Jira sync JSON file with Planner. |
| `planner_preview_jira_csv` | Compare a Jira CSV with the same preset after supplying its site, project ID and time zone. |
| `planner_apply_jira_sync` | Apply selected issue IDs from the latest preview. |
| `planner_get_checklist_inventory` | Read every checklist item’s ID, parent, title and checked state. |
| `planner_preview_planned_dates` | Compare Jira planned dates with native Planner Start and Finish. |
| `planner_apply_planned_dates` | Apply reviewed date changes and verify the schedule Planner saved. |
| `planner_label_inventory` | List Planner label slots and count label assignments. |
| `planner_preview_combined_labels` | Review label slots, values retained in notes and changes to synced cards. |
| `planner_apply_combined_labels` | Prepare approved label slots or apply approved card label changes. |
| `planner_audit_titles` | Find prefixed Jira issue keys in Planner tasks and checklists. |
| `planner_rename_legacy_subtasks` | Remove Jira key prefixes from earlier subtasks with verified checklist copies. |
| `planner_cleanup_legacy_subtasks` | Preview older standalone subtasks whose verified checklist copies exist. Cleanup requires an approved list of issue IDs and confirmation. |

With both MCP bridges running, the command below exports the latest Jira state and previews the Planner changes. Use the destination plan ID displayed by `planner_get_sync_plan`. An optional `--issues` list restricts a test run, and `--snapshot` saves the complete JSON export to a new local file.

```sh
npm run --silent sync:jira -- --jira-origin https://example.atlassian.net --project DEMO --plan-id DESTINATION_PLAN_ID
```

Use `--all-project-issues` for a full active project preview. For a reviewed import, add `--apply --max-writes <approved-count>` to the same command. The runner imports parents in small batches, then previews again to create deferred checklist items. The cap covers both stages.

Add `--combined-labels` to include the label preset in each run. When applying, the runner prepares reviewed slots and attaches labels after syncing cards and checklists. The write cap also counts each slot prepared and each card with label changes. Use a full export for the first label setup so slot allocation considers the entire project.

To test a recurring sync, add `--cycles 3 --interval-seconds 30` and, for a write test, `--apply` with a suitable cap. A local scheduler can also invoke the single-cycle command. Keep Chrome open with the signed-in tabs, the same destination binding and reviewed writes enabled. Each cycle checks the expected site, project and plan, reads a fresh Jira snapshot, and stops for conflicts or a run above the write cap.

## Verify an export and continue development

A complete-history export has one entry in `tasks` per card, including closed cards. Compare the visible card and checklist totals with the download. For full history coverage, `coverage.historyComplete` equals the card count and both `coverage.historyFailed` and `coverage.historyUnrequested` are zero. A successfully read card can have zero change events. Keep the original JSON for later reconciliation and retain the same source IDs on sample subsets.

The side panel starts export mode on a fresh plan tab. The background registers `planner/page/plannerBrowserExport.js` (source `src/modules/planner/page/plannerBrowserExport.entry.ts`) as a MAIN-world script at document start so it can observe the plan's collection requests from the first page. That file handles collection routing and pagination, joins resources to assignments, and formats card history. The original collections in `plannerRecords` let the Jira importer resolve user identities even when a Jira display name differs. A Teams conversation reference or attachment URL identifies related material. Neither contains the conversation or file itself.

After changing the exporter, rebuild (`npm run build`), reload the unpacked extension, and start a new export from the side panel. Check a multi-owner card, an individually checked item, the original start and finish timestamps, and a card with a dated history event. For changes to pagination, verify the download waits for the final page and that a throttled history read can resume in the same tab. The Excel adapter targets the English task table and is useful for CSV preparation. Direct Jira import needs the stable IDs in the browser export.
