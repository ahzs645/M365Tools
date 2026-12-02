# Teams and SharePoint & Stream

The **Teams** module covers chats, the chat viewer and My meetings. The **SharePoint & Stream**
module covers meeting transcripts and recordings, on Teams recaps as well as SharePoint and Stream
pages. Both come from Teams Chat Exporter and share one content script; each module only turns on
its own features. Series transcripts in My meetings need both modules.

See [teams-troubleshooting.md](teams-troubleshooting.md) for version checks, scrolling fallback, and HAR and console diagnostics.


### Chats
- **Extract this chat**: open a chat or channel in Teams, open **Chat export** in the side panel and choose **Extract this chat**. Progress is shown on the page and the viewer opens when it finishes.
- **Viewer**: browse every chat you have extracted, search across them, and pick which participant is you.
- **Export** from the viewer as **JSON**, **CSV**, **TXT** or a self-contained **HTML** file. You can also load a previously exported JSON file back into the viewer.

### My meetings

- Open the M365 Tools side panel on a signed-in Teams tab and choose **My meetings**.
- Search titles and calendar dates, or filter by source and meeting type. Calendar labels identify one-off events and recurring occurrences. Choose **Check series** on a meeting chat to see what its recap makes available.
- Choose **Calendar history** and click **Refresh meetings** to search a preset range. Select **Back to a date** to scan from the current Teams Calendar view back to a date you choose and load as many meeting-chat pages as Teams returns. A deep scan leaves Calendar on the last view it reached.
- The progress bar shows Calendar coverage, then switches to a running count of meeting chats as Teams loads them. Choose **Stop scan** to keep the entries collected so far.
- Coverage follows the Calendar events and Meeting Chats Teams displays. Check Teams directly for other dates, shared recordings, and meetings outside those results.
- Choose **Check details** on a meeting, or **Check listed meetings** for the current results. Details show the available duration, speaker names and count, recap tabs, and the calls Teams lists. Choose **Open recap** to view the source in Teams.
- Choose **Series transcripts** to open the batch panel. Select **Start** to check which calls return transcripts. My meetings shows the number retrieved and the speaker names present in each exported transcript. Download the available transcripts as a ZIP or separate VTT or TXT files.

### Meeting transcripts
On a meeting recording (Teams recap, SharePoint or Stream `stream.aspx` page):
- **Copy transcript** to the clipboard.
- **Download subtitles (.vtt)** with timestamps, or **Download text (.txt)** for plain reading.
- **Download all meeting transcripts**: opens a panel on the page that walks through the occurrences Teams exposes for a recurring series and saves the transcripts it can retrieve.

Open the **Transcript** tab before exporting so Teams loads the speaker names.
The exporter matches names to subtitle cue IDs, keeping the original subtitle timestamps.
If Teams supplies no matching speaker data, those cues remain unlabelled; names are never guessed.
Guests and people from other organisations are named too: when Teams leaves a name out of its data, the exporter uses the name Teams gives the same speaker elsewhere (another line, the meeting roster, or the name shown in the Transcript tab). Scrolling through the Transcript tab once helps if any lines are still unlabelled.
If the transcript is not ready yet, play the recording for a few seconds so Teams loads it.

### Meeting recordings
- **Download video** saves the recording as a video file using the best method available on the page.
- **Other methods** lists the alternatives (original file, fast parallel download, saving what the browser has already played, or recording playback at high speed) with a short note on when each one works.

### Settings
Under **Advanced settings** in **Chat export**:
- **Fetch full history** fetches as many messages as possible for long chats.
- **Messages per request** and **Maximum requests** fine-tune how much history is fetched. The panel shows the resulting upper limit ("Up to N messages").

The side panel follows your system theme, or the theme chosen in Settings.

### Tools in the side panel

| Tile | Module |
| --- | --- |
| Chat export, Chat viewer, My meetings | Teams |
| Transcript, Recording | SharePoint & Stream |

### MCP tools (read-only)

| Tool | Purpose |
| --- | --- |
| `teams_open_page` | Find or open Teams or Calendar and return its tab ID. |
| `teams_list_tabs` | Open Teams tabs with reachability, Calendar state and current chat name |
| `teams_get_current_chat` | Name of the chat open in a Teams tab |
| `teams_export_chat` | Extract the open chat, save it like a normal export, and return the newest messages (without avatars or inline images). Long chats can outlast the 32-second MCP timeout; the export still finishes and appears in `teams_list_saved_chats`. |
| `teams_list_saved_chats`, `teams_get_saved_chat` | Saved extractions, paged |
| `teams_list_calendar_meetings` | Meetings in the Teams Calendar view (open Calendar in the tab first) |
| `sharepoint_open_recording` | Open or reuse a supplied SharePoint recording or Stream player link. |
| `sharepoint_list_tabs` | Tabs with a recap, SharePoint or Stream recording |
| `sharepoint_get_transcript_status`, `sharepoint_get_transcript` | Transcript availability; the transcript as VTT, TXT or JSON with speaker names, paged with `offset` |
| `sharepoint_get_recording_info` | Download methods available for the recording (no download) |
| `sharepoint_list_token_hosts` | SharePoint hosts with a captured sign-in and when it was captured. Token values are never returned. |

Pass `tabId` when several matching tabs are open; otherwise the active one (or the most recently used) is chosen.

## Limitations


- Works with Teams on the web only (`teams.microsoft.com`, `teams.cloud.microsoft`) and with recordings on SharePoint or Stream. The desktop app is not supported.
- Chat extraction relies on Teams' web interface and APIs, which change from time to time; some message types or formatting may not come through perfectly.
- Video download depends on what the recording allows. Some methods need the video to have played briefly, and recording playback needs the tab to stay in the foreground.
- Recordings on `stream.aspx` pages outside `*.sharepoint.com` are not covered: a dynamically registered content script would need access to every site.
