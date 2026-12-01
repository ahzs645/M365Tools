/**
 * My meetings content script (`teams/content/meetings.js`), module `teams`.
 * Registered on the Teams top frame and on the Outlook calendar frame that
 * Teams hosts (all frames), at document_idle.
 */
import { installMeetingDiscovery } from "../lib/meetingDiscovery.ts";
import { onFlagsChanged, readFlags } from "./settings.ts";

let enabled = true;
void readFlags().then((flags) => {
  enabled = flags.teams;
});
onFlagsChanged((flags) => {
  enabled = flags.teams;
});

installMeetingDiscovery({ isEnabled: () => enabled });
