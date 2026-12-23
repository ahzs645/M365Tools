import assert from "node:assert/strict";

export async function checkLiveTeams(browser, worker, panel, target, tabId) {
  const origin = "https://teams.cloud.microsoft";
  const spOrigin = "https://contoso.sharepoint.com";
  const chat = "19:sample@unq.gbl.spaces";
  const meeting = "19:meeting_sample@thread.v2";
  const channel = "19:channel_sample@thread.tacv2";
  const account = "00000000-1111-4222-8333-444444444444";
  const transcriptUrl = spOrigin + "/sites/Fixtures/Transcript.json";
  const requestUrls = [];
  const message = n => ({
    id: String(n), composetime: new Date(n * 1000).toISOString(), content: "Fixture message " + n, imdisplayname: "Sam",
    messagetype: "Text", properties: { files: [{ fileName: "Reference", fileInfo: { shareUrl: spOrigin + "/Shared/Reference.docx" } }],
      emotions: [{ key: "like", users: ["fixture"] }] }
  });
  await browser.route(origin + "/api/**", route => {
    const url = new URL(route.request().url());
    requestUrls.push(url.href);
    if (url.pathname.includes("/csa/")) return route.fulfill({ json: {
      teams: [{ id: "team", displayName: "Fixture team", channels: [{ id: channel, displayName: "Release notes" }] }],
      chats: [
        { id: chat, title: "Fixture chat", isRead: false, lastMessage: { content: "Last message", composetime: "2026-12-01" } },
        { id: meeting, chatType: "meeting", meetingInformation: { subject: "Release review" },
          meetingObjectsConfig: { configurations: { transcriptConfig: { hasTranscript: true } } } }
      ]
    } });
    if (url.pathname.includes("/mt/")) return route.fulfill({ json: [] });
    const targetId = decodeURIComponent(url.pathname.split("/").at(-2));
    if (targetId === meeting) return route.fulfill({ json: { messages: [
      { id: "1", messagetype: "Event/Call", composetime: "2026-12-01T16:00:00Z",
        content: '<callId>call-1</callId><ended/><conversationStartTime>12/01/2026 15:30:00</conversationStartTime><part identity="fixture"><displayName>Sam</displayName></part>' },
      { id: "2", messagetype: "RichText/Media_CallRecording",
        content: '<RecordingStatus status="Success"/><Id type="callId" value="call-1"/><Title>Release review</Title><item type="onedriveForBusinessTranscript" uri="' + transcriptUrl + '"/>' }
    ] } });
    if (targetId === channel) return route.fulfill({ json: { messages: [
      { ...message(900), conversationLink: channel + ";messageid=800" }, message(800)
    ] } });
    assert.equal(targetId, chat);
    return route.fulfill({ json: {
      messages: [message(300), message(200), message(100)]
    } });
  });
  await browser.route("https://substrate.office.com/**", route => {
    const headers = { "access-control-allow-origin": origin, "access-control-allow-credentials": "true",
      "access-control-allow-headers": "authorization, content-type", "access-control-allow-methods": "POST, OPTIONS" };
    if (route.request().method() === "OPTIONS") return route.fulfill({ status: 204, headers });
    return route.fulfill({ headers, json: route.request().url().includes("suggestions")
      ? { Groups: [{ Suggestions: [
        { DisplayName: "Sam Example", JobTitle: "Analyst", Department: "Sample research", EmailAddresses: ["sam@example.test"], PeopleSubtype: "OrganizationUser" },
        { DisplayName: "External Contact", JobTitle: "Consultant", PeopleSubtype: "ImplicitContact" }
      ] }] }
      : { EntitySets: [{ ResultSets: [{ Total: 1, Results: [{
        Source: { ClientThreadId: chat, ClientConversationId: chat + ";messageid=300", ConversationTopic: "Fixture chat" },
        HitHighlightedSummary: "<c0>release</c0> checklist"
      }] }] }] } });
  });
  await browser.route(transcriptUrl + "?*", route => route.fulfill({ json: { entries: [
    { text: "First the notes", startOffset: "00:00:03", speakerDisplayName: "Sam" },
    { text: "The release passed", startOffset: "00:00:10", speakerDisplayName: "Sam" }
  ] } }));
  await target.goto(origin + "/live-fixture");
  const sharepoint = await browser.newPage();
  await sharepoint.goto(spOrigin + "/");
  await worker.evaluate(async ({ tabId, account, origin }) => {
    const makeCapture = base => ({ base, headers: { authorization: "Bearer fixture-test" }, at: Date.now() });
    await chrome.storage.session.set({ ["teams-live:" + tabId]: {
      origin, account, generation: crypto.randomUUID(), issuedAt: null,
      captures: {
        csa: makeCapture(origin + "/api/csa/ca"), mt: makeCapture(origin + "/api/mt/ca"),
        chatsvc: makeCapture(origin + "/api/chatsvc/ca"), substrate: makeCapture("https://substrate.office.com")
      }
    } });
  }, { tabId, account, origin });

  const call = (name, input = {}) => worker.evaluate(([n, a]) => globalThis.fixtureMcpCall(n, a), [name, { tabId, ...input }]);
  const checked = async (name, input) => {
    const answer = await call(name, input);
    assert.equal(answer.ok, true, JSON.stringify(answer));
    return answer.data;
  };
  const status = await checked("teams_connection_status");
  assert.equal(status.tabs.find(tab => tab.tabId === tabId).services.length, 4);
  assert.equal((await checked("teams_list_chats", { unreadOnly: true })).items[0].id, chat);
  assert.equal((await checked("teams_list_teams", { query: "notes" })).items[0].channels[0].id, channel);
  const chatPage = await checked("teams_read_messages", { conversation: chat, limit: 2 });
  assert.deepEqual(chatPage.messages.map(m => m.id), ["200", "300"]);
  assert.equal(chatPage.messages[0].files[0].name, "Reference");
  assert.equal(chatPage.messages[0].reactions[0].count, 1);
  assert.deepEqual((await checked("teams_read_messages", { conversation: chat, cursor: chatPage.nextCursor })).messages.map(m => m.id), ["100"]);
  assert.equal((await call("teams_read_messages", { conversation: channel, cursor: chatPage.nextCursor })).ok, false);
  const channelPage = await checked("teams_read_messages", { conversation: channel });
  assert.equal(channelPage.messages[0].replies[0].id, "900");
  assert.equal((await checked("teams_search_messages", { query: "release" })).items[0].conversationId, chat);
  assert.equal((await checked("teams_find_people", { query: "Sam" })).items[0].jobTitle, "Analyst");
  assert.deepEqual((await checked("teams_find_people", { query: "Sam", organizationOnly: true })).items.map(person => person.name), ["Sam Example"]);
  const orgDirectory = await browser.newPage();
  try {
    await orgDirectory.goto(new URL("src/modules/teams/pages/org/index.html", worker.url()).href);
    await orgDirectory.locator("#people-teams-tab").selectOption(String(tabId), { force: true });
    await orgDirectory.getByLabel("Name or work email").fill("Sam Example");
    await orgDirectory.getByRole("button", { name: "Search Teams", exact: true }).click();
    await orgDirectory.waitForFunction(() => {
      const status = document.querySelector("#people-search-status")?.textContent;
      return status && status !== "Searching Teams…";
    }, undefined, { timeout: 12_000 });
    assert.equal(await orgDirectory.locator("#people-search-status").textContent(), "1 match from Teams.");
    await orgDirectory.locator("#people-matches").getByRole("button").click();
    const person = orgDirectory.getByRole("dialog", { name: "Sam Example" });
    await person.getByText("Analyst", { exact: true }).waitFor();
    await person.getByText("Sample research", { exact: true }).waitFor();
    assert.equal(await person.getByRole("link", { name: "Open chat in Teams" }).getAttribute("href"), "https://teams.microsoft.com/l/chat/0/0?users=sam%40example.test");
    assert.equal(await orgDirectory.getByRole("button", { name: /External Contact/ }).count(), 0);
  } finally {
    await orgDirectory.close();
  }
  assert.equal((await checked("teams_list_meetings", { query: "Review" })).items[0].id, meeting);
  assert.deepEqual((await checked("teams_get_meeting", { meeting })).items[0].attendees, ["Sam"]);
  const transcripts = await checked("teams_search_transcripts", { meeting, query: "release" });
  assert.equal(transcripts.items[0].line, "[00:00:10] Sam: The release passed");
  assert.equal(transcripts.items[0].before, "[00:00:03] Sam: First the notes");

  await panel.locator('[data-tool-id="teams-live"]').click();
  await panel.locator("#teams-live-tab").locator(`option[value="${tabId}"]`).waitFor({ state: "attached" });
  await panel.locator("#teams-live-tab").selectOption(String(tabId));
  await panel.locator("#teams-live-query").fill("release");
  await panel.locator("#teams-live-search").click();
  await panel.getByText("release checklist", { exact: true }).waitFor();
  if (process.env.M365_TOOLS_PANEL_PREVIEW) {
    const viewport = panel.viewportSize();
    await panel.setViewportSize({ width: 440, height: 760 });
    await panel.screenshot({ path: process.env.M365_TOOLS_PANEL_PREVIEW });
    if (viewport) await panel.setViewportSize(viewport);
  }
  await panel.getByRole("button", { name: "Read conversation" }).click();
  await panel.getByText("Fixture message 300", { exact: true }).waitFor();
  await panel.getByRole("button", { name: "Back to results" }).click();
  await panel.getByText("release checklist", { exact: true }).waitFor();
  await panel.locator("#detail-back").click();
  await worker.evaluate(async tabId => {
    const key = "teams-live:" + tabId;
    const session = (await chrome.storage.session.get(key))[key];
    session.account = "99999999-1111-4222-8333-444444444444";
    session.generation = crypto.randomUUID();
    await chrome.storage.session.set({ [key]: session });
  }, tabId);
  const accountMismatch = await call("teams_read_messages", { conversation: chat, cursor: chatPage.nextCursor });
  assert.match(accountMismatch.error, /another tab, account, or conversation/);
  await sharepoint.close();
  assert.ok(requestUrls.length > 0);
  console.log("PASS: Teams live tools, account-bound chat continuation, transcript search and workbench navigation");
}
