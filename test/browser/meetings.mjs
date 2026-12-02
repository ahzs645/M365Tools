import assert from 'node:assert/strict';
import { chromium } from 'playwright';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const extension = fileURLToPath(new URL('../../dist/', import.meta.url));
const profile = await fs.mkdtemp(path.join(os.tmpdir(), 'tce-meetings-profile-'));
const context = await chromium.launchPersistentContext(profile, {
  channel: 'chromium',
  args: [`--disable-extensions-except=${extension}`, `--load-extension=${extension}`],
});

const callIds = {
  first: '00000000-1111-2222-3333-444444444441',
  second: '00000000-1111-2222-3333-444444444442',
  third: '00000000-1111-2222-3333-444444444443',
};

const teamsPage = `<!doctype html>
<button aria-label="Calendar" aria-pressed="false">Calendar</button>
<button aria-label="Chat" aria-pressed="false">Chat</button>
<iframe title="Calendar" hidden></iframe>
<div id="chat" hidden>
  <button data-testid="simple-collab-left-rail-sticky-filter-toggle-button-MEETINGS"
    aria-pressed="false">Meeting chats</button>
  <div role="tree" data-testid="simple-collab-dnd-rail">
  <div id="meeting-row" data-testid="list-item" data-item-type="chat" role="treeitem"
    data-fui-tree-item-value="OneGQL_Folder|fixture/OneGQL_MeetingChatConversation|19:fixture@thread.v2" aria-labelledby="chat-title">
    <i data-testid="meeting-chat-icon"></i><span id="chat-title">Weekly demo</span>
  </div>
    <div role="treeitem" id="more-chats" aria-labelledby="more-label more-count more-description">
      <span id="more-label">See more</span><span id="more-count">1</span><span id="more-description">Badged chats</span>
    </div>
  </div>
  <div id="chat-header-19:fixture@thread.v2" hidden>
    <h2>Weekly demo</h2><button role="tab" id="com.microsoft.chattabs.recap">Recap</button>
  </div>
</div>
<div id="intelligent-recap-focus-container" hidden>
  <button role="combobox" data-testid="intelligent-recap-call-select-dropdown"
    aria-label="Select the meeting by time" aria-expanded="false">Tuesday, November 17, 2026 9:00 AM - 10:00 AM</button>
  <div id="meetings-picker" role="listbox" hidden></div>
  <button aria-label="Audio recap">Audio recap</button>
  <button role="tab">AI summary</button><button role="tab">Transcript</button>
  <h2>Meeting notes</h2>
  <div role="toolbar" aria-label="Fixture Presenter speaks"><button>First speaking segment</button></div>
  <div role="toolbar" aria-label="Fixture Guest speaks" class="extra-speaker" hidden><button>Speaking segment</button></div>
  <div role="toolbar" aria-label="Fixture Host speaks" class="extra-speaker" hidden><button>Speaking segment</button></div>
  <button id="fixture-speakers">Show all 3 speakers</button>
</div>
<script>
  const frame = document.querySelector('iframe');
  const chat = document.getElementById('chat');
  const recap = document.getElementById('intelligent-recap-focus-container');
  const picker = document.querySelector('[role=combobox]');
  const list = document.getElementById('meetings-picker');
  const calendarButton = document.querySelector('[aria-label=Calendar]');
  const chatButton = document.querySelector('[aria-label=Chat]');
  function showApp(calendar) {
    frame.hidden = !calendar;
    chat.hidden = calendar;
    recap.hidden = true;
    calendarButton.setAttribute('aria-pressed', String(calendar));
    chatButton.setAttribute('aria-pressed', String(!calendar));
    if (calendar && !frame.getAttribute('src')) frame.src = 'https://outlook.office.com/hosted/calendar/fixture';
  }
  calendarButton.onclick = () => showApp(true);
  chatButton.onclick = () => showApp(false);
  const filter = chat.querySelector('button');
  filter.onclick = () => filter.setAttribute('aria-pressed', String(filter.getAttribute('aria-pressed') !== 'true'));
  document.getElementById('meeting-row').onclick = () => {
    document.getElementById('chat-header-19:fixture@thread.v2').hidden = false;
  };
  let pagesRemaining = 1;
  let expansionDelay = 0;
  let totalExpanded = 0;
  const rail = document.querySelector('[data-testid=simple-collab-dnd-rail]');
  const moreChats = document.getElementById('more-chats');
  window.fixtureAddChatPages = (count, delay) => {
    pagesRemaining = count;
    expansionDelay = delay;
    moreChats.querySelector('#more-count').textContent = count;
    rail.append(moreChats);
  };
  moreChats.onclick = () => {
    setTimeout(() => {
      const number = ++totalExpanded;
      const older = document.getElementById('meeting-row').cloneNode(true);
      older.id = 'older-chat-' + number;
      older.setAttribute('data-fui-tree-item-value', '19:older' + number + '@thread.v2');
      older.setAttribute('aria-labelledby', 'older-title-' + number);
      const title = older.querySelector('span');
      title.id = 'older-title-' + number;
      title.textContent = number === 1 ? 'Older board chat' : 'Older board chat ' + number;
      moreChats.before(older);
      pagesRemaining--;
      if (pagesRemaining) moreChats.querySelector('#more-count').textContent = pagesRemaining;
      else moreChats.remove();
    }, expansionDelay);
  };
  const speakerToggle = document.getElementById('fixture-speakers');
  speakerToggle.onclick = () => {
    const expand = speakerToggle.textContent === 'Show all 3 speakers';
    speakerToggle.textContent = expand ? 'Show less' : 'Show all 3 speakers';
    for (const speaker of document.querySelectorAll('.extra-speaker')) speaker.hidden = !expand;
  };
  function openRecap() {
    recap.hidden = false;
    document.dispatchEvent(new CustomEvent('teamsSharePointToken', { detail: {
      host: 'example.sharepoint.com', token: 'Bearer fixture-only', capturedAt: Date.now(),
    } }));
  }
  document.getElementById('com.microsoft.chattabs.recap').onclick = openRecap;
  addEventListener('message', (event) => { if (event.data === 'fixture-open-recap') openRecap(); });
  let count = 2;
  let selected = '';
  picker.onclick = () => {
    list.hidden = !list.hidden;
    picker.setAttribute('aria-expanded', String(!list.hidden));
    if (!list.hidden) {
      picker.setAttribute('aria-controls', 'meetings-picker');
      paintOptions();
    } else {
      picker.removeAttribute('aria-controls');
    }
  };
  function paintOptions() {
    list.replaceChildren();
    ['first', 'second', 'third'].slice(0, count).forEach((id, index) => {
      const option = document.createElement('button');
      option.setAttribute('role', 'option');
      option.dataset.testid = ${JSON.stringify(callIds)}[id];
      option.setAttribute('aria-selected', String(id === selected));
      option.textContent = [
        'Tuesday, November 17, 2026 9:00 AM - 10:00 AM',
        'Tuesday, November 24, 2026 10:00 AM - 11:00 AM',
        'Tuesday, November 24, 2026 10:30 AM - 11:00 AM',
      ][index];
      option.onclick = async () => {
        selected = id;
        picker.textContent = option.textContent;
        picker.removeAttribute('aria-controls');
        list.hidden = true;
        picker.setAttribute('aria-expanded', 'false');
        const response = await fetch('/api/collab/readcollabobject/V2/fixture@tenant/shared-calendar-id/fixture?occurrence=' + id);
        await response.json();
      };
      list.append(option);
    });
    if (count === 2) {
      const more = document.createElement('button');
      more.textContent = 'Load more meetings';
      more.onclick = () => { count = 3; paintOptions(); };
      list.append(more);
    }
  }
</script>`;

const calendarPage = `<!doctype html>
<button id="previous" aria-label="Go to previous month October">Mini-calendar previous</button>
<button aria-label="Go to next month December">Mini-calendar next</button>
<button id="previous-week" aria-label="Go to previous week November 16–20, 2026">Previous</button>
<button id="next-week" aria-label="Go to next week November 30–December 4, 2026">Next</button>
<div id="week-now">
<div role="button" aria-description="Press Shift F10 for more options"
  aria-label="Weekly demo, 9:00 AM to 10:00 AM, Tuesday, November 24, 2026, By Fixture, Busy">Weekly demo</div>
<div role="button" aria-description="Press Shift F10 for more options"
  aria-label="Weekly demo, 9:00 AM to 10:00 AM, Thursday, November 26, 2026, By Fixture, Busy, Exception to recurring event">Weekly demo</div>
<div role="button" aria-description="Press Shift F10 for more options"
  aria-label="Canceled: Cancelled meeting, 9:00 AM to 10:00 AM, Thursday, November 26, 2026, By Fixture, Free">Cancelled meeting</div>
</div>
<div id="week-older" hidden>
  <div role="button" aria-description="Press Shift F10 for more options"
    aria-label="Older calendar review, 9:00 AM to 10:00 AM, Tuesday, November 17, 2026, By Fixture, Busy">Older calendar review</div>
</div>
<div id="week-deep" hidden>
  <div role="button" aria-description="Press Shift F10 for more options"
    aria-label="Deep calendar review, 9:00 AM to 10:00 AM, Thursday, August 13, 2026, By Fixture, Busy">Deep calendar review</div>
  <div role="button" aria-description="Press Shift F10 for more options"
    aria-label="Before cutoff meeting, 9:00 AM to 10:00 AM, Monday, August 10, 2026, By Fixture, Busy">Before cutoff meeting</div>
</div>
<button hidden id="event-recap">Recap</button>
<script>
  let offset = 0;
  const previous = document.getElementById('previous-week');
  const next = document.getElementById('next-week');
  const dateLabel = new Intl.DateTimeFormat('en-US', { month: 'long', day: 'numeric', year: 'numeric', timeZone: 'UTC' });
  function move(amount) {
    offset += amount;
    document.getElementById('week-now').hidden = offset !== 0;
    document.getElementById('week-older').hidden = offset !== 1;
    document.getElementById('week-deep').hidden = offset !== 15;
    previous.setAttribute('aria-label', 'Go to previous week ' +
      dateLabel.format(new Date(Date.UTC(2026, 10, 27 - (offset + 1) * 7))));
    next.setAttribute('aria-label', 'Go to next week ' +
      dateLabel.format(new Date(Date.UTC(2026, 10, 27 - (offset - 1) * 7))));
    previous.disabled = offset >= 28;
    document.getElementById('event-recap').hidden = true;
  }
  move(0);
  previous.onclick = () => move(1);
  next.onclick = () => move(-1);
  document.querySelectorAll('[role=button]').forEach((entry) => {
    entry.onclick = () => { document.getElementById('event-recap').hidden = false; };
  });
  document.getElementById('event-recap').onclick = () => parent.postMessage('fixture-open-recap', '*');
</script>`;

try {
  const worker = context.serviceWorkers()[0] || await context.waitForEvent('serviceworker');
  const extensionOrigin = 'chrome-extension://' + new URL(worker.url()).host;
  const platformRequests = [];
  await context.route('https://teams.cloud.microsoft/**', (route) => {
    const url = new URL(route.request().url());
    if (!url.pathname.includes('readcollabobject')) {
      return route.fulfill({ contentType: 'text/html', body: teamsPage });
    }
    const id = url.searchParams.get('occurrence');
    // Two calls share a calendar event ID. The third deliberately returns stale metadata.
    const callId = id === 'third' ? 'second' : id;
    return route.fulfill({ json: { resources: [{
      type: 'TranscriptV2',
      location: `https://example.sharepoint.com/transcripts/${callId}`,
      metadata: {
        callId: callIds[callId],
        startTime: new Date(2026, 10, callId === 'first' ? 17 : 24, callId === 'first' ? 9 : 10, 35).toISOString(),
      },
    }] } });
  });
  let calendarLoads = 0;
  await context.route('https://outlook.office.com/hosted/calendar/fixture', (route) => {
    calendarLoads++;
    return calendarLoads === 1
      ? route.fulfill({ status: 302, headers: { location: '/fixture/cached' } })
      : route.fulfill({ contentType: 'text/html', body: calendarPage });
  });
  await context.route('https://outlook.office.com/fixture/cached', (route) =>
    route.fulfill({ contentType: 'text/html', body: '<p>Cached frame without the extension connection</p>' }));
  await context.route('https://example.sharepoint.com/transcripts/**', (route) => {
    const headers = { 'access-control-allow-origin': '*', 'access-control-allow-headers': 'authorization' };
    if (route.request().method() === 'OPTIONS') return route.fulfill({ status: 204, headers });
    const id = new URL(route.request().url()).pathname.split('/').at(-1);
    platformRequests.push(id);
    assert.equal(route.request().headers().authorization, 'Bearer fixture-only');
    return route.fulfill({
      headers, contentType: 'text/vtt',
      body: `WEBVTT\n\n00:00:00.000 --> 00:00:03.000\n<v Speaker ${id}>Fixture for ${id}</v>\n`,
    });
  });

  await worker.evaluate(async () => {
    const deadline = Date.now() + 5000;
    while (!(await chrome.scripting.getRegisteredContentScripts({ ids: ["teams:meetings"] })).length) {
      if (Date.now() > deadline) throw new Error("Meetings content script registration timed out");
      await new Promise(resolve => setTimeout(resolve, 50));
    }
  });
  const teams = await context.newPage();
  await teams.goto('https://teams.cloud.microsoft/');
  const tabId = await worker.evaluate(async () => (await chrome.tabs.query({ url: 'https://teams.cloud.microsoft/*' }))[0].id);
  const library = await context.newPage();
  await library.goto(`${extensionOrigin}/src/modules/teams/pages/meetings/index.html?tab=${tabId}`);
  await library.getByText(/4 meeting entries found/).waitFor({ timeout: 15000 }).catch(async (error) => {
    throw new Error(await library.locator('#status').innerText(), { cause: error });
  });
  assert.equal(calendarLoads, 2, 'Reconnects the Calendar frame without reloading Teams');
  assert.equal(await library.getByRole('heading', { name: 'Weekly demo', exact: true }).count(), 3);
  assert.equal(await library.getByRole('heading', { name: 'Older board chat', exact: true }).count(), 1);
  await library.getByLabel('Search meetings', { exact: true }).fill('does not match');
  await library.getByText('No meetings match these filters.').waitFor();
  await library.getByLabel('Search meetings', { exact: true }).clear();
  await library.getByLabel('Source', { exact: true }).selectOption('calendar');
  await library.getByLabel('Meeting type', { exact: true }).selectOption('one-off');
  assert.equal(await library.getByRole('heading', { name: 'Weekly demo', exact: true }).count(), 1);
  assert.equal(await library.getByRole('button', { name: /Series transcripts/ }).count(), 0);
  await library.getByRole('button', { name: 'Check listed meetings', exact: true }).click();
  await library.getByText('Checked 1 of 1 results · 1 recaps with details').waitFor();
  await library.locator('summary').filter({ hasText: '3 calls in Teams' }).click();
  await library.getByText('3 speakers in the selected call', { exact: true }).waitFor();
  await library.getByText('Speaker names shown by Teams: Fixture Presenter, Fixture Guest, Fixture Host', { exact: true }).waitFor();
  await library.getByText(/Selected call: Tuesday, November 17, 2026 .*\(1 hr 0 min\)/).waitFor();
  await library.getByText('Organizer: Fixture', { exact: true }).waitFor();
  await library.getByText('Scheduled duration 1 hr 0 min', { exact: true }).waitFor();
  await library.getByLabel('Meeting type', { exact: true }).selectOption('series');
  assert.equal(await library.getByRole('heading', { name: 'Weekly demo', exact: true }).count(), 1);
  assert.equal(await library.getByRole('button', { name: /Series transcripts/ }).count(), 1);
  await library.getByLabel('Meeting type', { exact: true }).selectOption('all');
  await library.getByLabel('Calendar history', { exact: true }).selectOption('5');
  await library.getByRole('button', { name: 'Refresh meetings', exact: true }).click();
  await library.getByText(/5 meeting entries found/).waitFor();
  await library.getByText(/Calendar views scanned: 5/).waitFor();
  const calendar = teams.frameLocator('iframe[title="Calendar"]');
  assert.equal(await calendar.locator('#previous-week').getAttribute('aria-label'), 'Go to previous week November 20, 2026');
  await library.getByRole('button', { name: /Open recap for Older calendar review/ }).click();
  await library.getByText('Opened in Teams. AI summary tab · Transcript tab · Meeting occurrence picker').waitFor();
  assert.equal(await calendar.locator('#previous-week').getAttribute('aria-label'), 'Go to previous week November 13, 2026');
  await library.getByLabel('Source', { exact: true }).selectOption('chat');
  await library.getByRole('button', { name: 'Check series for Weekly demo', exact: true }).click();
  await library.getByText(/Batch panel opened in Teams/).waitFor();
  await library.getByRole('button', { name: 'Series transcripts for Weekly demo', exact: true }).waitFor();
  await teams.getByRole('button', { name: 'Start', exact: true }).click();
  await teams.getByText('2 of 3 meetings have transcripts. Ready to download.').waitFor({ timeout: 30000 });
  assert.deepEqual(platformRequests.sort(), ['first', 'second']);
  await library.getByText(/3 calls in Teams .*2 transcripts retrieved/).waitFor();
  await library.locator('summary').filter({ hasText: '2 transcripts retrieved' }).click();
  await library.getByText(/Transcript retrieved .*Speakers: Speaker first/).waitFor();
  const pending = teams.waitForEvent('download');
  await teams.getByRole('button', { name: 'Download .zip', exact: true }).click();
  const zip = await pending;
  const bytes = await fs.readFile(await zip.path());
  assert.ok(bytes.includes('Fixture for first'));
  assert.ok(bytes.includes('Fixture for second'));
  assert.ok(!bytes.includes('10_30 AM - 11_00 AM'));
  console.log('PASS: meeting types, earlier Calendar views, older chats, recurrence checks, authenticated fixture retrieval and batch ZIP');

  // Start the deeper scan from the current fixture week and provide over 15 older chat pages.
  await teams.getByRole('button', { name: 'Calendar', exact: true }).click();
  await calendar.locator('#next-week').click();
  await teams.evaluate(() => window.fixtureAddChatPages(17, 160));
  await library.getByLabel('Source', { exact: true }).selectOption('all');
  await library.getByLabel('Calendar history', { exact: true }).selectOption('deep');
  await library.getByLabel('Search back to').fill('2026-08-12');
  await library.getByRole('button', { name: 'Refresh meetings', exact: true }).click();
  await library.getByRole('progressbar', { name: 'Scanning Calendar', exact: true }).waitFor();
  await library.getByText(/Calendar views checked: .*Next older view ends/).waitFor();
  await library.getByRole('progressbar', { name: 'Scanning Meeting Chats', exact: true }).waitFor();
  await library.getByText(/Chat lists checked: .*meeting chats found/).waitFor();
  await library.getByText(/Calendar views scanned: 16 · Meeting chats found: 19/).waitFor();
  assert.equal(await library.getByRole('heading', { name: 'Deep calendar review', exact: true }).count(), 1);
  assert.equal(await library.getByRole('heading', { name: 'Before cutoff meeting', exact: true }).count(), 0);
  await library.getByRole('progressbar', { name: 'Scan finished', exact: true }).waitFor();

  await teams.evaluate(() => window.fixtureAddChatPages(5, 650));
  await library.getByLabel('Calendar history', { exact: true }).selectOption('1');
  await library.getByRole('button', { name: 'Refresh meetings', exact: true }).click();
  await library.getByText(/Chat lists checked: 1 · 19 meeting chats found/).waitFor();
  await library.getByRole('button', { name: 'Stop scan', exact: true }).click();
  await library.getByText('Scan stopped', { exact: true }).waitFor();
  await library.getByText(/Calendar views scanned: 1 · Meeting chats found: 19/).waitFor();
  assert.equal(await library.getByRole('heading', { name: 'Deep calendar review', exact: true }).count(), 1);

  await library.getByLabel('Calendar history', { exact: true }).selectOption('deep');
  await library.getByLabel('Search back to').fill('2026-06-01');
  await library.getByRole('button', { name: 'Refresh meetings', exact: true }).click();
  await library.getByRole('progressbar', { name: 'Scanning Calendar', exact: true }).waitFor();
  await library.getByRole('button', { name: 'Stop scan', exact: true }).click();
  await library.getByText('Scan stopped', { exact: true }).waitFor();
  assert.match(await library.locator('#status').innerText(), /Calendar views scanned: [12] · Meeting chats found: 0/);
  assert.equal(await library.getByRole('heading', { name: 'Deep calendar review', exact: true }).count(), 1);
  console.log('PASS: date cutoff, more than 12 older Calendar views and 15 chat pages, live progress, and partial results when stopped');
} finally {
  await context.close();
  await fs.rm(profile, { recursive: true, force: true });
}
