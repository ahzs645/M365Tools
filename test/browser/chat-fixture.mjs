const title = 'Fixture chat';
const chatId = '19:fixture-history@thread.v2';
export const fixture = `<!doctype html><title>${title} | Microsoft Teams</title>
  <h2>Sidebar</h2>
  <header id="chat-header-${chatId}"><h2>${title}</h2></header>
  <div data-tid="message-pane-list-viewport" style="height: 200px; overflow-y: auto; overflow-anchor: none">
    <div id="chat-pane-list" style="position: relative"></div>
  </div><script src="/fixture.js"></script>`;

export const fixtureScript = `(${function renderVirtualChat() {
  const runway = document.getElementById('chat-pane-list');
  const viewport = runway.parentElement;
  const rowHeight = 50;
  let oldest = 9;
  let olderRequested = false;

  function render() {
    runway.style.height = `${(25 - oldest) * rowHeight}px`;
    runway.replaceChildren();
    const first = oldest + Math.floor(viewport.scrollTop / rowHeight);
    const end = Math.min(25, first + 6);
    for (let number = first; number < end; number++) {
      const row = document.createElement('div');
      row.dataset.tid = 'chat-pane-message';
      row.dataset.mid = String(Date.UTC(2026, 0, number));
      row.style.cssText = `position: absolute; top: ${(number - oldest) * rowHeight}px; height: ${rowHeight}px`;
      const text = document.createElement('div');
      text.id = `content-${row.dataset.mid}`;
      text.textContent = `Fixture message ${number}`;
      row.append(text);
      runway.append(row);
    }
  }

  render();
  viewport.scrollTop = viewport.scrollHeight - viewport.clientHeight - 100;
  render();
  if (location.pathname === '/api-export') {
    document.addEventListener('teams-extractor-update-bridge', () => queueMicrotask(() => {
      let bridge = document.getElementById('teams-extractor-context-bridge');
      if (!bridge) {
        bridge = document.createElement('div');
        bridge.hidden = true;
        bridge.id = 'teams-extractor-context-bridge';
        document.body.append(bridge);
      }
      bridge.setAttribute('data-token', 'skype_token fixture-only');
      bridge.setAttribute('data-conversation-id', '19:fixture-history@thread.v2');
    }));
  }
  viewport.addEventListener('scroll', () => {
    render();
    if (viewport.scrollTop !== 0 || olderRequested) return;
    olderRequested = true;
    fetch('/api/chatsvc/amer/v1/users/ME/conversations/19%3Afixture-history%40thread.v2/messages?pageSize=8');
    fetch('/api/chatsvc/amer/v1/$batch', { method: 'POST' });
    setTimeout(() => {
      oldest = 1;
      render();
      viewport.scrollTop = 8 * rowHeight;
      render();
    }, 350);
  });
}.toString()})()`;
