(() => {
  const HOST = location.hostname.toLowerCase();
  const APP_TYPE = HOST.includes('outlook.') ? 'outlook' : 'teams';

  let debounceTimer = null;
  let initialScanDone = false;
  let lastSentPayloadHash = '';

  function slugify(str) {
    return String(str || '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 96);
  }

  function scrapeActiveTeamsMessages() {
    const root =
      document.querySelector('#chat-pane-list') ||
      document.querySelector('[data-tid="message-pane-list-viewport"]');
    if (!root) return [];

    const nodes = Array.from(
      root.querySelectorAll('[data-tid="chat-pane-item"], [data-tid="message-pane-body"]')
    );
    const out = [];
    for (const el of nodes.slice(-8)) {
      const bodyEl =
        el.querySelector('[data-tid="message-body-content"]') ||
        el.querySelector('[id^="content-"]') ||
        el;
      const text = (bodyEl.innerText || '').trim();
      if (!text) continue;
      const senderEl = el.querySelector(
        '[data-tid="message-author-name"], [data-tid="threadBodyDisplayName"]'
      );
      out.push({
        sender: senderEl ? senderEl.innerText.trim() : '',
        text: text.slice(0, 400),
      });
    }
    return out.slice(-5);
  }

  function getActiveTeamsChatTitle() {
    const header = document.querySelector('[data-tid="entity-header"]');
    if (!header) return '';
    const heading =
      header.querySelector('h1, h2, [role="heading"], [data-tid="chat-header-title"]') || header;
    return (heading.innerText || '').split(/\n+/)[0].trim();
  }

  function scanTeamsRail() {
    const container =
      document.querySelector('[data-testid="simple-collab-rail"]') ||
      document.querySelector('[data-tid="simple-collab-dnd-rail"]') ||
      document.querySelector('[data-tid="app-layout-area--mid-nav"]');
    if (!container) return [];

    const nodes = Array.from(
      container.querySelectorAll('[role="treeitem"], [data-tid="chat-list-item"]')
    );

    const activeTitle = getActiveTeamsChatTitle().toLowerCase();
    const activeMsgs = activeTitle ? scrapeActiveTeamsMessages() : [];

    const skipHeaders = new Set([
      'pinned',
      'chats',
      'recent',
      'teams and channels',
      'copilot',
      'discover',
      'ปักหมุด',
      'แชท',
      'ล่าสุด',
    ]);

    const seen = new Set();
    const events = [];

    for (const el of nodes) {
      const rawText = (el.innerText || '').trim();
      const aria = (el.getAttribute('aria-label') || '').trim();
      if (!rawText && !aria) continue;

      const lines = rawText
        .split(/\n+/)
        .map((l) => l.trim())
        .filter(Boolean);

      const title = lines[0] || aria.split(',')[0] || '';
      const lowerTitle = title.toLowerCase();
      if (!title || skipHeaders.has(lowerTitle) || seen.has(lowerTitle)) continue;
      seen.add(lowerTitle);

      const lowerAria = aria.toLowerCase();
      const hasUnreadBadge = Boolean(
        el.querySelector('[data-tid*="unread"], [aria-label*="unread" i], [aria-label*="ยังไม่ได้อ่าน"]')
      );
      const unread =
        hasUnreadBadge ||
        lowerAria.includes('unread') ||
        lowerAria.includes('ยังไม่ได้อ่าน') ||
        /\bunread\b/i.test(rawText);

      const mentioned =
        lowerAria.includes('mention') ||
        lowerAria.includes('กล่าวถึง') ||
        Boolean(el.querySelector('[data-tid*="mention"], [aria-label*="mention" i]'));

      const preview = lines.slice(1).join(' · ').slice(0, 240);
      const isCurrentRoom = activeTitle && lowerTitle === activeTitle;

      events.push({
        source: 'teams',
        roomId: slugify(title),
        title,
        sender: title,
        preview,
        unread,
        mentioned,
        ariaLabel: aria.slice(0, 260),
        recentMessages: isCurrentRoom ? activeMsgs : [],
      });

      if (events.length >= 30) break;
    }

    return events;
  }

  function scanOutlookMailList() {
    const rows = Array.from(
      document.querySelectorAll(
        '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
      )
    );
    if (rows.length === 0) return [];

    const seen = new Set();
    const events = [];

    for (const row of rows) {
      const convId = row.getAttribute('data-convid') || '';
      const aria = (row.getAttribute('aria-label') || '').trim();
      const rawText = (row.innerText || '').trim();
      if (!aria && !rawText) continue;

      const lines = rawText
        .split(/\n+/)
        .map((l) => l.trim())
        .filter(Boolean);

      const sender = lines[0] || '';
      const subject = lines[1] || aria.slice(0, 80);
      const preview = lines.slice(2).join(' · ').slice(0, 240);
      const roomId = convId || slugify(`${sender}|${subject}`);
      if (!roomId || seen.has(roomId)) continue;
      seen.add(roomId);

      const lowerAria = aria.toLowerCase();
      const unread =
        lowerAria.startsWith('unread') ||
        lowerAria.includes('ยังไม่ได้อ่าน') ||
        Boolean(row.querySelector('[aria-label*="Unread" i], [aria-label*="ยังไม่ได้อ่าน"]'));

      events.push({
        source: 'outlook',
        roomId,
        convId,
        title: subject || sender || '(No subject)',
        sender,
        preview: preview || aria.slice(0, 200),
        unread,
        mentioned: lowerAria.includes('mentioned you') || lowerAria.includes('กล่าวถึงคุณ'),
        ariaLabel: aria.slice(0, 280),
        recentMessages: [],
      });

      if (events.length >= 25) break;
    }

    return events;
  }

  function runPassiveScan(force = false) {
    try {
      const events = APP_TYPE === 'outlook' ? scanOutlookMailList() : scanTeamsRail();
      if (events.length === 0) return;

      const digest = events.map((e) => `${e.roomId}:${e.unread ? 1 : 0}:${e.preview.slice(0, 40)}`).join('|');
      if (!force && digest === lastSentPayloadHash) return;
      lastSentPayloadHash = digest;

      const isBaseline = !initialScanDone;
      initialScanDone = true;

      chrome.runtime
        .sendMessage({
          type: 'M365_OBSERVER_EVENTS',
          appType: APP_TYPE,
          isBaseline,
          events,
        })
        .catch(() => {
          // Service worker sleeping or extension reloaded
        });
    } catch {
      // Ignore transient DOM state during SPA navigation
    }
  }

  function scheduleScan() {
    clearTimeout(debounceTimer);
    debounceTimer = setTimeout(() => runPassiveScan(false), 2400);
  }

  function openItemInPage(item) {
    if (APP_TYPE === 'teams') {
      const needle = String(item.title || item.roomId || '').toLowerCase();
      const container =
        document.querySelector('[data-testid="simple-collab-rail"]') ||
        document.querySelector('[data-tid="simple-collab-dnd-rail"]') ||
        document.querySelector('[data-tid="app-layout-area--mid-nav"]') ||
        document;

      const nodes = Array.from(
        container.querySelectorAll('[role="treeitem"], [data-tid="chat-list-item"]')
      );
      const match =
        nodes.find((el) => (el.innerText || '').split(/\n+/)[0].trim().toLowerCase() === needle) ||
        nodes.find((el) => (el.innerText || '').toLowerCase().includes(needle));

      if (match) {
        match.scrollIntoView({ block: 'center' });
        match.click();
        return { ok: true };
      }
      return { ok: false, error: `Chat "${item.title}" not found in visible rail` };
    }

    // Outlook Mail
    const rows = Array.from(
      document.querySelectorAll(
        '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
      )
    );
    const match =
      (item.convId && rows.find((r) => r.getAttribute('data-convid') === item.convId)) ||
      rows.find((r) =>
        (r.innerText || '').toLowerCase().includes(String(item.title || '').toLowerCase())
      );

    if (match) {
      match.scrollIntoView({ block: 'center' });
      match.click();
      return { ok: true };
    }
    return { ok: false, error: `Email "${item.title}" not found in current list` };
  }

  async function insertDraftInPage(item, text) {
    const opened = openItemInPage(item);

    if (APP_TYPE === 'teams') {
      if (!opened.ok) return opened;
      // Wait briefly for compose box of the opened chat to mount
      await new Promise((r) => setTimeout(r, 700));

      const editor =
        document.querySelector('[data-tid="ckeditor"] [contenteditable="true"]') ||
        document.querySelector('[data-tid="compose-box"] [contenteditable="true"]') ||
        document.querySelector('[data-tid="app-layout-area--main"] [role="textbox"][contenteditable="true"]');

      if (!editor) {
        return { ok: false, error: 'Teams compose box not found' };
      }

      editor.focus();
      document.execCommand('insertText', false, text);
      return {
        ok: true,
        note: 'Draft inserted into Teams compose box (not sent). Review and press Enter to send.',
      };
    }

    // Outlook: try inserting into active reply editor if already open, else copy to clipboard & click Reply
    await new Promise((r) => setTimeout(r, 500));
    let editor = document.querySelector(
      '[data-app-section="MailReadCompose"] [role="textbox"][contenteditable="true"]'
    );

    if (!editor) {
      const replyBtn = document.querySelector(
        '#ReadingPaneContainerId button[aria-label="Reply" i], #ReadingPaneContainerId button[aria-label="ตอบกลับ"]'
      );
      if (replyBtn) {
        replyBtn.click();
        await new Promise((r) => setTimeout(r, 1100));
        editor = document.querySelector(
          '[data-app-section="MailReadCompose"] [role="textbox"][contenteditable="true"]'
        );
      }
    }

    if (editor) {
      editor.focus();
      document.execCommand('insertText', false, text);
      return {
        ok: true,
        note: 'Draft inserted into Outlook Reply editor (not sent).',
      };
    }

    try {
      await navigator.clipboard.writeText(text);
      return {
        ok: true,
        copiedToClipboard: true,
        note: 'Opened email and copied draft to clipboard (click Reply & Cmd/Ctrl+V).',
      };
    } catch {
      return { ok: false, error: 'Could not open Outlook reply editor' };
    }
  }

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || typeof msg !== 'object') return false;

    if (msg.type === 'M365_SCAN_NOW') {
      runPassiveScan(true);
      sendResponse({ ok: true });
      return false;
    }

    if (msg.type === 'M365_OPEN_ITEM') {
      sendResponse(openItemInPage(msg.item));
      return false;
    }

    if (msg.type === 'M365_INSERT_DRAFT_IN_PAGE') {
      insertDraftInPage(msg.item, msg.text)
        .then((res) => sendResponse(res))
        .catch((err) => sendResponse({ ok: false, error: String(err) }));
      return true;
    }

    return false;
  });

  function startObserver() {
    // Initial delayed scan after SPA finishes booting
    setTimeout(() => runPassiveScan(true), 4000);
    setTimeout(() => runPassiveScan(false), 9000);

    const mo = new MutationObserver(() => scheduleScan());
    mo.observe(document.documentElement, { childList: true, subtree: true });

    // Light periodic fallback while tab is open
    setInterval(() => {
      if (document.visibilityState === 'visible' || initialScanDone) {
        runPassiveScan(false);
      }
    }, 45_000);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', startObserver, { once: true });
  } else {
    startObserver();
  }
})();
