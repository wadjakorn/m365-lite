(() => {
  if (typeof chrome !== 'undefined' && chrome.runtime?.id) {
    if (globalThis.__m365LiteObserverRuntimeId === chrome.runtime.id) return;
    globalThis.__m365LiteObserverRuntimeId = chrome.runtime.id;
  }
  const HOST = location.hostname.toLowerCase();
  const APP_TYPE = HOST.includes('outlook.') ? 'outlook' : 'teams';

  let debounceTimer = null;
  let initialScanDone = false;
  let lastSentPayloadHash = '';
  let lastCalendarHash = '';

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  function slugify(str) {
    return String(str || '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 96);
  }

  function localDateKey(d = new Date()) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function scrapeActiveTeamsMessages(limit = 5) {
    const root =
      document.querySelector('#chat-pane-list') ||
      document.querySelector('[data-tid="message-pane-list-viewport"]') ||
      document.querySelector('[data-tid="app-layout-area--main"]');
    if (!root) return [];

    const nodes = Array.from(
      root.querySelectorAll('[data-tid="chat-pane-item"], [data-tid="message-pane-body"]')
    );
    const out = [];
    for (const el of nodes.slice(-(limit * 2))) {
      const bodyEl =
        el.querySelector('[data-tid="message-body-content"]') ||
        el.querySelector('[id^="content-"]') ||
        (el.getAttribute('data-tid') === 'message-pane-body' ? el : null);
      if (!bodyEl) continue;
      const text = (bodyEl.innerText || '').trim();
      if (!text) continue;
      const senderEl = el.querySelector(
        '[data-tid="message-author-name"], [data-tid="threadBodyDisplayName"]'
      );
      const timeEl = el.querySelector('time, [data-tid="timestamp"]');
      out.push({
        sender: senderEl ? senderEl.innerText.trim() : '',
        timestamp: timeEl ? (timeEl.getAttribute('datetime') || timeEl.innerText.trim()) : '',
        text: text.slice(0, 1200),
      });
    }
    return out.slice(-limit);
  }

  function getActiveTeamsChatTitle() {
    const header = document.querySelector('[data-tid="entity-header"]');
    if (!header) return '';
    const heading =
      header.querySelector('h1, h2, [role="heading"], [data-tid="chat-header-title"]') || header;
    return (heading.innerText || '').split(/\n+/)[0].trim();
  }

  function scanTeamsRail(limit = 30) {
    const container =
      document.querySelector('[data-testid="simple-collab-rail"]') ||
      document.querySelector('[data-tid="simple-collab-dnd-rail"]') ||
      document.querySelector('[data-tid="app-layout-area--mid-nav"]');
    if (!container) return [];

    const nodes = Array.from(
      container.querySelectorAll('[role="treeitem"], [data-tid="chat-list-item"]')
    );

    const activeTitle = getActiveTeamsChatTitle().toLowerCase();
    const activeMsgs = activeTitle ? scrapeActiveTeamsMessages(5) : [];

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

      if (events.length >= limit) break;
    }

    return events;
  }

  function scanOutlookMailList(limit = 25) {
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

      // Strip Outlook avatar monogram (e.g. "J", "JM", "ก") rendered as the first text node
      while (lines.length >= 3 && /^[A-Za-z0-9\u0E00-\u0E7F]{1,2}$/.test(lines[0])) {
        lines.shift();
      }

      const sender = lines[0] || '';
      const subject = lines[1] || aria.slice(0, 80);
      const previewLines = lines
        .slice(2)
        .filter((l) => !/^\d{1,2}:\d{2}(\s*(AM|PM))?$/i.test(l));
      const preview = previewLines.join(' · ').slice(0, 260);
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
        ariaLabel: aria.slice(0, 420),
        recentMessages: [],
      });

      if (events.length >= limit) break;
    }

    return events;
  }

  // Parse Outlook Calendar event aria-label into structured timestamps for Meeting-Aware DND & Digest
  function parseTimeToken(hStr, mStr, ampm) {
    let h = Number(hStr);
    const m = Number(mStr);
    if (!Number.isFinite(h) || !Number.isFinite(m) || m > 59) return null;
    if (ampm) {
      const a = ampm.toLowerCase();
      if (a === 'pm' && h < 12) h += 12;
      if (a === 'am' && h === 12) h = 0;
    }
    if (h > 23) return null;
    return { h, m };
  }

  function parseDateFromAria(aria, now = new Date()) {
    const months = {
      january: 0, jan: 0,
      february: 1, feb: 1,
      march: 2, mar: 2,
      april: 3, apr: 3,
      may: 4,
      june: 5, jun: 5,
      july: 6, jul: 6,
      august: 7, aug: 7,
      september: 8, sep: 8, sept: 8,
      october: 9, oct: 9,
      november: 10, nov: 10,
      december: 11, dec: 11,
    };

    // Match "December 15, 2026" or "Dec 15, 2026" or "15 December 2026"
    const m1 = /\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2})(?:,?\s+(\d{4}))?/i.exec(
      aria
    );
    if (m1) {
      const month = months[m1[1].toLowerCase()];
      const day = Number(m1[2]);
      const year = m1[3] ? Number(m1[3]) : now.getFullYear();
      if (month !== undefined && day >= 1 && day <= 31) {
        return new Date(year, month, day);
      }
    }

    const m2 = /\b(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?:\s+(\d{4}))?/i.exec(
      aria
    );
    if (m2) {
      const day = Number(m2[1]);
      const month = months[m2[2].toLowerCase()];
      const year = m2[3] ? Number(m2[3]) : now.getFullYear();
      if (month !== undefined && day >= 1 && day <= 31) {
        return new Date(year, month, day);
      }
    }

    // Match Thai months (e.g. "17 ธันวาคม 2569" or "17 ธ.ค. 2569")
    const thaiMonths = {
      'มกราคม': 0, 'ม.ค.': 0,
      'กุมภาพันธ์': 1, 'ก.พ.': 1,
      'มีนาคม': 2, 'มี.ค.': 2,
      'เมษายน': 3, 'เม.ย.': 3,
      'พฤษภาคม': 4, 'พ.ค.': 4,
      'มิถุนายน': 5, 'มิ.ย.': 5,
      'กรกฎาคม': 6, 'ก.ค.': 6,
      'สิงหาคม': 7, 'ส.ค.': 7,
      'กันยายน': 8, 'ก.ย.': 8,
      'ตุลาคม': 9, 'ต.ค.': 9,
      'พฤศจิกายน': 10, 'พ.ย.': 10,
      'ธันวาคม': 11, 'ธ.ค.': 11,
    };
    const mTh = /(\d{1,2})\s*(มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม|ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.)(?:\s*(\d{4}))?/.exec(aria);
    if (mTh) {
      const day = Number(mTh[1]);
      const month = thaiMonths[mTh[2]];
      let year = mTh[3] ? Number(mTh[3]) : now.getFullYear();
      if (year > 2400) year -= 543; // Buddhist Era -> CE
      if (month !== undefined && day >= 1 && day <= 31) {
        return new Date(year, month, day);
      }
    }

    // Match ISO date YYYY-MM-DD
    const m3 = /\b(\d{4})-(\d{1,2})-(\d{1,2})\b/.exec(aria);
    if (m3) {
      return new Date(Number(m3[1]), Number(m3[2]) - 1, Number(m3[3]));
    }

    // Do not blindly assume unknown dates are today
    return null;
  }

  function parseCalendarEvent(el, now = new Date()) {
    // Outlook renders an outer [data-calitemid] wrapper with no aria-label around an inner
    // [role="button"][aria-label] containing the real date, time, and Busy/Free/Canceled metadata.
    // Skip outer wrappers that wrap an inner labeled button so we never create ghost undated events.
    if (!el.getAttribute('aria-label') && el.querySelector('[role="button"][aria-label]')) {
      return null;
    }

    const aria = (el.getAttribute('aria-label') || '').trim();
    const text = (el.innerText || '').trim();
    const calId =
      el.getAttribute('data-calitemid') ||
      el.closest('[data-calitemid]')?.getAttribute('data-calitemid') ||
      '';

    if (!aria || aria.length < 12) return null;

    const parsedDate = parseDateFromAria(aria, now);
    // Never fabricate today's date when Outlook's aria-label has no parseable date.
    if (!parsedDate) return null;

    const title = (text.split(/\n+/)[0] || aria.split(',')[0] || '').trim();
    if (!title) return null;

    const lowerAria = aria.toLowerCase();
    const lowerTitle = title.toLowerCase();
    const cancelled =
      /^(canceled|cancelled|ยกเลิก)\s*[:：\-]/.test(lowerTitle) ||
      lowerAria.includes('canceled:') ||
      lowerAria.includes('cancelled:') ||
      lowerAria.includes('ยกเลิก');
    const declined =
      /\bdeclined\b/.test(lowerAria) ||
      lowerAria.includes('response: declined') ||
      lowerAria.includes('ปฏิเสธ');
    const isFree =
      lowerAria.includes('show as free') ||
      /\bstatus:\s*free\b/.test(lowerAria) ||
      /,\s*free(?:\s*,|$)/.test(lowerAria) ||
      lowerAria.includes('แสดงเป็นว่าง') ||
      /,\s*ว่าง(?:\s*,|$)/.test(lowerAria);
    const tentative =
      /,\s*tentative(?:\s*,|$)/.test(lowerAria) ||
      lowerAria.includes('ไม่แน่นอน');
    const allDay = lowerAria.includes('all day') || lowerAria.includes('ตลอดวัน');

    // Find start and end times (e.g. "10:00 AM to 11:00 AM", "14:00 - 15:00", "10:00 ถึง 11:00")
    const timeRegex = /(\d{1,2}):(\d{2})\s*(AM|PM)?/gi;
    const matches = [];
    let match;
    while ((match = timeRegex.exec(aria)) !== null && matches.length < 2) {
      const t = parseTimeToken(match[1], match[2], match[3]);
      if (t) matches.push(t);
    }

    if (!allDay && matches.length === 0) return null;

    const dateKey = localDateKey(parsedDate);
    let startMs = null;
    let endMs = null;
    let timeLabel = allDay ? 'All day' : '';

    if (!allDay && matches.length >= 1) {
      const startDate = new Date(
        parsedDate.getFullYear(),
        parsedDate.getMonth(),
        parsedDate.getDate(),
        matches[0].h,
        matches[0].m,
        0,
        0
      );
      startMs = startDate.getTime();
      const endTok = matches[1] || { h: matches[0].h + 1, m: matches[0].m };
      const endDate = new Date(
        parsedDate.getFullYear(),
        parsedDate.getMonth(),
        parsedDate.getDate(),
        endTok.h,
        endTok.m,
        0,
        0
      );
      endMs = endDate.getTime();
      if (endMs <= startMs) {
        endMs = startMs + 30 * 60 * 1000;
      }
      const fmt = (t) => `${String(t.h).padStart(2, '0')}:${String(t.m).padStart(2, '0')}`;
      timeLabel = matches[1] ? `${fmt(matches[0])}–${fmt(matches[1])}` : fmt(matches[0]);
    }

    return {
      id: calId || slugify(`${dateKey}|${timeLabel}|${title}`),
      title: title.slice(0, 140),
      dateKey,
      startMs,
      endMs,
      timeLabel,
      allDay,
      cancelled,
      declined,
      isFree,
      tentative,
      rawDetails: aria.slice(0, 320),
    };
  }

  function scanOutlookCalendar(limit = 40) {
    const surface =
      document.querySelector('[data-app-section="CalendarModuleSurface"]') ||
      (location.pathname.includes('/calendar') ? document.querySelector('#MainModule') : null);
    if (!surface) return [];

    const nodes = Array.from(
      surface.querySelectorAll('[role="button"][aria-label]')
    );
    const seen = new Set();
    const out = [];
    const now = new Date();

    for (const el of nodes) {
      const parsed = parseCalendarEvent(el, now);
      if (!parsed) continue;
      const dedupeKey = `${parsed.dateKey}|${parsed.timeLabel}|${parsed.title.toLowerCase()}`;
      if (seen.has(parsed.id) || seen.has(dedupeKey)) continue;
      seen.add(parsed.id);
      seen.add(dedupeKey);
      out.push(parsed);
      if (out.length >= limit) break;
    }

    return out;
  }

  function runPassiveScan(force = false) {
    try {
      const events = APP_TYPE === 'outlook' ? scanOutlookMailList() : scanTeamsRail();
      if (events.length > 0) {
        const digest = events
          .map((e) => `${e.roomId}:${e.unread ? 1 : 0}:${e.preview.slice(0, 40)}`)
          .join('|');
        if (force || digest !== lastSentPayloadHash) {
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
            .catch(() => {});
        }
      }

      if (APP_TYPE === 'outlook') {
        const calEvents = scanOutlookCalendar();
        if (calEvents.length > 0) {
          const calHash = calEvents.map((c) => `${c.id}:${c.startMs}:${c.endMs}`).join('|');
          if (force || calHash !== lastCalendarHash) {
            lastCalendarHash = calHash;
            chrome.runtime
              .sendMessage({
                type: 'M365_CALENDAR_SNAPSHOT',
                events: calEvents,
                capturedAt: Date.now(),
                url: location.href,
              })
              .catch(() => {});
          }
        }
      }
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
        return { ok: true, matchedTitle: (match.innerText || '').split(/\n+/)[0].trim() };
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
      return { ok: true, convId: match.getAttribute('data-convid') || '' };
    }
    return { ok: false, error: `Email "${item.title}" not found in current list` };
  }

  async function insertDraftInPage(item, text) {
    const opened = openItemInPage(item);

    if (APP_TYPE === 'teams') {
      if (!opened.ok) return opened;
      await sleep(700);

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

    // Outlook: try inserting into active reply editor if already open, else click Reply
    await sleep(500);
    let editor = document.querySelector(
      '[data-app-section="MailReadCompose"] [role="textbox"][contenteditable="true"]'
    );

    if (!editor) {
      const replyBtn = document.querySelector(
        '#ReadingPaneContainerId button[aria-label="Reply" i], #ReadingPaneContainerId button[aria-label="ตอบกลับ"]'
      );
      if (replyBtn) {
        replyBtn.click();
        await sleep(1100);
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

  // ---- Phase 2A: Zero-Playwright Extension Relay RPC Handlers ----

  async function handleRpcExec(method, params = {}) {
    if (method === 'm365_debug_dom') {
      const roleCounts = {};
      document.querySelectorAll('[role]').forEach((el) => {
        const r = el.getAttribute('role');
        if (r) roleCounts[r] = (roleCounts[r] || 0) + 1;
      });
      const dataTids = Array.from(document.querySelectorAll('[data-tid]'))
        .map((el) => el.getAttribute('data-tid'))
        .filter(Boolean);
      return {
        target: APP_TYPE,
        url: location.href,
        title: document.title,
        roleCounts,
        sampleDataTids: Array.from(new Set(dataTids)).slice(0, 60),
      };
    }

    if (APP_TYPE === 'teams') {
      if (method === 'teams_list_chats') {
        const limit = Number(params.limit || 20);
        const query = String(params.query || '').trim().toLowerCase();
        let chats = scanTeamsRail(Math.max(limit * 2, 40)).map((e) => ({
          name: e.title,
          preview: e.preview,
          unread: e.unread,
          mentioned: e.mentioned,
        }));
        if (query) {
          chats = chats.filter(
            (c) =>
              c.name.toLowerCase().includes(query) ||
              c.preview.toLowerCase().includes(query)
          );
        }
        return { url: location.href, count: Math.min(chats.length, limit), chats: chats.slice(0, limit) };
      }

      if (method === 'teams_read_chat') {
        const chatName = String(params.chatName || '').trim();
        const limit = Number(params.limit || 20);
        if (!chatName) throw new Error('chatName is required');
        const opened = openItemInPage({ title: chatName });
        if (!opened.ok) throw new Error(opened.error);
        await sleep(1100);
        const messages = scrapeActiveTeamsMessages(limit);
        return {
          chatName: opened.matchedTitle || chatName,
          count: messages.length,
          messages,
        };
      }

      if (method === 'teams_send_message') {
        const chatName = String(params.chatName || '').trim();
        const message = String(params.message || '').trim();
        const confirmSend = Boolean(params.confirmSend);
        if (!chatName) throw new Error('chatName is required');
        if (!message) throw new Error('message is required');

        const inserted = await insertDraftInPage({ title: chatName }, message);
        if (!inserted.ok) throw new Error(inserted.error);

        if (!confirmSend) {
          return {
            status: 'draft_ready',
            sent: false,
            chatName,
            message,
            note: 'Message typed into Teams compose box (not sent). Pass confirmSend=true to actually send.',
          };
        }

        await sleep(300);
        const sendBtn =
          document.querySelector('[data-tid="send-message-button"]') ||
          document.querySelector('button[name="send"]') ||
          document.querySelector('button[aria-label="Send" i]') ||
          document.querySelector('button[aria-label="ส่ง"]');

        if (!sendBtn) {
          throw new Error('Teams Send button not found');
        }
        sendBtn.click();
        await sleep(600);
        return {
          status: 'sent',
          sent: true,
          chatName,
          message,
        };
      }

      throw new Error(`Unsupported Teams RPC method: ${method}`);
    }

    // Outlook tab RPCs
    if (method === 'mail_list_emails') {
      const limit = Number(params.limit || 20);
      const unreadOnly = Boolean(params.unreadOnly);
      let emails = scanOutlookMailList(Math.max(limit * 2, 40)).map((e) => ({
        convId: e.convId,
        sender: e.sender,
        subject: e.title,
        preview: e.preview,
        unread: e.unread,
        summary: e.ariaLabel,
      }));
      if (unreadOnly) {
        emails = emails.filter((e) => e.unread);
      }
      return {
        folder: params.folder || 'inbox',
        url: location.href,
        count: Math.min(emails.length, limit),
        emails: emails.slice(0, limit),
      };
    }

    if (method === 'mail_search_emails') {
      const query = String(params.query || '').trim();
      const limit = Number(params.limit || 15);
      if (!query) throw new Error('query is required');

      const searchBox =
        document.querySelector('#topSearchInput') ||
        document.querySelector('#O365_NavHeader input[type="search"]') ||
        document.querySelector('input[aria-label*="Search" i]') ||
        document.querySelector('input[aria-label*="ค้นหา"]');

      if (searchBox) {
        searchBox.focus();
        searchBox.value = query;
        searchBox.dispatchEvent(new Event('input', { bubbles: true }));
        searchBox.dispatchEvent(
          new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true })
        );
        await sleep(2200);
      }

      const emails = scanOutlookMailList(limit).map((e) => ({
        convId: e.convId,
        sender: e.sender,
        subject: e.title,
        preview: e.preview,
        unread: e.unread,
        summary: e.ariaLabel,
      }));
      return { query, count: emails.length, emails };
    }

    if (method === 'mail_read_email') {
      const { convId, query, index = 0 } = params;
      const rows = Array.from(
        document.querySelectorAll(
          '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
        )
      );
      if (rows.length === 0) {
        throw new Error('Outlook mail list is not visible in this tab');
      }

      let match = null;
      if (convId) {
        match = rows.find((r) => r.getAttribute('data-convid') === convId);
      }
      if (!match && query) {
        const q = String(query).toLowerCase();
        match = rows.find(
          (r) =>
            (r.innerText || '').toLowerCase().includes(q) ||
            (r.getAttribute('aria-label') || '').toLowerCase().includes(q)
        );
      }
      if (!match) {
        if (params.strict) {
          throw new Error("Matching email is not visible in the Outlook list right now — open or scroll to it in Outlook first.");
        }
        match = rows[Math.max(0, Math.min(Number(index) || 0, rows.length - 1))];
      }
      if (!match) throw new Error('Matching email not found');

      match.scrollIntoView({ block: 'center' });
      match.click();
      await sleep(1300);

      const pane =
        document.querySelector('#ReadingPaneContainerId') ||
        document.querySelector('[data-app-section="MailReadCompose"]');
      if (!pane) throw new Error('Reading pane did not open');

      const subject =
        pane.querySelector('[role="heading"]')?.innerText?.trim() ||
        pane.querySelector('span[title]')?.innerText?.trim() ||
        '';
      const bodyNodes = Array.from(
        pane.querySelectorAll('[aria-label="Message body"], #UniqueMessageBody, .wide-content-host')
      );
      const body =
        bodyNodes.length > 0
          ? bodyNodes.map((n) => (n.innerText || '').trim()).filter(Boolean).join('\n\n---\n\n')
          : (pane.innerText || '').trim();

      return {
        convId: match.getAttribute('data-convid') || '',
        summary: (match.getAttribute('aria-label') || '').slice(0, 260),
        subject,
        body: body.slice(0, 12_000),
      };
    }

    if (method === 'calendar_list_events') {
      const limit = Number(params.limit || 25);
      const events = scanOutlookCalendar(limit).map((e) => ({
        id: e.id,
        title: e.title,
        dateKey: e.dateKey,
        timeLabel: e.timeLabel,
        startMs: e.startMs,
        endMs: e.endMs,
        details: e.rawDetails,
      }));
      if (events.length === 0 && !location.pathname.includes('/calendar')) {
        throw new Error('Outlook tab is not currently on Calendar view');
      }
      return { view: params.view || 'workweek', url: location.href, count: events.length, events };
    }

    throw new Error(`Unsupported Outlook RPC method in page: ${method}`);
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

    if (msg.type === 'M365_RPC_EXEC') {
      handleRpcExec(msg.method, msg.params || {})
        .then((data) => sendResponse({ ok: true, data }))
        .catch((err) =>
          sendResponse({ ok: false, error: err instanceof Error ? err.message : String(err) })
        );
      return true;
    }

    return false;
  });

  function startObserver() {
    setTimeout(() => runPassiveScan(true), 4000);
    setTimeout(() => runPassiveScan(false), 9000);

    const mo = new MutationObserver(() => {
      if (!chrome.runtime?.id) {
        mo.disconnect();
        return;
      }
      scheduleScan();
    });
    mo.observe(document.documentElement, { childList: true, subtree: true });

    const iv = setInterval(() => {
      if (!chrome.runtime?.id) {
        mo.disconnect();
        clearInterval(iv);
        return;
      }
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
