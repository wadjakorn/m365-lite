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

  // Teams/Outlook draw Fluent icons (thread chevron, meeting, pin, flag) as Private Use Area
  // glyphs that leak into innerText as their own lines. Strip them (and zero-width chars)
  // before reading lines, or an icon ends up as the "sender"/chat name.
  const ICON_GLYPHS = /[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g;
  function textLines(str) {
    return String(str || '')
      .replace(ICON_GLYPHS, '')
      .split(/\n+/)
      .map((l) => l.trim())
      .filter(Boolean);
  }
  function firstLineOf(el) {
    return textLines(el?.innerText)[0] || '';
  }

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
    return firstLineOf(heading);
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

      const lines = textLines(rawText);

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

      const tailLines = lines.slice(1);
      const preview = tailLines.join(' · ').slice(0, 240);
      const isCurrentRoom = activeTitle && lowerTitle === activeTitle;

      // Detect whether the latest message was sent by "You" / "คุณ" or is an unsent Draft
      const hasDraft =
        tailLines.some((l) => /^(?:draft|แบบร่าง)\s*[:：]/i.test(l)) ||
        /\b(?:draft|แบบร่าง)\s*[:：]/i.test(aria);

      const repliedByMe =
        !unread &&
        !hasDraft &&
        (tailLines.some((l) => /^(?:you|คุณ)\s*[:：]/i.test(l)) ||
          // aria is comma-separated; only a segment that *starts* with "You:" counts
          // (so "Thank you: ..." / "for you: ..." inside a preview does not)
          aria.split(/[,،]/).some((seg) => /^\s*(?:you|คุณ)\s*[:：]/i.test(seg)));

      // Detect group/meeting chat vs 1:1 DM
      const otherPrefixInPreview = tailLines.some(
        (l) =>
          /^[A-Za-z\u0E00-\u0E7F][A-Za-z0-9\u0E00-\u0E7F ._\-]{1,28}[:：]\s+.+/.test(l) &&
          !/^(?:you|คุณ|draft|แบบร่าง|https?)$/i.test(l.split(/[:：]/)[0].trim())
      );
      const isGroupChat =
        lowerAria.includes('group chat') ||
        lowerAria.includes('meeting chat') ||
        lowerAria.includes('การแชทกลุ่ม') ||
        lowerAria.includes('การแชทการประชุม') ||
        title.includes(',') ||
        otherPrefixInPreview;

      // Parse time-of-day from rail lines/aria so we only track recent (today) read-but-unreplied chats
      const nowDate = new Date();
      let isRecentToday = false;
      let lastMessageMs = null;
      // Only short, timestamp-like rail lines count; message preview text ("in 5 min", "just now?")
      // must not mark a chat as recent.
      const tsText = tailLines
        .map((l) => l.trim())
        .filter((l) => l.length > 0 && l.length <= 20 && !/[:：]\s/.test(l))
        .join(' ');
      const hasOldDateMarker =
        /\b(?:yesterday|เมื่อวาน|mon|tue|wed|thu|fri|sat|sun|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b/i.test(tsText) ||
        /\b\d{1,2}\/\d{1,2}(?:\/\d{2,4})?\b/.test(tsText);

      if (!hasOldDateMarker) {
        const relMin = /\b(\d{1,2})\s*(?:m|min|mins|นาที)\b/i.exec(tsText);
        const relHr = /\b(\d{1,2})\s*(?:h|hr|hrs|ชม\.?)\b/i.exec(tsText);
        const todMatch = /\b(\d{1,2}):(\d{2})\s*(AM|PM)?\b/i.exec(tsText);
        if (/\b(?:just now|now|เมื่อสักครู่)\b/i.test(tsText)) {
          isRecentToday = true;
          lastMessageMs = nowDate.getTime();
        } else if (relMin) {
          isRecentToday = true;
          lastMessageMs = nowDate.getTime() - Number(relMin[1]) * 60_000;
        } else if (relHr) {
          isRecentToday = true;
          lastMessageMs = nowDate.getTime() - Number(relHr[1]) * 3600_000;
        } else if (todMatch) {
          const t = parseTimeToken(todMatch[1], todMatch[2], todMatch[3]);
          if (t) {
            const candidate = new Date(
              nowDate.getFullYear(),
              nowDate.getMonth(),
              nowDate.getDate(),
              t.h,
              t.m,
              0,
              0
            );
            // Guard against future clock skew
            if (candidate.getTime() <= nowDate.getTime() + 10 * 60_000) {
              isRecentToday = true;
              lastMessageMs = candidate.getTime();
            }
          }
        }
      }

      events.push({
        source: 'teams',
        roomId: slugify(title),
        title,
        sender: title,
        preview,
        unread,
        mentioned,
        repliedByMe,
        hasDraft,
        isGroupChat,
        isRecentToday,
        lastMessageMs,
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

      const lines = textLines(rawText);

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
      const flagged =
        lowerAria.includes('flagged') ||
        lowerAria.includes('ตั้งค่าสถานะแล้ว') ||
        Boolean(row.querySelector('[aria-label*="Unflag" i], [aria-label*="Flagged" i], [aria-label*="เอาค่าสถานะออก"]'));
      const pinned =
        lowerAria.includes('pinned') ||
        lowerAria.includes('ปักหมุดแล้ว') ||
        Boolean(row.querySelector('[aria-label*="Unpin" i], [aria-label*="เลิกปักหมุด"]'));
      const hasAttachment =
        lowerAria.includes('has attachments') ||
        lowerAria.includes('มีสิ่งที่แนบมา') ||
        Boolean(row.querySelector('[aria-label*="attachment" i], [aria-label*="สิ่งที่แนบมา"]'));
      const categories = Array.from(
        row.querySelectorAll('[data-testid*="category" i], [aria-label*="category" i], [title*="category" i]')
      )
        .map((c) => (c.innerText || c.getAttribute('title') || c.getAttribute('aria-label') || '').trim())
        .filter((c) => c && c.length < 40);
      const emailMatch = /[a-z0-9._%+-]+@([a-z0-9.-]+\.[a-z]{2,})/i.exec(`${sender} ${aria}`);
      const senderDomain = emailMatch ? emailMatch[1].toLowerCase() : '';

      events.push({
        source: 'outlook',
        roomId,
        convId,
        title: subject || sender || '(No subject)',
        sender,
        senderDomain,
        preview: preview || aria.slice(0, 200),
        unread,
        flagged,
        pinned,
        hasAttachment,
        categories: Array.from(new Set(categories)),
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

    const title = (textLines(text)[0] || aria.split(',')[0] || '').trim();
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

  function setNativeInputValue(input, value) {
    const proto =
      input instanceof HTMLTextAreaElement
        ? window.HTMLTextAreaElement.prototype
        : window.HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
    if (setter) setter.call(input, value);
    else input.value = value;
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
  }

  const TOPBAR_SEARCH_SELECTOR =
    '#topSearchInput, input[data-tid="AUTOSUGGEST_INPUT"], [data-tid="app-layout-area--title-bar"] input';

  async function withTopBarVisible(fn) {
    const root = document.documentElement;
    const wasHidden = root.classList.contains('m365-hide-topbar');
    if (wasHidden) {
      root.classList.remove('m365-hide-topbar');
      // Outlook/Teams unmount the search box while the top bar is display:none and take
      // ~150ms+ to render it again once shown; wait for it instead of a fixed short sleep.
      for (let i = 0; i < 40 && !document.querySelector(TOPBAR_SEARCH_SELECTOR); i++) {
        await sleep(50);
      }
    }
    try {
      return await fn();
    } finally {
      if (wasHidden) {
        root.classList.add('m365-hide-topbar');
      }
    }
  }

  function findScrollableContainer(rootEl) {
    if (!rootEl) return null;
    const candidates = [
      rootEl,
      ...Array.from(rootEl.querySelectorAll('[data-is-scrollable="true"], .customScrollBar, [role="listbox"], [role="tree"]')),
    ];
    let cur = rootEl.parentElement;
    for (let i = 0; i < 6 && cur; i++) {
      candidates.push(cur);
      cur = cur.parentElement;
    }
    for (const el of candidates) {
      if (!el || el === document.body || el === document.documentElement) continue;
      if (el.scrollHeight > el.clientHeight + 24 && el.clientHeight > 80) {
        const style = getComputedStyle(el);
        if (/(auto|scroll|overlay)/.test(style.overflowY || style.overflow || '')) {
          return el;
        }
      }
    }
    return null;
  }

  function normalizeSearchText(str) {
    return String(str || '')
      .replace(/^((re|fw|fwd|ตอบกลับ|ส่งต่อ)\s*:\s*)+/i, '')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase();
  }

  function getOutlookMailRows() {
    return Array.from(
      document.querySelectorAll(
        '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
      )
    );
  }

  function matchOutlookRow(rows, item, { allowFuzzy = false } = {}) {
    if (!rows || rows.length === 0) return null;
    // A known conversation id is authoritative: never fall back to subject/fuzzy matching, or a
    // same-subject row (recurring invite, Jira update thread) gets opened or replied to instead.
    const convId = String(item?.convId || '').trim();
    if (convId) {
      return rows.find((r) => r.getAttribute('data-convid') === convId) || null;
    }

    const rawTitle = String(item?.title || '').trim().toLowerCase();
    const normTitle = normalizeSearchText(item?.title);
    const shortTitle = normTitle.slice(0, 48);
    const normSender = String(item?.sender || '').trim().toLowerCase();
    const normPreview = String(item?.preview || '').replace(/\s+/g, ' ').trim().toLowerCase().slice(0, 36);

    const haystacks = rows.map((r) => ({
      row: r,
      text: `${r.innerText || ''} ${r.getAttribute('aria-label') || ''}`.replace(/\s+/g, ' ').toLowerCase(),
    }));

    if (rawTitle.length >= 3) {
      const exact = haystacks.find((h) => h.text.includes(rawTitle));
      if (exact) return exact.row;
    }
    if (shortTitle.length >= 4) {
      const byNorm = haystacks.find((h) => h.text.includes(shortTitle));
      if (byNorm) return byNorm.row;
    }
    if (normSender.length >= 2 && normPreview.length >= 10) {
      const bySenderPreview = haystacks.find((h) => h.text.includes(normSender) && h.text.includes(normPreview));
      if (bySenderPreview) return bySenderPreview.row;
    }

    if (allowFuzzy) {
      const tokens = [...new Set(`${normTitle} ${normSender}`.split(/[^\p{L}\p{N}]+/u).filter((t) => t.length >= 3))];
      if (tokens.length > 0) {
        let best = null;
        let bestScore = 0;
        for (const h of haystacks) {
          let hits = 0;
          for (const t of tokens) {
            if (h.text.includes(t)) hits++;
          }
          const ratio = hits / tokens.length;
          if (hits >= Math.min(2, tokens.length) && ratio >= 0.5 && hits > bestScore) {
            bestScore = hits;
            best = h.row;
          }
        }
        if (best) return best;
      }
    }
    return null;
  }

  async function ensureOutlookMailView() {
    if (!location.pathname.includes('/calendar') && getOutlookMailRows().length > 0) {
      return true;
    }
    const mailNav =
      document.querySelector('#LeftRail [aria-label="Mail" i]') ||
      document.querySelector('#LeftRail [aria-label="จดหมาย"]') ||
      document.querySelector('[data-app-section="LeftRail"] [aria-label="Mail" i]') ||
      document.querySelector('a[href*="/mail"]') ||
      document.querySelector('button[aria-label="Mail" i]');
    if (mailNav) {
      mailNav.click();
      for (let i = 0; i < 10; i++) {
        await sleep(250);
        if (getOutlookMailRows().length > 0) return true;
      }
    }
    return getOutlookMailRows().length > 0;
  }

  async function runOutlookSearchQuery(query) {
    const q = String(query || '').trim();
    if (!q) return false;
    return withTopBarVisible(async () => {
      const searchBox =
        document.querySelector('#topSearchInput') ||
        document.querySelector('#O365_NavHeader input[type="search"]') ||
        document.querySelector('#O365_NavHeader input[aria-label*="Search" i]') ||
        document.querySelector('input[aria-label*="Search" i]') ||
        document.querySelector('input[aria-label*="ค้นหา"]');
      if (!searchBox) return false;

      searchBox.focus();
      searchBox.click();
      await sleep(80);
      setNativeInputValue(searchBox, q);
      await sleep(120);

      for (const type of ['keydown', 'keypress', 'keyup']) {
        searchBox.dispatchEvent(
          new KeyboardEvent(type, { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true })
        );
      }

      const submitBtn =
        document.querySelector('#O365_NavHeader button[aria-label="Search" i]') ||
        document.querySelector('#O365_NavHeader button[aria-label="ค้นหา"]') ||
        document.querySelector('button[aria-label="Search" i][type="button"]');
      if (submitBtn) {
        await sleep(120);
        submitBtn.click();
      }
      // let Outlook commit the query before the top bar is hidden (and the box unmounted) again
      await sleep(300);
      return true;
    });
  }

  function matchTeamsRailNode(nodes, item) {
    const needle = String(item?.title || item?.roomId || '').trim().toLowerCase();
    if (!needle) return null;
    const exactHit = nodes.find((el) => firstLineOf(el).toLowerCase() === needle);
    // exact mode (used before a real send): never fall back to a substring/preview match
    if (item?.exact) return exactHit || null;
    return exactHit || nodes.find((el) => (el.innerText || '').toLowerCase().includes(needle)) || null;
  }

  async function openItemInPage(item) {
    if (APP_TYPE === 'teams') {
      const container =
        document.querySelector('[data-testid="simple-collab-rail"]') ||
        document.querySelector('[data-tid="simple-collab-dnd-rail"]') ||
        document.querySelector('[data-tid="app-layout-area--mid-nav"]') ||
        document;

      const getNodes = () =>
        Array.from(container.querySelectorAll('[role="treeitem"], [data-tid="chat-list-item"]'));

      // Stage 1: currently visible rail
      let match = matchTeamsRailNode(getNodes(), item);
      if (match) {
        match.scrollIntoView({ block: 'center' });
        match.click();
        return { ok: true, via: 'visible', matchedTitle: firstLineOf(match) };
      }

      // Stage 2: scroll virtualized rail
      const scroller = findScrollableContainer(container);
      if (scroller) {
        const origTop = scroller.scrollTop;
        const step = Math.max(220, Math.floor(scroller.clientHeight * 0.85));
        for (let i = 0; i < 6; i++) {
          const nextTop = Math.min(scroller.scrollTop + step, scroller.scrollHeight);
          if (nextTop === scroller.scrollTop) break;
          scroller.scrollTop = nextTop;
          await sleep(250);
          match = matchTeamsRailNode(getNodes(), item);
          if (match) {
            match.scrollIntoView({ block: 'center' });
            match.click();
            return { ok: true, via: 'scroll', matchedTitle: firstLineOf(match) };
          }
        }
        scroller.scrollTop = origTop;
      }

      // Stage 3: Teams search box autosuggest fallback
      const query = String(item?.title || '').trim();
      if (query.length >= 2) {
        const searchOpened = await withTopBarVisible(async () => {
          const searchBox =
            document.querySelector('input[data-tid="AUTOSUGGEST_INPUT"]') ||
            document.querySelector('[data-tid="app-layout-area--title-bar"] input') ||
            document.querySelector('input[type="search"], input[aria-label*="Search" i], input[aria-label*="ค้นหา"]');
          if (!searchBox) return null;

          searchBox.focus();
          searchBox.click();
          await sleep(80);
          setNativeInputValue(searchBox, query);

          const lowerQ = query.toLowerCase();
          for (let i = 0; i < 8; i++) {
            await sleep(300);
            const opts = Array.from(
              document.querySelectorAll(
                '[data-tid*="autosuggest"] [role="option"], [role="listbox"] [role="option"], [data-tid*="search-result"]'
              )
            );
            const hit = item?.exact
              ? opts.find((o) => firstLineOf(o).toLowerCase() === lowerQ)
              : opts.find((o) => (o.innerText || '').toLowerCase().includes(lowerQ)) ||
              opts.find((o) => lowerQ.split(/\s+/).filter((w) => w.length >= 2).every((w) => (o.innerText || '').toLowerCase().includes(w)));
            if (hit) {
              hit.click();
              await sleep(250);
              return { ok: true, via: 'search', matchedTitle: firstLineOf(hit) || query };
            }
          }
          return null;
        });
        if (searchOpened) return searchOpened;
      }

      return { ok: false, error: `Chat "${item.title}" not found in Teams rail or search` };
    }

    // Outlook Mail — Stage 0: ensure Mail view is active (not Calendar)
    await ensureOutlookMailView();

    // Stage 1: match in currently visible #MailList
    let match = matchOutlookRow(getOutlookMailRows(), item);
    if (match) {
      match.scrollIntoView({ block: 'center' });
      match.click();
      return { ok: true, via: 'visible', convId: match.getAttribute('data-convid') || '' };
    }

    // Stage 2: scroll virtualized #MailList down to catch recent emails pushed below fold
    const listRoot =
      document.querySelector('#MailList') ||
      document.querySelector('[data-app-section="MessageList"]');
    const scroller = findScrollableContainer(listRoot);
    if (scroller) {
      const origTop = scroller.scrollTop;
      const step = Math.max(260, Math.floor(scroller.clientHeight * 0.85));
      for (let i = 0; i < 5; i++) {
        const nextTop = Math.min(scroller.scrollTop + step, scroller.scrollHeight);
        if (nextTop === scroller.scrollTop) break;
        scroller.scrollTop = nextTop;
        await sleep(260);
        match = matchOutlookRow(getOutlookMailRows(), item);
        if (match) {
          match.scrollIntoView({ block: 'center' });
          match.click();
          return { ok: true, via: 'scroll', convId: match.getAttribute('data-convid') || '' };
        }
      }
      scroller.scrollTop = origTop;
    }

    // Stage 3: Auto-Search fallback in Outlook Search Box
    // Outlook search treats some punctuation (":" "/" brackets) as query syntax; search plain
    // words only and let matchOutlookRow pick the exact row from the results.
    const plainWords = (str) =>
      String(str || '')
        .replace(/[^\p{L}\p{N}\p{M}]+/gu, ' ')
        .trim()
        .split(' ')
        .slice(0, 8)
        .join(' ');
    // Outlook search ANDs every word, so a title with extra words (e.g. a date suffix) can
    // return nothing; retry with the first few words before giving up.
    const titleWords = plainWords(normalizeSearchText(item?.title));
    const queries = [
      titleWords.slice(0, 72),
      titleWords.split(' ').slice(0, 3).join(' '),
      plainWords(item?.sender).slice(0, 50),
    ].filter((q, i, all) => q && all.indexOf(q) === i);

    for (const searchQuery of queries) {
      const searched = await runOutlookSearchQuery(searchQuery);
      if (!searched) break;
      for (let i = 0; i < 11; i++) {
        await sleep(300);
        const rows = getOutlookMailRows();
        match = matchOutlookRow(rows, item, { allowFuzzy: i >= 4 });
        if (match) {
          // search covers all folders; Outlook prints the folder name for rows outside Inbox
          const folderLine = textLines(match.innerText).slice(-1)[0] || '';
          const inDeleted = /^(deleted items|รายการที่ถูกลบ)$/i.test(folderLine);
          match.scrollIntoView({ block: 'center' });
          match.click();
          return {
            ok: true,
            via: 'search',
            convId: match.getAttribute('data-convid') || '',
            note: inDeleted ? 'Opened from Deleted Items' : 'Opened via Outlook search',
          };
        }
      }
    }

    return {
      ok: false,
      error: `Email "${item.title}" not found in any Outlook folder`,
    };
  }

  async function insertDraftInPage(item, text) {
    const opened = await openItemInPage(item);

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
        matchedTitle: opened.matchedTitle || '',
        note: 'Draft inserted into Teams compose box (not sent). Review and press Enter to send.',
      };
    }

    if (!opened.ok) return opened;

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
        const opened = await openItemInPage({ title: chatName });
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

        // A real send requires an exact chat-title match so a preview substring can't pick the wrong room.
        const inserted = await insertDraftInPage({ title: chatName, exact: confirmSend }, message);
        if (!inserted.ok) throw new Error(inserted.error);
        const matchedTitle = inserted.matchedTitle || '';
        if (confirmSend && matchedTitle.toLowerCase() !== chatName.toLowerCase()) {
          throw new Error(`Refusing to send: opened chat "${matchedTitle}" does not exactly match "${chatName}"`);
        }

        if (!confirmSend) {
          return {
            status: 'draft_ready',
            sent: false,
            chatName,
            matchedTitle,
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
          matchedTitle,
          message,
        };
      }

      throw new Error(`Unsupported Teams RPC method: ${method}`);
    }

    // Outlook tab helpers for folders, grouping, management, and reply/forward
    const FOLDER_ALIASES = {
      inbox: ['inbox', 'กล่องขาเข้า'],
      drafts: ['drafts', 'แบบร่าง'],
      sent: ['sent items', 'sent', 'รายการที่ส่ง'],
      archive: ['archive', 'เก็บถาวร'],
      deleted: ['deleted items', 'trash', 'รายการที่ลบ'],
      junk: ['junk email', 'spam', 'อีเมลขยะ'],
    };

    function getOutlookFolderTreeItems() {
      const nav =
        document.querySelector('[data-app-section="NavigationPane"]') ||
        document.querySelector('[role="navigation"]') ||
        document;
      const nodes = Array.from(nav.querySelectorAll('[role="treeitem"]'));
      const seen = new Set();
      const out = [];
      for (const el of nodes) {
        const raw = (el.innerText || el.getAttribute('title') || '').trim();
        const aria = (el.getAttribute('aria-label') || '').trim();
        const lines = textLines(raw);
        let name = lines[0] || aria.split(',')[0] || '';
        // Strip trailing unread count if glued onto name
        name = name.replace(/\s+\d+$/, '').trim();
        if (!name || name.length > 80) continue;
        const lower = name.toLowerCase();
        if (lower === 'favorites' || lower === 'folders' || lower === 'รายการโปรด' || lower === 'โฟลเดอร์') continue;
        if (seen.has(lower)) continue;
        seen.add(lower);
        const unreadMatch =
          /\b(\d+)\s*(?:unread|ยังไม่ได้อ่าน)/i.exec(aria) ||
          (lines[1] && /^\d+$/.test(lines[1]) ? [null, lines[1]] : null);
        out.push({
          el,
          name,
          unreadCount: unreadMatch ? Number(unreadMatch[1]) : 0,
          level: Number(el.getAttribute('aria-level') || 1),
          selected: el.getAttribute('aria-selected') === 'true',
        });
      }
      return out;
    }

    async function switchOutlookFolder(folderName) {
      if (!folderName) return false;
      const target = String(folderName).trim().toLowerCase();
      const aliases = FOLDER_ALIASES[target] || [target];
      const folders = getOutlookFolderTreeItems();
      const match =
        folders.find((f) => aliases.includes(f.name.toLowerCase())) ||
        folders.find((f) => aliases.some((a) => f.name.toLowerCase().includes(a)));
      if (!match) return false;
      if (!match.selected) {
        match.el.scrollIntoView({ block: 'center' });
        match.el.click();
        await sleep(1100);
      }
      return true;
    }

    function getMailListRows() {
      return Array.from(
        document.querySelectorAll(
          '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
        )
      );
    }

    async function openContextMenuOnRow(row) {
      row.scrollIntoView({ block: 'center' });
      const rect = row.getBoundingClientRect();
      const cx = Math.round(rect.left + Math.min(rect.width * 0.4, 160));
      const cy = Math.round(rect.top + rect.height / 2);
      row.dispatchEvent(
        new MouseEvent('contextmenu', {
          bubbles: true,
          cancelable: true,
          view: window,
          button: 2,
          buttons: 2,
          clientX: cx,
          clientY: cy,
        })
      );
      await sleep(320);
      return Array.from(
        document.querySelectorAll('[role="menu"] [role="menuitem"], [role="menu"] [role="menuitemcheckbox"], [role="menu"] button')
      );
    }

    function closeAnyMenu() {
      document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true }));
    }

    function findMenuItemByPatterns(items, patterns) {
      for (const pat of patterns) {
        const re = pat instanceof RegExp ? pat : new RegExp(pat, 'i');
        const found = items.find((el) => {
          const txt = `${el.innerText || ''} ${el.getAttribute('aria-label') || ''} ${el.getAttribute('title') || ''}`.trim();
          return re.test(txt);
        });
        if (found) return found;
      }
      return null;
    }

    async function applyActionToRow(row, action, { targetFolder = '', category = '' } = {}) {
      const aria = (row.getAttribute('aria-label') || '').toLowerCase();
      const isUnread = aria.startsWith('unread') || aria.includes('ยังไม่ได้อ่าน');
      const isFlagged = aria.includes('flagged') || aria.includes('ตั้งค่าสถานะแล้ว');
      const isPinned = aria.includes('pinned') || aria.includes('ปักหมุดแล้ว');

      if (action === 'mark_read' && !isUnread) return { status: 'skipped', reason: 'already_read' };
      if (action === 'mark_unread' && isUnread) return { status: 'skipped', reason: 'already_unread' };
      if (action === 'flag' && isFlagged) return { status: 'skipped', reason: 'already_flagged' };
      if (action === 'unflag' && !isFlagged) return { status: 'skipped', reason: 'not_flagged' };
      if (action === 'pin' && isPinned) return { status: 'skipped', reason: 'already_pinned' };
      if (action === 'unpin' && !isPinned) return { status: 'skipped', reason: 'not_pinned' };

      // 1) Try inline hover button inside row first for simple actions
      const inlineSelectorMap = {
        mark_read: 'button[aria-label*="Mark as read" i], button[title*="Mark as read" i], button[aria-label*="ทำเครื่องหมายว่าอ่านแล้ว"]',
        mark_unread: 'button[aria-label*="Mark as unread" i], button[title*="Mark as unread" i], button[aria-label*="ทำเครื่องหมายว่ายังไม่ได้อ่าน"]',
        delete: 'button[aria-label="Delete" i], button[title="Delete" i], button[aria-label="ลบ"]',
        archive: 'button[aria-label="Archive" i], button[title="Archive" i], button[aria-label="เก็บถาวร"]',
        flag: 'button[aria-label*="Flag this message" i], button[title*="Flag" i], button[aria-label*="ตั้งค่าสถานะ"]',
        unflag: 'button[aria-label*="Unflag" i], button[aria-label*="Clear flag" i], button[aria-label*="เอาค่าสถานะออก"]',
        pin: 'button[aria-label*="Pin" i], button[title*="Pin" i], button[aria-label*="ปักหมุด"]',
        unpin: 'button[aria-label*="Unpin" i], button[title*="Unpin" i], button[aria-label*="เลิกปักหมุด"]',
      };
      if (inlineSelectorMap[action]) {
        row.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
        await sleep(100);
        const btn = row.querySelector(inlineSelectorMap[action]);
        if (btn) {
          btn.click();
          await sleep(320);
          return { status: 'done', via: 'row_button' };
        }
      }

      // 2) Context menu fallback (works reliably even when Outlook Ribbon is hidden by M365 Lite!)
      const menuItems = await openContextMenuOnRow(row);
      if (menuItems.length === 0) {
        throw new Error(`Could not open Outlook context menu for action "${action}"`);
      }

      if (action === 'move') {
        if (!targetFolder) {
          closeAnyMenu();
          throw new Error('targetFolder is required for action="move"');
        }
        const moveTrigger = findMenuItemByPatterns(menuItems, [/^move\b/i, /move to/i, /ย้าย/]);
        if (!moveTrigger) {
          closeAnyMenu();
          throw new Error('"Move" menu item not found in Outlook context menu');
        }
        moveTrigger.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
        moveTrigger.click();
        await sleep(420);
        const subItems = Array.from(
          document.querySelectorAll('[role="menu"] [role="menuitem"], [role="listbox"] [role="option"], [role="dialog"] [role="treeitem"]')
        );
        const tf = targetFolder.toLowerCase();
        const folderOpt =
          subItems.find((el) => (el.innerText || '').trim().toLowerCase() === tf);
        if (!folderOpt) {
          closeAnyMenu();
          throw new Error(`Target folder "${targetFolder}" not found in Move menu. Call mail_list_folders first.`);
        }
        folderOpt.click();
        await sleep(450);
        return { status: 'done', via: 'context_menu', targetFolder };
      }

      if (action === 'categorize') {
        if (!category) {
          closeAnyMenu();
          throw new Error('category is required for action="categorize"');
        }
        const catTrigger = findMenuItemByPatterns(menuItems, [/categorize/i, /จัดประเภท/]);
        if (!catTrigger) {
          closeAnyMenu();
          throw new Error('"Categorize" menu item not found in Outlook context menu');
        }
        catTrigger.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
        catTrigger.click();
        await sleep(420);
        const catItems = Array.from(
          document.querySelectorAll('[role="menu"] [role="menuitemcheckbox"], [role="menu"] [role="menuitem"]')
        );
        const cf = category.toLowerCase();
        const catOpt =
          catItems.find((el) => (el.innerText || '').trim().toLowerCase() === cf);
        if (!catOpt) {
          closeAnyMenu();
          throw new Error(`Category "${category}" not found in Categorize menu.`);
        }
        catOpt.click();
        await sleep(350);
        return { status: 'done', via: 'context_menu', category };
      }

      const menuPatternMap = {
        mark_read: [/mark as read/i, /ทำเครื่องหมายว่าอ่านแล้ว/],
        mark_unread: [/mark as unread/i, /ทำเครื่องหมายว่ายังไม่ได้อ่าน/],
        archive: [/^archive$/i, /\barchive\b/i, /เก็บถาวร/],
        delete: [/^delete$/i, /\bdelete\b/i, /^ลบ$/],
        flag: [/^flag$/i, /\bflag\b/i, /ตั้งค่าสถานะ/],
        unflag: [/clear flag/i, /unflag/i, /เอาค่าสถานะออก/, /ล้างค่าสถานะ/],
        pin: [/^pin$/i, /ปักหมุด/],
        unpin: [/unpin/i, /เลิกปักหมุด/],
      };
      const targetItem = findMenuItemByPatterns(menuItems, menuPatternMap[action] || []);
      if (!targetItem) {
        closeAnyMenu();
        throw new Error(`Action "${action}" not found in Outlook context menu`);
      }
      targetItem.click();
      await sleep(380);
      return { status: 'done', via: 'context_menu' };
    }

    // Outlook tab RPCs
    if (method === 'mail_list_folders') {
      const folders = getOutlookFolderTreeItems().map(({ name, unreadCount, level, selected }) => ({
        name,
        unreadCount,
        level,
        selected,
      }));
      return { url: location.href, count: folders.length, folders };
    }

    if (method === 'mail_create_folder') {
      const name = String(params.name || '').trim();
      if (!name) throw new Error('Folder name is required');
      const existing = getOutlookFolderTreeItems().find(
        (f) => f.name.toLowerCase() === name.toLowerCase()
      );
      if (existing) {
        return { status: 'already_exists', name: existing.name };
      }
      const createBtn =
        document.querySelector('button[aria-label*="Create new folder" i]') ||
        document.querySelector('button[title*="Create new folder" i]') ||
        document.querySelector('button[aria-label*="New folder" i]') ||
        document.querySelector('button[aria-label*="สร้างโฟลเดอร์ใหม่"]') ||
        Array.from(document.querySelectorAll('[role="navigation"] button, [role="tree"] button')).find((b) =>
          /create new folder|new folder|สร้างโฟลเดอร์ใหม่/i.test(b.innerText || b.getAttribute('aria-label') || '')
        );
      if (!createBtn) {
        throw new Error('"Create new folder" button not visible in Outlook folder pane. Make sure the left folder sidebar is visible.');
      }
      createBtn.scrollIntoView({ block: 'center' });
      createBtn.click();
      await sleep(400);
      const input =
        document.querySelector('[role="navigation"] input[type="text"], [role="tree"] input, input[aria-label*="folder" i], input[placeholder*="folder" i]') ||
        document.activeElement;
      if (!input || input.tagName !== 'INPUT') {
        throw new Error('Folder name input did not appear');
      }
      input.focus();
      const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
      if (setter) setter.call(input, name);
      else input.value = name;
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
      await sleep(700);
      return { status: 'created', name };
    }

    if (method === 'mail_list_emails') {
      const folder = String(params.folder || 'inbox');
      const limit = Number(params.limit || 20);
      const unreadOnly = Boolean(params.unreadOnly);
      if (folder && folder.toLowerCase() !== 'inbox') {
        if (!(await switchOutlookFolder(folder))) {
          throw new Error(`Folder "${folder}" not found. Call mail_list_folders first.`);
        }
      }
      let emails = scanOutlookMailList(Math.max(limit * 2, 50)).map((e) => ({
        convId: e.convId,
        sender: e.sender,
        senderDomain: e.senderDomain || undefined,
        subject: e.title,
        preview: e.preview,
        unread: e.unread,
        flagged: e.flagged || undefined,
        pinned: e.pinned || undefined,
        hasAttachment: e.hasAttachment || undefined,
        categories: e.categories?.length ? e.categories : undefined,
        summary: e.ariaLabel,
      }));
      if (unreadOnly) {
        emails = emails.filter((e) => e.unread);
      }
      return {
        folder,
        url: location.href,
        count: Math.min(emails.length, limit),
        emails: emails.slice(0, limit),
      };
    }

    if (method === 'mail_group_emails') {
      const folder = String(params.folder || 'inbox');
      const groupBy = String(params.groupBy || 'sender');
      const limit = Math.max(1, Math.min(Number(params.limit || 40), 80));
      if (folder && folder.toLowerCase() !== 'inbox') {
        if (!(await switchOutlookFolder(folder))) {
          throw new Error(`Folder "${folder}" not found. Call mail_list_folders first.`);
        }
      }
      let emails = scanOutlookMailList(limit);
      if (params.unreadOnly) emails = emails.filter((e) => e.unread);
      if (params.flaggedOnly) emails = emails.filter((e) => e.flagged);
      if (params.hasAttachment) emails = emails.filter((e) => e.hasAttachment);
      if (params.senderFilter) {
        const sf = String(params.senderFilter).toLowerCase();
        emails = emails.filter(
          (e) =>
            (e.sender || '').toLowerCase().includes(sf) ||
            (e.senderDomain || '').toLowerCase().includes(sf) ||
            (e.ariaLabel || '').toLowerCase().includes(sf)
        );
      }
      if (params.subjectFilter) {
        const subf = String(params.subjectFilter).toLowerCase();
        emails = emails.filter(
          (e) =>
            (e.title || '').toLowerCase().includes(subf) ||
            (e.preview || '').toLowerCase().includes(subf)
        );
      }

      const groupsMap = new Map();
      for (const e of emails) {
        let key = e.sender || '(Unknown sender)';
        if (groupBy === 'domain') {
          key = e.senderDomain || (e.sender ? `name:${e.sender}` : '(Unknown)');
        } else if (groupBy === 'subject') {
          key = String(e.title || '(No subject)')
            .replace(/^(?:(?:re|fw|fwd|ตอบกลับ|ส่งต่อ)\s*[:：]\s*)+/i, '')
            .trim()
            .slice(0, 80) || '(No subject)';
        } else if (groupBy === 'category') {
          key = e.categories && e.categories.length > 0 ? e.categories[0] : 'Uncategorized';
        } else if (groupBy === 'read_status') {
          key = e.unread ? 'Unread' : 'Read';
        }
        if (!groupsMap.has(key)) {
          groupsMap.set(key, {
            key,
            count: 0,
            unreadCount: 0,
            convIds: [],
            sampleSubjects: [],
          });
        }
        const g = groupsMap.get(key);
        g.count++;
        if (e.unread) g.unreadCount++;
        if (e.convId) g.convIds.push(e.convId);
        if (g.sampleSubjects.length < 4 && e.title) {
          g.sampleSubjects.push(e.title.slice(0, 90));
        }
      }

      const groups = Array.from(groupsMap.values()).sort((a, b) => b.count - a.count);
      return {
        folder,
        groupBy,
        totalMatched: emails.length,
        unreadCount: emails.filter((e) => e.unread).length,
        flaggedCount: emails.filter((e) => e.flagged).length,
        groupCount: groups.length,
        groups,
      };
    }

    if (method === 'mail_manage_emails') {
      const action = String(params.action || '').trim();
      const convIds = Array.isArray(params.convIds) ? params.convIds.filter(Boolean) : [];
      const query = String(params.query || '').trim().toLowerCase();
      const limit = Math.max(1, Math.min(Number(params.limit || 10), 30));
      const dryRun = Boolean(params.dryRun);
      const targetFolder = String(params.targetFolder || '').trim();
      const category = String(params.category || '').trim();

      if (!action) throw new Error('action is required');
      if (convIds.length === 0 && !query) {
        throw new Error('Provide convIds (from mail_list_emails / mail_group_emails) or query to match emails');
      }

      const findMatchingRows = () => {
        const rows = getMailListRows();
        const matched = [];
        for (const row of rows) {
          const cid = row.getAttribute('data-convid') || '';
          const txt = `${row.innerText || ''} ${row.getAttribute('aria-label') || ''}`.toLowerCase();
          // convIds, when given, are the exact target set; query only applies without them.
          const hit = convIds.length > 0 ? Boolean(cid) && convIds.includes(cid) : txt.includes(query);
          if (hit) {
            matched.push(row);
            if (matched.length >= limit) break;
          }
        }
        return matched;
      };

      const initialRows = findMatchingRows();
      if (dryRun) {
        return {
          status: 'dry_run',
          action,
          targetFolder: targetFolder || undefined,
          category: category || undefined,
          matchedCount: initialRows.length,
          matched: initialRows.map((r) => ({
            convId: r.getAttribute('data-convid') || '',
            summary: (r.getAttribute('aria-label') || r.innerText || '').replace(/\s+/g, ' ').slice(0, 140),
          })),
        };
      }

      const results = [];
      const processedKeys = new Set();
      // Re-query each step because delete/archive/move mutates the DOM list
      for (let i = 0; i < limit; i++) {
        const currentMatches = findMatchingRows().filter((r) => {
          const k = r.getAttribute('data-convid') || (r.getAttribute('aria-label') || '').slice(0, 80);
          return !processedKeys.has(k);
        });
        const row = currentMatches[0];
        if (!row) break;
        const key = row.getAttribute('data-convid') || (row.getAttribute('aria-label') || '').slice(0, 80);
        processedKeys.add(key);
        const summary = (row.getAttribute('aria-label') || row.innerText || '').replace(/\s+/g, ' ').slice(0, 120);
        try {
          const r = await applyActionToRow(row, action, { targetFolder, category });
          results.push({ convId: row.getAttribute('data-convid') || '', summary, ...r });
        } catch (err) {
          results.push({
            convId: row.getAttribute('data-convid') || '',
            summary,
            status: 'error',
            error: err instanceof Error ? err.message : String(err),
          });
        }
      }

      return {
        action,
        targetFolder: targetFolder || undefined,
        category: category || undefined,
        totalProcessed: results.length,
        succeeded: results.filter((r) => r.status === 'done').length,
        skipped: results.filter((r) => r.status === 'skipped').length,
        failed: results.filter((r) => r.status === 'error').length,
        results,
      };
    }

    if (method === 'mail_reply_or_forward') {
      const { convId = '', query = '', index = 0, mode = 'reply', to = '', body = '', confirmSend = false } = params;
      if (!body.trim()) throw new Error('body is required');
      if (mode === 'forward' && !to.trim()) throw new Error('to (recipient email) is required for mode="forward"');

      const rows = getMailListRows();
      if (rows.length === 0) throw new Error('Outlook mail list is not visible in this tab');
      // A given convId is authoritative: never swap in a query match from another thread.
      let match = convId ? rows.find((r) => r.getAttribute('data-convid') === convId) : null;
      if (!match && !convId && query) {
        const q = String(query).toLowerCase();
        match = rows.find((r) => `${r.innerText || ''} ${r.getAttribute('aria-label') || ''}`.toLowerCase().includes(q));
      }
      // index is only used when no convId/query was given; a failed targeted lookup must not hit row 0.
      if (!match && (convId || query)) throw new Error('Matching email not found (convId/query)');
      if (!match) match = rows[Number(index) || 0];
      if (!match) throw new Error('Matching email not found');

      match.scrollIntoView({ block: 'center' });
      match.click();
      await sleep(1200);

      const pane =
        document.querySelector('#ReadingPaneContainerId') ||
        document.querySelector('[data-app-section="MailReadCompose"]') ||
        document;

      const btnSelectors = {
        reply: 'button[aria-label="Reply" i], button[title="Reply" i], button[aria-label="ตอบกลับ"], button[title="ตอบกลับ"]',
        reply_all: 'button[aria-label="Reply all" i], button[title="Reply all" i], button[aria-label="ตอบกลับทั้งหมด"], button[title="ตอบกลับทั้งหมด"]',
        forward: 'button[aria-label="Forward" i], button[title="Forward" i], button[aria-label="ส่งต่อ"], button[title="ส่งต่อ"]',
      };
      const actionBtn = pane.querySelector(btnSelectors[mode] || btnSelectors.reply);
      if (!actionBtn) throw new Error(`Could not find "${mode}" button in Outlook Reading Pane`);
      actionBtn.click();
      await sleep(900);

      if (mode === 'forward' && to.trim()) {
        const toInput =
          pane.querySelector('input[aria-label="To" i], div[aria-label="To" i][contenteditable="true"], input[aria-label="ถึง"]');
        if (toInput) {
          toInput.focus();
          if (toInput.tagName === 'INPUT') {
            toInput.value = to.trim();
            toInput.dispatchEvent(new Event('input', { bubbles: true }));
          } else {
            document.execCommand('insertText', false, to.trim());
          }
          toInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
          await sleep(400);
        }
      }

      const editor =
        pane.querySelector('[role="textbox"][contenteditable="true"][aria-label*="Message body" i]') ||
        pane.querySelector('[role="textbox"][contenteditable="true"]') ||
        document.querySelector('[data-app-section="MailReadCompose"] [role="textbox"][contenteditable="true"]');
      if (!editor) throw new Error('Outlook compose editor did not open');

      editor.focus();
      document.execCommand('insertText', false, body);
      await sleep(500);

      if (!confirmSend) {
        return {
          status: 'draft_ready',
          sent: false,
          mode,
          convId: match.getAttribute('data-convid') || '',
          to: to || undefined,
          note: `Inserted ${mode} draft into Outlook compose box (not sent). Pass confirmSend=true to send.`,
        };
      }

      const sendBtn =
        pane.querySelector('button[aria-label="Send" i], button[title^="Send" i], button[aria-label="ส่ง"], button[data-testid="ComposeSendButton"]') ||
        document.querySelector('button[aria-label="Send" i], button[aria-label="ส่ง"]');
      if (!sendBtn) throw new Error('Outlook Send button not found');
      sendBtn.click();
      await sleep(800);
      return {
        status: 'sent',
        sent: true,
        mode,
        convId: match.getAttribute('data-convid') || '',
        to: to || undefined,
      };
    }

    if (method === 'mail_search_emails') {
      const query = String(params.query || '').trim();
      const limit = Number(params.limit || 15);
      if (!query) throw new Error('query is required');

      await ensureOutlookMailView();
      const ran = await runOutlookSearchQuery(query);
      if (ran) await sleep(2200);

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
      await ensureOutlookMailView();

      let openedConvId = convId || '';
      let summaryLabel = '';

      if (convId || query) {
        const opened = await openItemInPage({
          convId: convId || '',
          title: query || '',
        });
        if (!opened.ok) {
          throw new Error(opened.error || 'Matching email not found in Outlook');
        } else {
          openedConvId = opened.convId || openedConvId;
        }
      } else {
        const rows = getOutlookMailRows();
        const match = rows[Math.max(0, Math.min(Number(index) || 0, rows.length - 1))];
        if (!match) throw new Error('Outlook mail list is not visible in this tab');
        match.scrollIntoView({ block: 'center' });
        match.click();
        openedConvId = match.getAttribute('data-convid') || '';
        summaryLabel = (match.getAttribute('aria-label') || '').slice(0, 260);
      }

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
        convId: openedConvId,
        summary: summaryLabel,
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
      openItemInPage(msg.item)
        .then((res) => sendResponse(res))
        .catch((err) => sendResponse({ ok: false, error: err instanceof Error ? err.message : String(err) }));
      return true;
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
