import { TEAMS_URL, ensureAppReady } from './browser.mjs';

const TEAMS_READY_SELECTOR =
  '[data-testid="simple-collab-rail"], [data-tid="simple-collab-dnd-rail"], [data-tid="app-layout-area--mid-nav"], [data-tid="app-layout-area--main"]';

async function ensureChatView(page) {
  await ensureAppReady(page, TEAMS_URL, TEAMS_READY_SELECTOR, 'Microsoft Teams');

  // If currently not on Chat (e.g. landed on Activity/Calendar), click Chat button in app bar
  const hasChatRail = await page
    .locator('[data-testid="simple-collab-rail"], [data-tid="simple-collab-dnd-rail"], [data-tid="chat-list-item"]')
    .first()
    .isVisible()
    .catch(() => false);

  if (!hasChatRail) {
    const chatBtn = page
      .locator(
        '[data-tid="app-layout-area--nav"] button[aria-label*="Chat" i], [data-tid="app-layout-area--nav"] button[aria-label*="แชท"], [data-tid="app-bar"] button[aria-label*="Chat" i]'
      )
      .first();
    if (await chatBtn.isVisible().catch(() => false)) {
      await chatBtn.click();
      await page.waitForTimeout(1200);
    }
  }
}

export async function listTeamsChats(session, { limit = 20, query = '' } = {}) {
  return session.withPage('teams', async (page) => {
    await ensureChatView(page);
    await page.waitForTimeout(1000);

    const items = await page.evaluate(
      ({ maxItems, filterQuery }) => {
        const container =
          document.querySelector('[data-testid="simple-collab-rail"]') ||
          document.querySelector('[data-tid="simple-collab-dnd-rail"]') ||
          document.querySelector('[data-tid="app-layout-area--mid-nav"]') ||
          document;

        const nodes = Array.from(
          container.querySelectorAll('[role="treeitem"], [data-tid="chat-list-item"]')
        );

        const q = (filterQuery || '').trim().toLowerCase();
        const seen = new Set();
        const out = [];

        for (const el of nodes) {
          const rawText = (el.innerText || '').trim();
          const aria = (el.getAttribute('aria-label') || '').trim();
          if (!rawText && !aria) continue;

          const lines = rawText
            .replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '')
            .split(/\n+/)
            .map((l) => l.trim())
            .filter(Boolean);

          const name = lines[0] || aria.split(',')[0] || '';
          if (!name || seen.has(name)) continue;

          // Skip structural section headers like "Pinned", "Chats", "Teams and channels"
          if (
            ['pinned', 'chats', 'recent', 'teams and channels', 'copilot', 'discover', 'ปักหมุด', 'แชท'].includes(
              name.toLowerCase()
            )
          ) {
            continue;
          }

          if (q && !rawText.toLowerCase().includes(q) && !aria.toLowerCase().includes(q)) {
            continue;
          }

          seen.add(name);
          const unread =
            aria.toLowerCase().includes('unread') ||
            aria.includes('ยังไม่ได้อ่าน') ||
            Boolean(el.querySelector('[data-tid*="unread"], [aria-label*="unread" i]'));

          out.push({
            index: out.length,
            name,
            preview: lines.slice(1).join(' · ').slice(0, 180),
            unread,
            ariaLabel: aria.slice(0, 220),
          });

          if (out.length >= maxItems) break;
        }
        return out;
      },
      { maxItems: limit, filterQuery: query }
    );

    return { count: items.length, chats: items };
  });
}

// exact=true (used before a real send) only accepts an exact first-line title match.
async function openChatByName(page, chatName, { exact = false } = {}) {
  await ensureChatView(page);
  const target = (chatName || '').trim().toLowerCase();
  if (!target) throw new Error('chatName is required');

  // 1. Try matching directly in left rail
  const clickedIndex = await page.evaluate(({ needle, exact }) => {
    const container =
      document.querySelector('[data-testid="simple-collab-rail"]') ||
      document.querySelector('[data-tid="simple-collab-dnd-rail"]') ||
      document.querySelector('[data-tid="app-layout-area--mid-nav"]') ||
      document;

    const nodes = Array.from(
      container.querySelectorAll('[role="treeitem"], [data-tid="chat-list-item"]')
    );

    // Prefer exact/starts-with match on first line, then substring match
    let best = null;
    for (const el of nodes) {
      const text = (el.innerText || '').trim();
      const firstLine = (text.replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '').split(/\n+/)[0] || '').trim().toLowerCase();
      const aria = (el.getAttribute('aria-label') || '').toLowerCase();
      if (firstLine === needle) {
        best = el;
        break;
      }
      if (!exact && !best && (firstLine.includes(needle) || aria.includes(needle))) {
        best = el;
      }
    }

    if (best) {
      best.scrollIntoView({ block: 'center' });
      best.click();
      return ((best.innerText || '').replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '').split(/\n+/)[0] || needle).trim();
    }
    return null;
  }, { needle: target, exact });

  if (!clickedIndex) {
    throw new Error(
      `Chat matching "${chatName}" not found in visible chat rail. Run list_chats first to see exact names.`
    );
  }

  await page.waitForTimeout(1500);
  return clickedIndex;
}

export async function readTeamsChat(session, { chatName, limit = 20 } = {}) {
  return session.withPage('teams', async (page) => {
    const matchedName = await openChatByName(page, chatName);

    await page
      .waitForSelector('#chat-pane-list, [data-tid="message-pane-body"], [data-tid="message-pane-list-viewport"]', {
        timeout: 15_000,
      })
      .catch(() => {});
    await page.waitForTimeout(800);

    const messages = await page.evaluate((maxItems) => {
      const root =
        document.querySelector('#chat-pane-list') ||
        document.querySelector('[data-tid="message-pane-list-viewport"]') ||
        document.querySelector('[data-tid="app-layout-area--main"]');

      if (!root) return [];

      const items = Array.from(
        root.querySelectorAll(
          '[data-tid="chat-pane-item"], [data-tid="message-pane-body"], [role="group"]'
        )
      );

      const seen = new Set();
      const parsed = [];

      for (const el of items) {
        const bodyEl =
          el.querySelector('[data-tid="message-body-content"]') ||
          el.querySelector('[id^="content-"]') ||
          (el.getAttribute('data-tid') === 'message-pane-body' ? el : null);

        const text = ((bodyEl ? bodyEl.innerText : el.innerText) || '').trim();
        if (!text) continue;

        const senderEl = el.querySelector(
          '[data-tid="message-author-name"], [data-tid="threadBodyDisplayName"]'
        );
        const timeEl = el.querySelector('time, [data-tid="timestamp"]');

        const sender = senderEl ? senderEl.innerText.trim() : '';
        const timestamp = timeEl
          ? timeEl.getAttribute('datetime') || timeEl.getAttribute('title') || timeEl.innerText.trim()
          : '';

        const key = `${sender}|${timestamp}|${text.slice(0, 80)}`;
        if (seen.has(key)) continue;
        seen.add(key);

        parsed.push({
          sender: sender || undefined,
          timestamp: timestamp || undefined,
          text: text.slice(0, 2000),
        });
      }

      return parsed.slice(-maxItems);
    }, limit);

    return {
      chat: matchedName,
      count: messages.length,
      messages,
    };
  });
}

export async function draftOrSendTeamsMessage(
  session,
  { chatName, message, confirmSend = false } = {}
) {
  if (!message || !message.trim()) {
    throw new Error('message is required');
  }

  return session.withPage('teams', async (page) => {
    const matchedName = await openChatByName(page, chatName, { exact: confirmSend });
    if (confirmSend && String(matchedName).toLowerCase() !== String(chatName).trim().toLowerCase()) {
      throw new Error(`Refusing to send: opened chat "${matchedName}" does not exactly match "${chatName}"`);
    }

    const editor = page
      .locator(
        '[data-tid="ckeditor"] [contenteditable="true"], [data-tid="compose-box"] [contenteditable="true"], [data-tid="app-layout-area--main"] [role="textbox"][contenteditable="true"]'
      )
      .first();

    await editor.waitFor({ state: 'visible', timeout: 15_000 });
    await editor.click();
    await page.keyboard.insertText(message);
    await page.waitForTimeout(400);

    if (!confirmSend) {
      return {
        status: 'draft_ready',
        sent: false,
        chat: matchedName,
        preview: message,
        note: 'Message typed into compose box as a draft (not sent). Pass confirmSend=true to send.',
      };
    }

    const sendBtn = page
      .locator(
        '[data-tid="send-message-button"], button[name="send"], button[aria-label="Send" i], button[aria-label="ส่ง"]'
      )
      .first();

    if (await sendBtn.isVisible().catch(() => false)) {
      await sendBtn.click();
    } else {
      await page.keyboard.press('Enter');
    }

    await page.waitForTimeout(1000);
    return {
      status: 'sent',
      sent: true,
      chat: matchedName,
      message,
    };
  });
}
