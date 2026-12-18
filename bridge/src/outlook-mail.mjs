import { OUTLOOK_MAIL_URL, ensureAppReady } from './browser.mjs';

const MAIL_READY_SELECTOR =
  '#MailList, [data-app-section="MessageList"], [data-app-section="MailReadCompose"]';

function folderUrl(folder) {
  const f = (folder || 'inbox').toLowerCase();
  if (f === 'drafts') return 'https://outlook.cloud.microsoft/mail/drafts';
  if (f === 'sent' || f === 'sentitems') return 'https://outlook.cloud.microsoft/mail/sentitems';
  if (f === 'archive') return 'https://outlook.cloud.microsoft/mail/archive';
  if (f === 'deleted' || f === 'deleteditems' || f === 'trash') {
    return 'https://outlook.cloud.microsoft/mail/deleteditems';
  }
  if (f === 'junk' || f === 'junkemail' || f === 'spam') {
    return 'https://outlook.cloud.microsoft/mail/junkemail';
  }
  return OUTLOOK_MAIL_URL;
}

const KNOWN_SYSTEM_FOLDERS = new Set([
  'inbox',
  'drafts',
  'sent',
  'sentitems',
  'archive',
  'deleted',
  'deleteditems',
  'trash',
  'junk',
  'junkemail',
  'spam',
]);

async function navigateToFolder(page, folder = 'inbox') {
  const f = String(folder || 'inbox').trim();
  const lower = f.toLowerCase();
  if (KNOWN_SYSTEM_FOLDERS.has(lower)) {
    const targetUrl = folderUrl(lower);
    await ensureAppReady(page, targetUrl, MAIL_READY_SELECTOR, 'Outlook Mail');
    if (lower !== 'inbox') {
      await page.goto(targetUrl, { waitUntil: 'domcontentloaded', timeout: 30_000 });
      await page.waitForSelector(MAIL_READY_SELECTOR, { timeout: 20_000 });
    }
    await page.waitForTimeout(1300);
    return;
  }

  await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');
  await page.waitForTimeout(1000);
  const clicked = await page.evaluate((folderName) => {
    const nav =
      document.querySelector('[data-app-section="NavigationPane"]') ||
      document.querySelector('[role="navigation"]') ||
      document;
    const items = Array.from(nav.querySelectorAll('[role="treeitem"]'));
    const tf = folderName.toLowerCase();
    const match =
      items.find((el) => (el.innerText || '').split('\n')[0].trim().replace(/\s+\d+$/, '').toLowerCase() === tf) ||
      items.find((el) => (el.innerText || '').toLowerCase().includes(tf));
    if (!match) return false;
    match.scrollIntoView({ block: 'center' });
    match.click();
    return true;
  }, f);
  if (!clicked) {
    throw new Error(`Folder "${f}" not found in Outlook sidebar.`);
  }
  await page.waitForTimeout(1300);
}

async function scrapeVisibleMailList(page, limit, unreadOnly) {
  return page.evaluate(
    ({ maxItems, onlyUnread }) => {
      const rows = Array.from(
        document.querySelectorAll(
          '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
        )
      );

      const seen = new Set();
      const out = [];

      for (const row of rows) {
        const convId = row.getAttribute('data-convid') || '';
        const aria = (row.getAttribute('aria-label') || '').trim();
        const text = (row.innerText || '').trim();
        const dedupeKey = convId || aria || text.slice(0, 80);
        if (!dedupeKey || seen.has(dedupeKey)) continue;
        seen.add(dedupeKey);

        const lowerAria = aria.toLowerCase();
        const unread =
          lowerAria.startsWith('unread') ||
          lowerAria.includes('ยังไม่ได้อ่าน') ||
          Boolean(row.querySelector('[aria-label*="Unread" i], [aria-label*="ยังไม่ได้อ่าน"]'));

        if (onlyUnread && !unread) continue;

        const flagged =
          lowerAria.includes('flagged') ||
          lowerAria.includes('ตั้งค่าสถานะแล้ว') ||
          Boolean(row.querySelector('[aria-label*="Unflag" i], [aria-label*="Flagged" i]'));
        const pinned =
          lowerAria.includes('pinned') ||
          lowerAria.includes('ปักหมุดแล้ว') ||
          Boolean(row.querySelector('[aria-label*="Unpin" i]'));
        const hasAttachment =
          lowerAria.includes('has attachments') ||
          lowerAria.includes('มีสิ่งที่แนบมา') ||
          Boolean(row.querySelector('[aria-label*="attachment" i]'));
        const categories = Array.from(
          row.querySelectorAll('[data-testid*="category" i], [aria-label*="category" i], [title*="category" i]')
        )
          .map((c) => (c.innerText || c.getAttribute('title') || c.getAttribute('aria-label') || '').trim())
          .filter((c) => c && c.length < 40);

        const lines = text
          .replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '')
          .split(/\n+/)
          .map((l) => l.trim())
          .filter(Boolean);
        while (lines.length >= 3 && /^[A-Za-z0-9\u0E00-\u0E7F]{1,2}$/.test(lines[0])) {
          lines.shift();
        }

        const sender = lines[0] || '';
        const subject = lines[1] || '';
        const emailMatch = /[a-z0-9._%+-]+@([a-z0-9.-]+\.[a-z]{2,})/i.exec(`${sender} ${aria}`);
        const senderDomain = emailMatch ? emailMatch[1].toLowerCase() : '';

        out.push({
          index: out.length,
          convId: convId || undefined,
          unread,
          flagged: flagged || undefined,
          pinned: pinned || undefined,
          hasAttachment: hasAttachment || undefined,
          categories: categories.length ? Array.from(new Set(categories)) : undefined,
          sender,
          senderDomain: senderDomain || undefined,
          subject,
          preview: lines.slice(2).join(' · ').slice(0, 220),
          summary: aria.slice(0, 300),
        });

        if (out.length >= maxItems) break;
      }

      return out;
    },
    { maxItems: limit, onlyUnread: unreadOnly }
  );
}

export async function listOutlookFolders(session) {
  return session.withPage('outlook', async (page) => {
    await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');
    await page.waitForTimeout(1200);
    const folders = await page.evaluate(() => {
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
        const lines = raw.replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '').split(/\n+/).map((l) => l.trim()).filter(Boolean);
        let name = (lines[0] || aria.split(',')[0] || '').replace(/\s+\d+$/, '').trim();
        if (!name || name.length > 80) continue;
        const lower = name.toLowerCase();
        if (['favorites', 'folders', 'รายการโปรด', 'โฟลเดอร์'].includes(lower) || seen.has(lower)) continue;
        seen.add(lower);
        const unreadMatch =
          /\b(\d+)\s*(?:unread|ยังไม่ได้อ่าน)/i.exec(aria) ||
          (lines[1] && /^\d+$/.test(lines[1]) ? [null, lines[1]] : null);
        out.push({
          name,
          unreadCount: unreadMatch ? Number(unreadMatch[1]) : 0,
          level: Number(el.getAttribute('aria-level') || 1),
          selected: el.getAttribute('aria-selected') === 'true',
        });
      }
      return out;
    });
    return { count: folders.length, folders };
  });
}

export async function createOutlookFolder(session, { name } = {}) {
  const folderName = String(name || '').trim();
  if (!folderName) throw new Error('Folder name is required');

  return session.withPage('outlook', async (page) => {
    await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');
    await page.waitForTimeout(1200);

    const existing = await page.evaluate((fn) => {
      const nav = document.querySelector('[data-app-section="NavigationPane"]') || document;
      const nodes = Array.from(nav.querySelectorAll('[role="treeitem"]'));
      return nodes.some(
        (el) => (el.innerText || '').split('\n')[0].trim().replace(/\s+\d+$/, '').toLowerCase() === fn.toLowerCase()
      );
    }, folderName);
    if (existing) {
      return { status: 'already_exists', name: folderName };
    }

    const createBtn = page
      .locator(
        'button[aria-label*="Create new folder" i], button[title*="Create new folder" i], button[aria-label*="New folder" i], button[aria-label*="สร้างโฟลเดอร์ใหม่"]'
      )
      .first();
    await createBtn.waitFor({ state: 'visible', timeout: 10_000 });
    await createBtn.click();
    await page.waitForTimeout(400);
    await page.keyboard.type(folderName);
    await page.keyboard.press('Enter');
    await page.waitForTimeout(800);
    return { status: 'created', name: folderName };
  });
}

export async function listOutlookEmails(
  session,
  { limit = 20, folder = 'inbox', unreadOnly = false } = {}
) {
  return session.withPage('outlook', async (page) => {
    await navigateToFolder(page, folder);
    const emails = await scrapeVisibleMailList(page, limit, unreadOnly);
    return { folder, count: emails.length, emails };
  });
}

export async function groupOutlookEmails(
  session,
  {
    folder = 'inbox',
    groupBy = 'sender',
    unreadOnly = false,
    senderFilter = '',
    subjectFilter = '',
    hasAttachment = false,
    flaggedOnly = false,
    limit = 40,
  } = {}
) {
  return session.withPage('outlook', async (page) => {
    await navigateToFolder(page, folder);
    let emails = await scrapeVisibleMailList(page, Math.max(1, Math.min(Number(limit) || 40, 80)), unreadOnly);
    if (flaggedOnly) emails = emails.filter((e) => e.flagged);
    if (hasAttachment) emails = emails.filter((e) => e.hasAttachment);
    if (senderFilter) {
      const sf = String(senderFilter).toLowerCase();
      emails = emails.filter(
        (e) =>
          (e.sender || '').toLowerCase().includes(sf) ||
          (e.senderDomain || '').toLowerCase().includes(sf) ||
          (e.summary || '').toLowerCase().includes(sf)
      );
    }
    if (subjectFilter) {
      const subf = String(subjectFilter).toLowerCase();
      emails = emails.filter(
        (e) =>
          (e.subject || '').toLowerCase().includes(subf) ||
          (e.preview || '').toLowerCase().includes(subf)
      );
    }

    const groupsMap = new Map();
    for (const e of emails) {
      let key = e.sender || '(Unknown sender)';
      if (groupBy === 'domain') {
        key = e.senderDomain || (e.sender ? `name:${e.sender}` : '(Unknown)');
      } else if (groupBy === 'subject') {
        key =
          String(e.subject || '(No subject)')
            .replace(/^(?:(?:re|fw|fwd|ตอบกลับ|ส่งต่อ)\s*[:：]\s*)+/i, '')
            .trim()
            .slice(0, 80) || '(No subject)';
      } else if (groupBy === 'category') {
        key = e.categories && e.categories.length > 0 ? e.categories[0] : 'Uncategorized';
      } else if (groupBy === 'read_status') {
        key = e.unread ? 'Unread' : 'Read';
      }
      if (!groupsMap.has(key)) {
        groupsMap.set(key, { key, count: 0, unreadCount: 0, convIds: [], sampleSubjects: [] });
      }
      const g = groupsMap.get(key);
      g.count++;
      if (e.unread) g.unreadCount++;
      if (e.convId) g.convIds.push(e.convId);
      if (g.sampleSubjects.length < 4 && e.subject) g.sampleSubjects.push(e.subject.slice(0, 90));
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
  });
}

export async function manageOutlookEmails(
  session,
  { action, convIds = [], query = '', limit = 10, targetFolder = '', category = '', dryRun = false } = {}
) {
  if (!action) throw new Error('action is required');
  const ids = Array.isArray(convIds) ? convIds.filter(Boolean) : [];
  const q = String(query || '').trim().toLowerCase();
  const maxItems = Math.max(1, Math.min(Number(limit) || 10, 30));
  if (ids.length === 0 && !q) {
    throw new Error('Provide convIds or query to match emails');
  }

  return session.withPage('outlook', async (page) => {
    await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');
    await page.waitForTimeout(1200);

    const matched = await page.evaluate(
      ({ targetIds, targetQ, cap }) => {
        const rows = Array.from(
          document.querySelectorAll(
            '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
          )
        );
        const out = [];
        for (const r of rows) {
          const cid = r.getAttribute('data-convid') || '';
          const txt = `${r.innerText || ''} ${r.getAttribute('aria-label') || ''}`.toLowerCase();
          // convIds, when given, are the exact target set; query only applies without them.
          const hit = targetIds.length > 0 ? Boolean(cid) && targetIds.includes(cid) : txt.includes(targetQ);
          if (hit) {
            out.push({
              convId: cid,
              summary: (r.getAttribute('aria-label') || r.innerText || '').replace(/\s+/g, ' ').slice(0, 140),
            });
            if (out.length >= cap) break;
          }
        }
        return out;
      },
      { targetIds: ids, targetQ: q, cap: maxItems }
    );

    if (dryRun) {
      return {
        status: 'dry_run',
        action,
        targetFolder: targetFolder || undefined,
        category: category || undefined,
        matchedCount: matched.length,
        matched,
      };
    }

    const menuLabelMap = {
      mark_read: /mark as read|ทำเครื่องหมายว่าอ่านแล้ว/i,
      mark_unread: /mark as unread|ทำเครื่องหมายว่ายังไม่ได้อ่าน/i,
      archive: /^archive$|\barchive\b|เก็บถาวร/i,
      delete: /^delete$|\bdelete\b|^ลบ$/i,
      flag: /^flag$|\bflag\b|ตั้งค่าสถานะ/i,
      unflag: /clear flag|unflag|เอาค่าสถานะออก|ล้างค่าสถานะ/i,
      pin: /^pin$|ปักหมุด/i,
      unpin: /unpin|เลิกปักหมุด/i,
    };

    const results = [];
    for (const item of matched) {
      if (!item.convId) {
        // Without a stable id we cannot target this row; never act on the top row instead.
        results.push({ ...item, status: 'skipped', reason: 'missing_convid' });
        continue;
      }
      try {
        const rowLocator = page.locator(`[data-convid=${JSON.stringify(item.convId)}]`).first();
        await rowLocator.scrollIntoViewIfNeeded();
        await rowLocator.click({ button: 'right' });
        await page.waitForTimeout(350);

        if (action === 'move') {
          if (!targetFolder) throw new Error('targetFolder is required for action="move"');
          const moveItem = page.locator('[role="menu"] [role="menuitem"]').filter({ hasText: /^Move\b|Move to|ย้าย/i }).first();
          await moveItem.hover();
          await moveItem.click().catch(() => {});
          await page.waitForTimeout(450);
          const folderOpt = page
            .locator('[role="menu"] [role="menuitem"], [role="listbox"] [role="option"]')
            .filter({ hasText: exactLabel(targetFolder) })
            .first();
          await folderOpt.click();
          await page.waitForTimeout(450);
          results.push({ ...item, status: 'done', targetFolder });
        } else if (action === 'categorize') {
          if (!category) throw new Error('category is required for action="categorize"');
          const catItem = page.locator('[role="menu"] [role="menuitem"]').filter({ hasText: /Categorize|จัดประเภท/i }).first();
          await catItem.hover();
          await catItem.click().catch(() => {});
          await page.waitForTimeout(450);
          const catOpt = page
            .locator('[role="menu"] [role="menuitemcheckbox"], [role="menu"] [role="menuitem"]')
            .filter({ hasText: exactLabel(category) })
            .first();
          await catOpt.click();
          await page.waitForTimeout(350);
          results.push({ ...item, status: 'done', category });
        } else {
          const pattern = menuLabelMap[action];
          if (!pattern) throw new Error(`Unsupported action: ${action}`);
          const opt = page.locator('[role="menu"] [role="menuitem"], [role="menu"] button').filter({ hasText: pattern }).first();
          if ((await opt.count()) === 0) {
            await page.keyboard.press('Escape');
            results.push({ ...item, status: 'skipped', reason: 'action_not_applicable' });
            continue;
          }
          await opt.click();
          await page.waitForTimeout(380);
          results.push({ ...item, status: 'done' });
        }
      } catch (err) {
        await page.keyboard.press('Escape').catch(() => {});
        results.push({ ...item, status: 'error', error: err instanceof Error ? err.message : String(err) });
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
  });
}

export async function searchOutlookEmails(session, { query, limit = 15 } = {}) {
  if (!query || !query.trim()) throw new Error('query is required');

  return session.withPage('outlook', async (page) => {
    await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');

    const searchInput = page
      .locator(
        '#topSearchInput, #O365_NavHeader input[type="search"], input[aria-label*="Search" i], input[aria-label*="ค้นหา"]'
      )
      .first();

    await searchInput.waitFor({ state: 'visible', timeout: 15_000 });
    await searchInput.click();
    await searchInput.fill(query);
    await page.keyboard.press('Enter');
    await page.waitForTimeout(2500);

    const emails = await scrapeVisibleMailList(page, limit, false);
    return { query, count: emails.length, emails };
  });
}

// Exact (case-insensitive, whitespace-trimmed) menu label match: "Inbox" must not hit "Inbox/Archive".
function exactLabel(label) {
  const esc = String(label).trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`^\\s*${esc}\\s*$`, 'i');
}

export async function readOutlookEmail(session, { convId = '', query = '', index = 0 } = {}) {
  return session.withPage('outlook', async (page) => {
    await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');
    await page.waitForTimeout(1200);

    const clicked = await page.evaluate(
      ({ targetConvId, targetQuery, targetIndex }) => {
        const rows = Array.from(
          document.querySelectorAll(
            '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
          )
        );

        let match = null;
        if (targetConvId) {
          match = rows.find((r) => r.getAttribute('data-convid') === targetConvId);
        }
        // A given convId is authoritative: never swap in a query match from another thread.
        if (!match && !targetConvId && targetQuery) {
          const q = targetQuery.toLowerCase();
          match = rows.find(
            (r) =>
              (r.getAttribute('aria-label') || '').toLowerCase().includes(q) ||
              (r.innerText || '').toLowerCase().includes(q)
          );
        }
        if (!match && !targetConvId && !targetQuery && rows[targetIndex]) {
          match = rows[targetIndex];
        }

        if (match) {
          match.scrollIntoView({ block: 'center' });
          match.click();
          return {
            convId: match.getAttribute('data-convid') || undefined,
            summary: (match.getAttribute('aria-label') || '').slice(0, 260),
          };
        }
        return null;
      },
      { targetConvId: convId, targetQuery: query, targetIndex: index }
    );

    if (!clicked) {
      throw new Error('Matching email row not found in current Outlook list.');
    }

    await page
      .waitForSelector('#ReadingPaneContainerId, [data-app-section="MailReadCompose"]', {
        timeout: 15_000,
      })
      .catch(() => {});
    await page.waitForTimeout(1500);

    const content = await page.evaluate(() => {
      const pane =
        document.querySelector('#ReadingPaneContainerId') ||
        document.querySelector('[data-app-section="MailReadCompose"]');

      if (!pane) return { subject: '', bodies: [] };

      const heading =
        pane.querySelector('[role="heading"]')?.innerText?.trim() ||
        pane.querySelector('span[title]')?.innerText?.trim() ||
        '';

      const bodyEls = Array.from(
        pane.querySelectorAll('[aria-label="Message body"], #UniqueMessageBody, .wide-content-host')
      );

      const seen = new Set();
      const bodies = [];
      for (const el of bodyEls) {
        const txt = (el.innerText || '').trim();
        if (!txt || seen.has(txt.slice(0, 120))) continue;
        seen.add(txt.slice(0, 120));
        bodies.push(txt.slice(0, 6000));
      }

      if (bodies.length === 0) {
        bodies.push((pane.innerText || '').trim().slice(0, 6000));
      }

      return { subject: heading, bodies };
    });

    return {
      ...clicked,
      subject: content.subject,
      messages: content.bodies,
    };
  });
}

export async function replyOrForwardOutlookEmail(
  session,
  { convId = '', query = '', index = 0, mode = 'reply', to = '', body = '', confirmSend = false } = {}
) {
  if (!body || !body.trim()) throw new Error('body is required');
  if (mode === 'forward' && (!to || !to.trim())) {
    throw new Error('to (recipient email) is required when mode="forward"');
  }

  return session.withPage('outlook', async (page) => {
    await ensureAppReady(page, OUTLOOK_MAIL_URL, MAIL_READY_SELECTOR, 'Outlook Mail');
    await page.waitForTimeout(1200);

    const clicked = await page.evaluate(
      ({ targetConvId, targetQuery, targetIndex }) => {
        const rows = Array.from(
          document.querySelectorAll(
            '#MailList [role="option"][data-focusable-row="true"], [data-app-section="MessageList"] [data-convid]'
          )
        );
        // A given convId is authoritative: never swap in a query match from another thread.
        let match = targetConvId ? rows.find((r) => r.getAttribute('data-convid') === targetConvId) : null;
        if (!match && !targetConvId && targetQuery) {
          const q = targetQuery.toLowerCase();
          match = rows.find((r) => `${r.innerText || ''} ${r.getAttribute('aria-label') || ''}`.toLowerCase().includes(q));
        }
        // Never fall back to a row by index when a convId/query was given but not found.
        if (!match && !targetConvId && !targetQuery && rows[targetIndex]) match = rows[targetIndex];
        if (!match) return null;
        match.scrollIntoView({ block: 'center' });
        match.click();
        return { convId: match.getAttribute('data-convid') || '' };
      },
      { targetConvId: convId, targetQuery: query, targetIndex: index }
    );
    if (!clicked) throw new Error('Matching email row not found');

    await page.waitForTimeout(1300);

    const btnMap = {
      reply: 'button[aria-label="Reply" i], button[title="Reply" i], button[aria-label="ตอบกลับ"]',
      reply_all: 'button[aria-label="Reply all" i], button[title="Reply all" i], button[aria-label="ตอบกลับทั้งหมด"]',
      forward: 'button[aria-label="Forward" i], button[title="Forward" i], button[aria-label="ส่งต่อ"]',
    };
    const btn = page.locator(btnMap[mode] || btnMap.reply).first();
    await btn.waitFor({ state: 'visible', timeout: 10_000 });
    await btn.click();
    await page.waitForTimeout(1000);

    if (mode === 'forward' && to.trim()) {
      const toBox = page.locator('input[aria-label="To" i], div[aria-label="To" i][contenteditable="true"], input[aria-label="ถึง"]').first();
      await toBox.click();
      await page.keyboard.type(to.trim());
      await page.keyboard.press('Enter');
      await page.waitForTimeout(400);
    }

    const editor = page.locator('[role="textbox"][contenteditable="true"]').first();
    await editor.waitFor({ state: 'visible', timeout: 10_000 });
    await editor.click();
    await page.keyboard.insertText(body);
    await page.waitForTimeout(1500);

    if (!confirmSend) {
      return {
        status: 'draft_saved',
        sent: false,
        mode,
        convId: clicked.convId || undefined,
        to: to || undefined,
        note: `Saved ${mode} draft in Outlook Web. Pass confirmSend=true to send immediately.`,
      };
    }

    const sendBtn = page
      .locator('button[aria-label="Send" i], button[title^="Send" i], button[aria-label="ส่ง"], button[data-testid="ComposeSendButton"]')
      .first();
    await sendBtn.waitFor({ state: 'visible', timeout: 10_000 });
    await sendBtn.click();
    await page.waitForTimeout(1500);
    return {
      status: 'sent',
      sent: true,
      mode,
      convId: clicked.convId || undefined,
      to: to || undefined,
    };
  });
}

export async function draftOrSendOutlookEmail(
  session,
  { to, cc = '', subject = '', body = '', confirmSend = false } = {}
) {
  if (!to || !to.trim()) throw new Error('to (recipient email) is required');

  const params = new URLSearchParams();
  params.set('to', to);
  if (cc) params.set('cc', cc);
  if (subject) params.set('subject', subject);
  if (body) params.set('body', body);

  const deeplink = `https://outlook.cloud.microsoft/mail/deeplink/compose?${params.toString()}`;

  return session.withPage('outlook', async (page) => {
    await ensureAppReady(
      page,
      deeplink,
      '[data-app-section="MailReadCompose"], [role="textbox"][contenteditable="true"], button[aria-label="Send" i], button[aria-label="ส่ง"]',
      'Outlook Mail Compose'
    );

    // Wait for Outlook Web to initialize the draft and auto-save it to Drafts
    await page.waitForTimeout(2500);

    if (!confirmSend) {
      return {
        status: 'draft_saved',
        sent: false,
        to,
        cc: cc || undefined,
        subject,
        composeUrl: deeplink,
        note: 'Email opened and auto-saved as a Draft in Outlook Web. Pass confirmSend=true to send immediately.',
      };
    }

    const sendBtn = page
      .locator(
        'button[aria-label="Send" i], button[title^="Send" i], button[aria-label="ส่ง"], button[data-testid="ComposeSendButton"]'
      )
      .first();

    await sendBtn.waitFor({ state: 'visible', timeout: 15_000 });
    await sendBtn.click();
    await page.waitForTimeout(2000);

    return {
      status: 'sent',
      sent: true,
      to,
      cc: cc || undefined,
      subject,
    };
  });
}
