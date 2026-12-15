import { OUTLOOK_MAIL_URL, ensureAppReady } from './browser.mjs';

const MAIL_READY_SELECTOR =
  '#MailList, [data-app-section="MessageList"], [data-app-section="MailReadCompose"]';

function folderUrl(folder) {
  const f = (folder || 'inbox').toLowerCase();
  if (f === 'drafts') return 'https://outlook.cloud.microsoft/mail/drafts';
  if (f === 'sent' || f === 'sentitems') return 'https://outlook.cloud.microsoft/mail/sentitems';
  return OUTLOOK_MAIL_URL;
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

        const unread =
          aria.toLowerCase().startsWith('unread') ||
          aria.includes('ยังไม่ได้อ่าน') ||
          Boolean(row.querySelector('[aria-label*="Unread" i]'));

        if (onlyUnread && !unread) continue;

        const lines = text
          .split(/\n+/)
          .map((l) => l.trim())
          .filter(Boolean);

        out.push({
          index: out.length,
          convId: convId || undefined,
          unread,
          sender: lines[0] || '',
          subject: lines[1] || '',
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

export async function listOutlookEmails(
  session,
  { limit = 20, folder = 'inbox', unreadOnly = false } = {}
) {
  return session.withPage('outlook', async (page) => {
    const targetUrl = folderUrl(folder);
    await ensureAppReady(page, targetUrl, MAIL_READY_SELECTOR, 'Outlook Mail');
    if (folder && folder.toLowerCase() !== 'inbox') {
      await page.goto(targetUrl, { waitUntil: 'domcontentloaded', timeout: 30_000 });
      await page.waitForSelector(MAIL_READY_SELECTOR, { timeout: 20_000 });
    }
    await page.waitForTimeout(1500);

    const emails = await scrapeVisibleMailList(page, limit, unreadOnly);
    return { folder, count: emails.length, emails };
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
        if (!match && targetQuery) {
          const q = targetQuery.toLowerCase();
          match = rows.find(
            (r) =>
              (r.getAttribute('aria-label') || '').toLowerCase().includes(q) ||
              (r.innerText || '').toLowerCase().includes(q)
          );
        }
        if (!match && rows[targetIndex]) {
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
