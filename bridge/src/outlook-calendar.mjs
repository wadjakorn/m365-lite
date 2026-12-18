import { OUTLOOK_CALENDAR_URL, ensureAppReady } from './browser.mjs';

const CALENDAR_READY_SELECTOR =
  '[data-app-section="CalendarModuleSurface"], [aria-label*="Calendar" i], [role="grid"]';

function calendarViewUrl(view = 'week') {
  const allowed = new Set(['day', 'workweek', 'week', 'month']);
  const safe = allowed.has(String(view).toLowerCase()) ? String(view).toLowerCase() : 'week';
  return `https://outlook.cloud.microsoft/calendar/view/${safe}`;
}

export async function listCalendarEvents(session, { view = 'week', limit = 40 } = {}) {
  return session.withPage('outlook', async (page) => {
    const url = calendarViewUrl(view);
    await ensureAppReady(page, url, CALENDAR_READY_SELECTOR, 'Outlook Calendar');
    if (!page.url().includes(`/calendar/view/${view}`)) {
      await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 30_000 });
      await page.waitForSelector(CALENDAR_READY_SELECTOR, { timeout: 20_000 });
    }
    await page.waitForTimeout(2000);

    const events = await page.evaluate((maxItems) => {
      const surface =
        document.querySelector('[data-app-section="CalendarModuleSurface"]') ||
        document.querySelector('#MainModule') ||
        document;

      const nodes = Array.from(
        surface.querySelectorAll('[role="button"][aria-label], [data-calitemid]')
      );

      const seen = new Set();
      const out = [];

      for (const el of nodes) {
        const aria = (el.getAttribute('aria-label') || '').trim();
        const text = (el.innerText || '').trim();
        // Filter out day-header / navigation buttons; real Outlook events have time/date details in aria-label
        const looksLikeEvent =
          Boolean(el.getAttribute('data-calitemid')) ||
          (/\d{1,2}:\d{2}/.test(aria) && aria.length > 15) ||
          (aria.includes(',') && (aria.includes('AM') || aria.includes('PM') || aria.includes('น.')));

        if (!looksLikeEvent) continue;
        const key = aria || text;
        if (!key || seen.has(key)) continue;
        seen.add(key);

        out.push({
          title: text.replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '').split(/\n+/)[0] || aria.split(',')[0] || '',
          details: aria,
        });

        if (out.length >= maxItems) break;
      }

      return out;
    }, limit);

    return { view, url: page.url(), count: events.length, events };
  });
}

export async function createOrDraftCalendarEvent(
  session,
  {
    title,
    startIso,
    endIso,
    attendees = [],
    location = '',
    body = '',
    confirmSave = false,
  } = {}
) {
  if (!title || !title.trim()) throw new Error('title is required');
  if (!startIso || !endIso) {
    throw new Error('startIso and endIso are required (e.g. "2026-12-05T10:00:00+07:00")');
  }

  const params = new URLSearchParams();
  params.set('rru', 'addevent');
  params.set('subject', title);
  params.set('startdt', startIso);
  params.set('enddt', endIso);
  if (body) params.set('body', body);
  if (location) params.set('location', location);
  if (Array.isArray(attendees) && attendees.length > 0) {
    params.set('to', attendees.join(','));
  }

  const deeplink = `https://outlook.cloud.microsoft/calendar/deeplink/compose?${params.toString()}`;

  return session.withPage('outlook', async (page) => {
    await ensureAppReady(
      page,
      deeplink,
      'button[aria-label="Save" i], button[aria-label="Send" i], button[aria-label="บันทึก"], button[aria-label="ส่ง"], input[aria-label*="title" i]',
      'Outlook Calendar Compose'
    );
    await page.waitForTimeout(2000);

    if (!confirmSave) {
      return {
        status: 'draft_ready',
        saved: false,
        title,
        startIso,
        endIso,
        attendees,
        location: location || undefined,
        composeUrl: deeplink,
        note: 'Calendar event form prepared (not saved/sent). Pass confirmSave=true to save/send invite.',
      };
    }

    const saveBtn = page
      .locator(
        'button[aria-label="Save" i], button[aria-label="Send" i], button[aria-label="บันทึก"], button[aria-label="ส่ง"]'
      )
      .first();

    await saveBtn.waitFor({ state: 'visible', timeout: 15_000 });
    await saveBtn.click();
    await page.waitForTimeout(2000);

    return {
      status: 'saved',
      saved: true,
      title,
      startIso,
      endIso,
      attendees,
      location: location || undefined,
    };
  });
}
