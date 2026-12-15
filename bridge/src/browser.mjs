import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { chromium } from 'playwright-core';

export const TEAMS_URL = 'https://teams.cloud.microsoft/';
export const OUTLOOK_MAIL_URL = 'https://outlook.cloud.microsoft/mail/';
export const OUTLOOK_CALENDAR_URL = 'https://outlook.cloud.microsoft/calendar/view/week';

export function getProfileDir() {
  const dir =
    process.env.M365_LITE_PROFILE_DIR ||
    path.join(os.homedir(), '.config', 'm365-lite', 'chrome-profile');
  fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
  return dir;
}

export function isAuthRedirect(url) {
  if (!url) return true;
  const lower = url.toLowerCase();
  return (
    lower.includes('login.microsoftonline.com') ||
    lower.includes('login.live.com') ||
    lower.includes('login.microsoft.com') ||
    lower.includes('/oauth2/')
  );
}

/**
 * Simple async FIFO lock so concurrent MCP tool calls do not collide on browser pages.
 */
class AsyncMutex {
  constructor() {
    this._tail = Promise.resolve();
  }

  run(fn) {
    const next = this._tail.then(fn, fn);
    this._tail = next.catch(() => {});
    return next;
  }
}

export class M365BrowserSession {
  constructor({ headless = true, keepAlive = false } = {}) {
    this.headless = headless;
    this.keepAlive = keepAlive;
    this.context = null;
    this.pages = new Map();
    this.mutex = new AsyncMutex();
  }

  async ensureContext() {
    if (this.context) return this.context;

    const profileDir = getProfileDir();
    const channel = process.env.M365_LITE_BROWSER_CHANNEL || 'chrome';

    try {
      this.context = await chromium.launchPersistentContext(profileDir, {
        channel,
        headless: this.headless,
        viewport: { width: 1366, height: 900 },
        args: ['--disable-blink-features=AutomationControlled'],
      });
    } catch (err) {
      const msg = String(err?.message || err);
      if (msg.includes('SingletonLock') || msg.includes('already in use')) {
        throw new Error(
          `Browser profile "${profileDir}" is currently locked by another m365-lite process. Close the login window or stop the other running bridge first.`
        );
      }
      throw err;
    }

    this.context.on('close', () => {
      this.context = null;
      this.pages.clear();
    });

    return this.context;
  }

  async getPage(slot) {
    const context = await this.ensureContext();
    const existing = this.pages.get(slot);
    if (existing && !existing.isClosed()) {
      return existing;
    }

    // Reuse initial blank page if available
    let page;
    if (this.pages.size === 0 && context.pages().length > 0) {
      page = context.pages()[0];
    } else {
      page = await context.newPage();
    }
    page.setDefaultTimeout(25_000);
    this.pages.set(slot, page);
    return page;
  }

  async withPage(slot, fn) {
    return this.mutex.run(async () => {
      const page = await this.getPage(slot);
      try {
        return await fn(page);
      } finally {
        if (!this.keepAlive) {
          await this.close();
        }
      }
    });
  }

  async checkStatus() {
    return this.mutex.run(async () => {
      const results = {};
      try {
        for (const [slot, url] of [
          ['teams', TEAMS_URL],
          ['outlook', OUTLOOK_MAIL_URL],
        ]) {
          const page = await this.getPage(slot);
          await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 30_000 });
          await page.waitForTimeout(2500);
          const currentUrl = page.url();
          results[slot] = {
            authenticated: !isAuthRedirect(currentUrl),
            url: currentUrl,
            title: await page.title().catch(() => ''),
          };
        }
      } finally {
        if (!this.keepAlive) {
          await this.close();
        }
      }
      return {
        profileDir: getProfileDir(),
        ...results,
      };
    });
  }

  async debugDom(target = 'teams') {
    const url =
      target === 'calendar'
        ? OUTLOOK_CALENDAR_URL
        : target === 'mail' || target === 'outlook'
          ? OUTLOOK_MAIL_URL
          : TEAMS_URL;
    const slot = target === 'teams' ? 'teams' : 'outlook';

    return this.withPage(slot, async (page) => {
      await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 30_000 });
      await page.waitForTimeout(3500);
      return page.evaluate(() => ({
        url: location.href,
        title: document.title,
        dataTids: Array.from(document.querySelectorAll('[data-tid]'))
          .map((el) => el.getAttribute('data-tid'))
          .filter(Boolean)
          .slice(0, 60),
        dataAppSections: Array.from(document.querySelectorAll('[data-app-section]'))
          .map((el) => el.getAttribute('data-app-section'))
          .filter(Boolean),
        roles: {
          treeitem: document.querySelectorAll('[role="treeitem"]').length,
          option: document.querySelectorAll('[role="option"]').length,
          textbox: document.querySelectorAll('[role="textbox"]').length,
        },
      }));
    });
  }

  async interactiveLogin() {
    const profileDir = getProfileDir();
    const channel = process.env.M365_LITE_BROWSER_CHANNEL || 'chrome';

    const context = await chromium.launchPersistentContext(profileDir, {
      channel,
      headless: false,
      viewport: { width: 1280, height: 840 },
      args: ['--disable-blink-features=AutomationControlled'],
    });

    const teamsPage = context.pages()[0] || (await context.newPage());
    await teamsPage.goto(TEAMS_URL, { waitUntil: 'domcontentloaded' }).catch(() => {});

    const outlookPage = await context.newPage();
    await outlookPage.goto(OUTLOOK_MAIL_URL, { waitUntil: 'domcontentloaded' }).catch(() => {});

    await teamsPage.bringToFront();

    console.error('\n[m365-lite] Chrome opened with persistent profile:');
    console.error(`  ${profileDir}`);
    console.error('[m365-lite] Sign in to BOTH tabs (Teams + Outlook), then close the Chrome window to save your session.\n');

    await new Promise((resolve) => {
      context.on('close', resolve);
    });
  }

  async close() {
    if (this.context) {
      const ctx = this.context;
      this.context = null;
      this.pages.clear();
      await ctx.close().catch(() => {});
    }
  }
}

export async function ensureAppReady(page, url, readySelector, appName) {
  const current = page.url();
  const targetHost = new URL(url).hostname;
  const onSameHost = current && current.includes(targetHost);

  if (!onSameHost || isAuthRedirect(current)) {
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 35_000 });
  }

  // Wait briefly for possible SSO redirect
  await page.waitForTimeout(1500);
  if (isAuthRedirect(page.url())) {
    throw new Error(
      `Not signed in to ${appName} (redirected to ${page.url()}). Run "m365-lite login" first.`
    );
  }

  try {
    await page.waitForSelector(readySelector, { timeout: 25_000 });
  } catch {
    if (isAuthRedirect(page.url())) {
      throw new Error(`Not signed in to ${appName}. Run "m365-lite login" first.`);
    }
    throw new Error(
      `Timed out waiting for ${appName} UI (${readySelector}). Current URL: ${page.url()}`
    );
  }
}
