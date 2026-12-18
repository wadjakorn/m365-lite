// M365 Lite Proactive Agent — MV3 Background Service Worker (Phase 2A + 2B)

import {
  clearItemsByStatus,
  deleteChatThread,
  deleteTriageItem,
  getAllChatThreads,
  getAllTriageItems,
  getChatThread,
  getMeta,
  getTriageItem,
  hasSeenEvent,
  markSeenEvent,
  pruneSeenEvents,
  putChatThread,
  putTriageItem,
  setMeta,
} from './db.js';
import { askAgent, enrichWithLlm, generateDigestSummary, refineDraft, testLlmConnection } from './llm.js';
import {
  getRelayState,
  getRelayToken,
  probeRelayHealth,
  syncRelayConnection,
} from './relay-client.js';
import {
  PRIORITY_RANK,
  detectStaleOrNoiseMeetingMail,
  evaluateRules,
  findActiveMeeting,
  getFollowUpOverdueHours,
  getLocalDateKey,
  getTodaysMeetings,
  isActionableReadUnrepliedTeams,
  isFollowUpDue,
  isQuietHoursNow,
  loadProactiveConfig,
  makeFingerprint,
  saveProactiveConfig,
  shouldTriggerScheduledDigest,
} from './rules.js';

const HEARTBEAT_ALARM = 'm365_proactive_heartbeat';
let digestGenerating = false;
let digestGeneratingStartedAt = 0;

function isDigestGeneratingNow() {
  if (!digestGenerating) return false;
  if (Date.now() - digestGeneratingStartedAt > 180_000) {
    digestGenerating = false;
    digestGeneratingStartedAt = 0;
    return false;
  }
  return true;
}
const PRUNE_ALARM = 'm365_proactive_prune';
const NOTIFY_COOLDOWN_MS = 10 * 60 * 1000;

const TEAMS_URL_PATTERNS = [
  'https://teams.cloud.microsoft/*',
  'https://teams.microsoft.com/*',
];
const OUTLOOK_URL_PATTERNS = [
  'https://outlook.cloud.microsoft/*',
  'https://outlook.office.com/*',
  'https://outlook.office365.com/*',
  'https://outlook.live.com/*',
];

async function ensureAlarms() {
  const existing = await chrome.alarms.getAll();
  const names = new Set(existing.map((a) => a.name));
  if (!names.has(HEARTBEAT_ALARM)) {
    chrome.alarms.create(HEARTBEAT_ALARM, { periodInMinutes: 1 });
  }
  if (!names.has(PRUNE_ALARM)) {
    chrome.alarms.create(PRUNE_ALARM, { periodInMinutes: 180 });
  }
}

function classifyM365Url(rawUrl) {
  if (!rawUrl) return null;
  try {
    const host = new URL(rawUrl).hostname.toLowerCase();
    if (host === 'teams.cloud.microsoft' || host.endsWith('.teams.cloud.microsoft') || host === 'teams.microsoft.com' || host.endsWith('.teams.microsoft.com')) {
      return 'teams';
    }
    if (
      host === 'outlook.cloud.microsoft' ||
      host.endsWith('.outlook.cloud.microsoft') ||
      host === 'outlook.office.com' ||
      host === 'outlook.office365.com' ||
      host === 'outlook.live.com'
    ) {
      return 'outlook';
    }
  } catch {
    // ignore malformed URL
  }
  return null;
}

async function findM365Tabs() {
  const allTabs = await chrome.tabs.query({});
  const teamsTabs = [];
  const outlookTabs = [];
  for (const tab of allTabs) {
    const kind = classifyM365Url(tab.url || tab.pendingUrl || '');
    if (kind === 'teams') teamsTabs.push(tab);
    else if (kind === 'outlook') outlookTabs.push(tab);
  }
  return { teamsTabs, outlookTabs };
}

async function sendToM365Tab(tab, payload) {
  if (!tab?.id) throw new Error('Invalid tab');
  if (tab.discarded) {
    await chrome.tabs.reload(tab.id).catch(() => {});
    return { ok: false, woken: true };
  }
  try {
    const res = await chrome.tabs.sendMessage(tab.id, payload);
    return { ok: true, res, reconnected: false };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    // Re-inject observer into already-open tab if extension was reloaded or tab predated install
    if (chrome.scripting?.executeScript) {
      try {
        await chrome.scripting.executeScript({
          target: { tabId: tab.id },
          files: ['scripts/defaults.js', 'scripts/observer.js'],
        });
        await new Promise((r) => setTimeout(r, 380));
        const res = await chrome.tabs.sendMessage(tab.id, payload);
        return { ok: true, res, reconnected: true };
      } catch (reErr) {
        throw new Error(reErr instanceof Error ? reErr.message : msg);
      }
    }
    throw err;
  }
}

async function protectOpenTabs() {
  const config = await loadProactiveConfig();
  if (!config.enabled || !config.protectTabs) return;

  const { teamsTabs, outlookTabs } = await findM365Tabs();
  for (const tab of [...teamsTabs, ...outlookTabs]) {
    if (tab.id && tab.autoDiscardable !== false) {
      chrome.tabs.update(tab.id, { autoDiscardable: false }).catch(() => {});
    }
  }
}

async function getStoredMeetings() {
  const snap = await getMeta('calendarSnapshot', null);
  return Array.isArray(snap?.events) ? snap.events : [];
}

async function updateBadge() {
  const config = await loadProactiveConfig();
  if (!config.enabled) {
    await chrome.action.setBadgeText({ text: '' });
    return;
  }

  const items = await getAllTriageItems();
  const active = items.filter(
    (i) => i.status === 'active' && i.priority !== 'noise' && !detectStaleOrNoiseMeetingMail(i, new Date(now))
  );
  const p0Count = active.filter((i) => i.priority === 'P0').length;
  const p1Count = active.filter((i) => i.priority === 'P1').length;
  const count = p0Count + p1Count;

  if (count === 0) {
    await chrome.action.setBadgeText({ text: '' });
    return;
  }

  await chrome.action.setBadgeText({ text: count > 99 ? '99+' : String(count) });
  await chrome.action.setBadgeBackgroundColor({
    color: p0Count > 0 ? '#dc2626' : '#5b5fc7',
  });
}

function broadcastInboxUpdated() {
  chrome.runtime.sendMessage({ type: 'M365_INBOX_UPDATED' }).catch(() => {
    // Side panel might be closed
  });
}

async function getSuppressionContext(config) {
  const quiet = isQuietHoursNow(config.quietHours);
  let activeMeeting = null;
  if (config.meetingAwareDnd) {
    const meetings = await getStoredMeetings();
    activeMeeting = findActiveMeeting(meetings);
  }
  return { quiet, activeMeeting };
}

async function maybeNotify(item, config, isEscalated, isBaseline) {
  if (isBaseline) return;
  if (item.status !== 'active') return;

  const wantsNotify =
    (item.priority === 'P0' && config.notifyP0) ||
    (item.priority === 'P1' && config.notifyP1);
  if (!wantsNotify) return;

  const { quiet, activeMeeting } = await getSuppressionContext(config);

  if (quiet) {
    const canBreak = item.priority === 'P0' && item.isVip && config.quietHours.allowVipBreakthrough;
    if (!canBreak) return;
  }

  if (activeMeeting) {
    const canBreak = item.priority === 'P0' && item.isVip;
    if (!canBreak) {
      item.missedDuringMeeting = activeMeeting.title || 'Meeting';
      await putTriageItem(item);
      return;
    }
  }

  const now = Date.now();
  if (!isEscalated && item.lastNotifiedAt && now - item.lastNotifiedAt < NOTIFY_COOLDOWN_MS) {
    return;
  }

  const notifId = `m365-item::${item.id}`;
  const prefix = item.priority === 'P0' ? '🔴 Urgent' : '🟣 Action';
  const appLabel = item.source === 'teams' ? 'Teams' : 'Outlook';
  const title = `${prefix} · ${appLabel}: ${item.title || 'New message'}`.slice(0, 100);
  const message = (item.summary || item.preview || item.reason || '').slice(0, 220);

  try {
    chrome.notifications.create(notifId, {
      type: 'basic',
      iconUrl: chrome.runtime.getURL('icons/icon128.png'),
      title,
      message,
      contextMessage: item.reason ? item.reason.slice(0, 80) : undefined,
      priority: item.priority === 'P0' ? 2 : 1,
      buttons: [{ title: 'Open' }, { title: 'Snooze 1h' }],
    });
    item.lastNotifiedAt = now;
    await putTriageItem(item);
  } catch {
    // Ignore notification permission errors
  }
}

async function processObserverEvents(events, senderTab, { isBaseline = false } = {}) {
  const config = await loadProactiveConfig();
  if (!config.enabled) return { processed: 0 };
  if (!Array.isArray(events) || events.length === 0) return { processed: 0 };

  let processed = 0;
  let lastLlmError = null;
  let llmCallsThisBatch = 0;
  const MAX_LLM_CALLS_PER_BATCH = 5;

  for (const event of events) {
    if (event.source === 'teams' && !config.watchTeams) continue;
    if (event.source === 'outlook' && !config.watchOutlook) continue;

    const itemId = `${event.source}:${event.roomId}`;
    const existing = await getTriageItem(itemId);

    // Auto-clear Teams triage item when user replies directly in Teams Web
    if (event.source === 'teams' && event.repliedByMe) {
      if (
        existing &&
        config.autoClearRepliedTeams &&
        (existing.status === 'active' || existing.status === 'snoozed')
      ) {
        const nowTs = Date.now();
        existing.repliedAt = nowTs;
        existing.unread = false;
        existing.readUnreplied = false;
        existing.status = 'done';
        existing.snoozeUntil = null;
        existing.updatedAt = nowTs;
        await putTriageItem(existing);
        processed++;
      }
      continue;
    }

    let isReadUnreplied = false;
    if (!event.unread) {
      const trackableTeams =
        event.source === 'teams' &&
        config.trackReadUnrepliedTeams &&
        isActionableReadUnrepliedTeams(event, config);

      if (trackableTeams) {
        if (existing && existing.status === 'active' && existing.preview === event.preview) {
          if (existing.unread || !existing.readUnreplied) {
            existing.unread = false;
            existing.readUnreplied = true;
            await putTriageItem(existing);
            processed++;
          }
          continue;
        }
        isReadUnreplied = true;
        event.readUnreplied = true;
      } else {
        if (existing && existing.status === 'active' && existing.preview === event.preview) {
          existing.unread = false;
          await putTriageItem(existing);
        }
        continue;
      }
    }

    const fp = makeFingerprint(event);
    const alreadySeen = await hasSeenEvent(fp);
    if (alreadySeen) continue;

    await markSeenEvent(fp);

    const ruleResult = evaluateRules(event, config);

    let triage = { ...ruleResult, llmUsed: false, llmError: null };
    const shouldCallLlm =
      config.llm.provider !== 'none' &&
      !ruleResult.isMuted &&
      (!isBaseline || ruleResult.priority === 'P0') &&
      llmCallsThisBatch < MAX_LLM_CALLS_PER_BATCH;

    if (shouldCallLlm) {
      llmCallsThisBatch++;
      triage = await enrichWithLlm(event, ruleResult, config);
      if (triage.llmError) {
        lastLlmError = triage.llmError;
      }
    }

    const now = Date.now();
    const prevPriority = existing ? existing.priority : 'noise';
    const isEscalated = PRIORITY_RANK[triage.priority] > PRIORITY_RANK[prevPriority];

    const history = Array.isArray(existing?.history) ? existing.history.slice(-7) : [];
    if (event.preview) {
      history.push({
        at: now,
        sender: event.sender || '',
        text: event.preview,
      });
    }

    let nextStatus = 'active';
    let snoozeUntil = null;
    if (triage.isMuted || triage.priority === 'noise') {
      nextStatus = 'muted';
    } else if (existing?.status === 'snoozed' && existing.snoozeUntil > now && !isEscalated) {
      nextStatus = 'snoozed';
      snoozeUntil = existing.snoozeUntil;
    }

    const item = {
      id: itemId,
      source: event.source,
      roomId: event.roomId,
      convId: event.convId || existing?.convId || '',
      title: event.title || existing?.title || '(Untitled)',
      sender: event.sender || existing?.sender || '',
      preview: event.preview || '',
      ariaLabel: event.ariaLabel || existing?.ariaLabel || '',
      unread: Boolean(event.unread),
      readUnreplied: Boolean(isReadUnreplied),
      mentioned: Boolean(event.mentioned),
      priority: triage.priority,
      reason: triage.reason,
      summary: triage.summary,
      actionRequired: triage.actionRequired,
      suggestedReply: triage.suggestedReply || existing?.suggestedReply || '',
      isVip: triage.isVip,
      llmUsed: triage.llmUsed,
      status: nextStatus,
      snoozeUntil,
      tabId: senderTab?.id || existing?.tabId || null,
      history,
      createdAt: existing?.createdAt || (isReadUnreplied && Number.isFinite(event.lastMessageMs) ? event.lastMessageMs : now),
      updatedAt: isReadUnreplied && Number.isFinite(event.lastMessageMs) ? event.lastMessageMs : now,
      lastNotifiedAt: existing?.lastNotifiedAt || 0,
      repliedAt: null,
      followUpNotifiedAt: 0,
      missedDuringMeeting: existing?.missedDuringMeeting || null,
      notes: Array.isArray(existing?.notes) ? existing.notes : [],
      fullContext: existing?.fullContext || '',
      fullContextAt: existing?.fullContextAt || null,
    };

    await putTriageItem(item);
    if (!isReadUnreplied) {
      await maybeNotify(item, config, isEscalated, isBaseline);
    }
    processed++;
  }

  await setMeta('lastScanAt', Date.now());
  if (lastLlmError !== null) {
    await setMeta('lastLlmError', { message: lastLlmError, at: Date.now() });
  } else if (llmCallsThisBatch > 0) {
    await setMeta('lastLlmError', null);
  }

  if (processed > 0) {
    await updateBadge();
    broadcastInboxUpdated();
  }

  return { processed, lastLlmError };
}

async function wakeSnoozedItems() {
  const now = Date.now();
  const items = await getAllTriageItems();
  let woke = 0;
  for (const item of items) {
    if (item.status === 'snoozed' && item.snoozeUntil && item.snoozeUntil <= now) {
      item.status = 'active';
      item.snoozeUntil = null;
      item.updatedAt = now;
      await putTriageItem(item);
      woke++;
    }
  }
  if (woke > 0) {
    await updateBadge();
    broadcastInboxUpdated();
  }
  return woke;
}

// Phase 2B: Unreplied Follow-up Tracker
async function checkOverdueFollowUps(config) {
  if (!config.enabled || !config.followUpReminder) return 0;
  const { quiet, activeMeeting } = await getSuppressionContext(config);
  if (quiet || activeMeeting) return 0;

  const now = Date.now();
  const items = await getAllTriageItems();
  const overdueToNotify = items.filter(
    (item) => isFollowUpDue(item, config, now) && !item.followUpNotifiedAt
  );
  if (overdueToNotify.length === 0) return 0;

  for (const item of overdueToNotify) {
    item.followUpNotifiedAt = now;
    await putTriageItem(item);
  }

  const top = overdueToNotify[0];
  const hrs = getFollowUpOverdueHours(top, config, now);
  const title =
    overdueToNotify.length === 1
      ? `⏰ Follow-up (${hrs}h) · ${top.title}`.slice(0, 100)
      : `⏰ ${overdueToNotify.length} unreplied follow-ups (>${config.followUpHours}h)`;
  const message =
    overdueToNotify.length === 1
      ? (top.summary || top.preview || 'Waiting for your reply').slice(0, 220)
      : overdueToNotify
          .slice(0, 3)
          .map((i) => `• [${i.priority}] ${i.title}`)
          .join('\n');

  try {
    chrome.notifications.create(
      overdueToNotify.length === 1 ? `m365-item::${top.id}` : `m365-followup::${now}`,
      {
        type: 'basic',
        iconUrl: chrome.runtime.getURL('icons/icon128.png'),
        title,
        message,
        priority: 1,
        buttons: overdueToNotify.length === 1 ? [{ title: 'Open' }, { title: 'Snooze 1h' }] : undefined,
      }
    );
  } catch {
    // Ignore notification errors
  }

  broadcastInboxUpdated();
  return overdueToNotify.length;
}

// Phase 2B: Meeting-Aware Post-Meeting Catch-up
async function checkMeetingTransitions(config) {
  if (!config.enabled || !config.meetingAwareDnd) return;
  const meetings = await getStoredMeetings();
  const activeMeeting = findActiveMeeting(meetings);
  const prevMeeting = await getMeta('lastActiveMeeting', null);

  if (activeMeeting) {
    if (!prevMeeting || prevMeeting.id !== activeMeeting.id) {
      await setMeta('lastActiveMeeting', {
        id: activeMeeting.id,
        title: activeMeeting.title,
        endMs: activeMeeting.endMs,
      });
      broadcastInboxUpdated();
    }
    return;
  }

  if (prevMeeting) {
    await setMeta('lastActiveMeeting', null);
    const items = await getAllTriageItems();
    const missed = items.filter((i) => i.status === 'active' && i.missedDuringMeeting);

    if (missed.length > 0 && !isQuietHoursNow(config.quietHours)) {
      const p0Count = missed.filter((i) => i.priority === 'P0').length;
      const lines = missed.slice(0, 3).map((i) => `• [${i.priority}] ${i.title}`);
      try {
        chrome.notifications.create(`m365-catchup::${Date.now()}`, {
          type: 'basic',
          iconUrl: chrome.runtime.getURL('icons/icon128.png'),
          title: `📅 Post-Meeting Catch-up (${missed.length} new)`,
          message:
            (p0Count > 0 ? `${p0Count} Urgent · ` : '') +
            `While in "${prevMeeting.title}":\n${lines.join('\n')}`,
          priority: p0Count > 0 ? 2 : 1,
        });
      } catch {
        // Ignore
      }
    }

    for (const item of missed) {
      item.missedDuringMeeting = null;
      await putTriageItem(item);
    }
    broadcastInboxUpdated();
  }
}

// Phase 2B: Scheduled Morning / EOD Digest notification
async function checkScheduledDigest(config) {
  if (!config.enabled) return;
  const lastSent = await getMeta('lastDigestSent', {});
  const slot = shouldTriggerScheduledDigest(config.digest, lastSent, new Date());
  if (!slot) return;

  const todayKey = getLocalDateKey(new Date());
  await setMeta('lastDigestSent', { ...lastSent, [slot]: todayKey });

  const digest = await buildDigestPayload(config);
  const label = slot === 'morning' ? '☀️ Morning Briefing' : '🌇 End-of-Day Digest';
  const summaryLine = `Urgent: ${digest.counts.p0} · Action: ${digest.counts.p1} · Overdue: ${digest.counts.overdue} · Meetings: ${digest.meetings.length}`;
  const topLines = digest.topItems
    .slice(0, 3)
    .map((i) => `• [${i.priority}] ${i.title}`)
    .join('\n');

  try {
    chrome.notifications.create(`m365-digest::${slot}::${todayKey}`, {
      type: 'basic',
      iconUrl: chrome.runtime.getURL('icons/icon128.png'),
      title: `M365 Lite · ${label}`,
      message: topLines ? `${summaryLine}\n${topLines}` : `${summaryLine}\nAll clear!`,
      priority: digest.counts.p0 > 0 ? 2 : 1,
    });
  } catch {
    // Ignore
  }
}

function computeDigestFingerprint(items, todaysMeetings, config, now = Date.now()) {
  const dateKey = getLocalDateKey(new Date(now));
  const active = (items || [])
    .filter((i) => i.status === 'active' && i.priority !== 'noise')
    .sort((a, b) => String(a.id).localeCompare(String(b.id)))
    .map(
      (i) =>
        `${i.id}|${i.priority}|${i.updatedAt || 0}|${isFollowUpDue(i, config, now) ? 1 : 0}|${Array.isArray(i.notes) ? i.notes.length : 0}`
    );
  const mtgs = (todaysMeetings || [])
    .map((m) => `${m.id || ''}|${m.timeLabel || ''}|${m.title || ''}`)
    .sort();
  return JSON.stringify({
    v: 2,
    dateKey,
    lang: config?.replyLanguage || 'auto',
    instr: config?.llm?.customInstructions || '',
    active,
    mtgs,
  });
}

// Items scanned before the icon-glyph fix stored a Fluent icon (Private Use Area char) as the
// sender/title, with the real row lines shifted into preview. Rebuild them from the stored
// fields; items that left the mail list (e.g. invites auto-moved to Deleted Items) never
// get rescanned otherwise.
const ICON_GLYPHS = /[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g;
const HAS_ICON_GLYPH = /[\uE000-\uF8FF]/;
const MONOGRAM = /^[A-Za-z0-9\u0E00-\u0E7F]{1,2}$/;

async function repairIconGlyphItems() {
  const items = await getAllTriageItems();
  let repaired = 0;
  for (const item of items) {
    if (!item) continue;
    const isOutlook = item.source === 'outlook';
    const head = isOutlook ? [item.sender, item.title] : [item.title];
    const hasGlyph = head.some((v) => HAS_ICON_GLYPH.test(String(v || '')));
    // an Outlook subject of 1-2 letters is the avatar monogram shifted into the subject slot
    const monogramTitle = isOutlook && MONOGRAM.test(String(item.title || '').trim());
    if (!hasGlyph && !monogramTitle) continue;
    const lines = [...head, ...String(item.preview || '').split(' · ')]
      .map((l) => String(l || '').replace(ICON_GLYPHS, '').trim())
      .filter(Boolean);
    if (isOutlook) {
      while (lines.length >= 3 && MONOGRAM.test(lines[0])) lines.shift();
      item.sender = lines[0] || '';
      item.title = lines[1] || item.sender || '(No subject)';
      item.preview = lines.slice(2).join(' · ');
    } else {
      item.title = lines[0] || item.title;
      item.preview = lines.slice(1).join(' · ');
    }
    await putTriageItem(item);
    repaired++;
  }
  return repaired;
}

async function cleanupStaleMeetingItems() {
  const items = await getAllTriageItems();
  const now = new Date();
  let cleaned = 0;
  for (const item of items) {
    if (!item || item.source !== 'outlook') continue;
    if (item.status !== 'active' && item.status !== 'snoozed') continue;
    const stale = detectStaleOrNoiseMeetingMail(item, now);
    if (stale && stale.isNoise) {
      item.priority = 'noise';
      item.status = 'muted';
      item.reason = stale.reason;
      item.actionRequired = false;
      await putTriageItem(item);
      cleaned++;
    }
  }
  if (cleaned > 0) {
    await updateBadge();
    broadcastInboxUpdated();
  }
  return cleaned;
}

async function buildDigestPayload(configOverride) {
  const [config, items, meetings, cachedAiDigest] = await Promise.all([
    configOverride ? Promise.resolve(configOverride) : loadProactiveConfig(),
    getAllTriageItems(),
    getStoredMeetings(),
    getMeta('lastAiDigest', null),
  ]);

  const now = Date.now();
  const active = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
  const p0 = active.filter((i) => i.priority === 'P0');
  const p1 = active.filter((i) => i.priority === 'P1');
  const overdue = active.filter((i) => isFollowUpDue(i, config, now));
  const todaysMeetings = getTodaysMeetings(meetings, new Date(now));

  const topItems = [...active]
    .sort((a, b) => {
      const diff = (PRIORITY_RANK[b.priority] || 0) - (PRIORITY_RANK[a.priority] || 0);
      if (diff !== 0) return diff;
      return (b.updatedAt || 0) - (a.updatedAt || 0);
    })
    .slice(0, 8)
    .map((i) => ({
      id: i.id,
      source: i.source,
      priority: i.priority,
      title: i.title,
      sender: i.sender,
      summary: i.summary || i.preview,
      updatedAt: i.updatedAt,
      followUpDue: isFollowUpDue(i, config, now),
      followUpOverdueHours: getFollowUpOverdueHours(i, config, now),
    }));

  const digestFingerprint = computeDigestFingerprint(items, todaysMeetings, config, now);
  const aiSummaryUpToDate = Boolean(
    cachedAiDigest && cachedAiDigest.summary && cachedAiDigest.fingerprint === digestFingerprint
  );

  return {
    generatedAt: now,
    dateKey: getLocalDateKey(new Date(now)),
    counts: {
      active: active.length,
      p0: p0.length,
      p1: p1.length,
      overdue: overdue.length,
      meetings: todaysMeetings.length,
    },
    topItems,
    meetings: todaysMeetings,
    aiSummary: cachedAiDigest,
    aiSummaryUpToDate,
    generating: isDigestGeneratingNow(),
  };
}

async function triggerScanOnTabs({ autoOpen = false } = {}) {
  const config = await loadProactiveConfig();
  if (!config.enabled) {
    return { disabled: true, tabsPinged: 0, foundTabs: 0, reconnected: 0, woken: 0, opened: [] };
  }

  const { teamsTabs, outlookTabs } = await findM365Tabs();
  const opened = [];

  if (autoOpen) {
    if (config.watchTeams && teamsTabs.length === 0) {
      const created = await chrome.tabs.create({ url: 'https://teams.cloud.microsoft/', active: false });
      if (created?.id && config.protectTabs) {
        chrome.tabs.update(created.id, { autoDiscardable: false }).catch(() => {});
      }
      opened.push('Teams');
    }
    if (config.watchOutlook && outlookTabs.length === 0) {
      const created = await chrome.tabs.create({ url: 'https://outlook.cloud.microsoft/mail/', active: false });
      if (created?.id && config.protectTabs) {
        chrome.tabs.update(created.id, { autoDiscardable: false }).catch(() => {});
      }
      opened.push('Outlook');
    }
  }

  const targets = [
    ...(config.watchTeams ? teamsTabs : []),
    ...(config.watchOutlook ? outlookTabs : []),
  ];

  let pinged = 0;
  let reconnected = 0;
  let woken = 0;
  for (const tab of targets) {
    if (!tab.id) continue;
    try {
      const out = await sendToM365Tab(tab, { type: 'M365_SCAN_NOW' });
      if (out.ok) {
        pinged++;
        if (out.reconnected) reconnected++;
      } else if (out.woken) {
        woken++;
      }
    } catch {
      // Tab may still be loading or on a sign-in redirect
    }
  }
  const cleanedStale = await cleanupStaleMeetingItems();
  return {
    disabled: false,
    tabsPinged: pinged,
    foundTabs: targets.length,
    reconnected,
    woken,
    opened,
    cleanedStale,
  };
}

async function focusAndSendToSourceTab(item, payload) {
  const { teamsTabs, outlookTabs } = await findM365Tabs();
  const tabs = item.source === 'teams' ? teamsTabs : outlookTabs;

  const isOutlookMailTab = (t) => (t.url || '').includes('/mail') && !(t.url || '').includes('/calendar');
  let targetTab =
    item.source === 'outlook'
      ? tabs.find((t) => t.id === item.tabId && isOutlookMailTab(t)) ||
        tabs.find(isOutlookMailTab) ||
        tabs.find((t) => t.id === item.tabId) ||
        tabs[0]
      : tabs.find((t) => t.id === item.tabId) || tabs[0];
  if (!targetTab) {
    const url =
      item.source === 'teams'
        ? 'https://teams.cloud.microsoft/'
        : 'https://outlook.cloud.microsoft/mail/';
    targetTab = await chrome.tabs.create({ url, active: true });
    return { ok: true, openedFreshTab: true, tabId: targetTab.id };
  }

  await chrome.tabs.update(targetTab.id, { active: true });
  if (targetTab.windowId) {
    await chrome.windows.update(targetTab.windowId, { focused: true }).catch(() => {});
  }

  try {
    const out = await sendToM365Tab(targetTab, payload);
    if (out.woken) return { ok: true, woken: true };
    return out.res || { ok: true };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

async function regenerateDraftForItem(itemId) {
  const item = await getTriageItem(itemId);
  if (!item) throw new Error('Item not found');
  const config = await loadProactiveConfig();
  if (config.llm.provider === 'none') {
    throw new Error('Configure an LLM provider (or Local Relay CLI) in Settings first.');
  }

  const recentMessages = (item.history || []).map((h) => ({ sender: h.sender, text: h.text }));
  const ruleResult = evaluateRules(item, config);
  const enriched = await enrichWithLlm({ ...item, recentMessages }, ruleResult, config);
  if (enriched.llmError) {
    await setMeta('lastLlmError', { message: enriched.llmError, at: Date.now() });
    throw new Error(enriched.llmError);
  }

  item.priority = enriched.priority;
  item.reason = enriched.reason;
  item.summary = enriched.summary;
  item.actionRequired = enriched.actionRequired;
  item.suggestedReply = enriched.suggestedReply;
  item.llmUsed = true;
  item.updatedAt = Date.now();
  await putTriageItem(item);
  await setMeta('lastLlmError', null);
  await updateBadge();
  broadcastInboxUpdated();
  return item;
}

// ---- Phase 2A: Zero-Playwright Extension Relay RPC Router ----

async function sendTabRpc(tab, method, params) {
  if (!tab?.id) {
    throw new Error(`No open tab available for ${method}`);
  }
  const out = await sendToM365Tab(tab, {
    type: 'M365_RPC_EXEC',
    method,
    params,
  });
  if (out.woken) {
    throw new Error(`Tab was sleeping and is waking up — try again in a moment.`);
  }
  const res = out.res;
  if (!res || !res.ok) {
    throw new Error(res?.error || `Tab RPC "${method}" failed`);
  }
  return res.data;
}

async function handleRelayRpc(method, params = {}) {
  const { teamsTabs, outlookTabs } = await findM365Tabs();

  if (method === 'm365_status') {
    return {
      teams: {
        authenticated: teamsTabs.length > 0,
        openTabs: teamsTabs.length,
        url: teamsTabs[0]?.url || null,
      },
      outlook: {
        authenticated: outlookTabs.length > 0,
        openTabs: outlookTabs.length,
        url: outlookTabs[0]?.url || null,
      },
      relay: getRelayState(),
    };
  }

  if (method.startsWith('teams_')) {
    const tab = teamsTabs.find((t) => t.active) || teamsTabs[0];
    if (!tab) {
      throw new Error('No open Microsoft Teams Web tab in Chrome');
    }
    return sendTabRpc(tab, method, params);
  }

  if (method === 'mail_draft_or_send') {
    const { to = [], cc = [], subject = '', body = '', confirmSend = false } = params;
    if (confirmSend) {
      throw new Error('confirmSend=true over Extension Relay is delegated to Playwright fallback for safety');
    }
    const qs = new URLSearchParams();
    if (Array.isArray(to) && to.length > 0) qs.set('to', to.join(','));
    if (Array.isArray(cc) && cc.length > 0) qs.set('cc', cc.join(','));
    if (subject) qs.set('subject', subject);
    if (body) qs.set('body', body);
    const composeUrl = `https://outlook.cloud.microsoft/mail/deeplink/compose?${qs.toString()}`;
    await chrome.tabs.create({ url: composeUrl, active: true });
    return {
      status: 'draft_ready',
      sent: false,
      to,
      cc,
      subject,
      composeUrl,
      note: 'Opened Outlook compose draft in Chrome (not sent). Review and click Send manually.',
    };
  }

  if (method.startsWith('mail_')) {
    const mailTab =
      outlookTabs.find((t) => (t.url || '').includes('/mail')) || outlookTabs[0];
    if (!mailTab) {
      throw new Error('No open Outlook Web Mail tab in Chrome');
    }
    return sendTabRpc(mailTab, method, params);
  }

  if (method === 'calendar_create_event') {
    const {
      title,
      startIso,
      endIso,
      attendees = [],
      location = '',
      body = '',
      confirmSave = false,
    } = params;
    if (confirmSave) {
      throw new Error('confirmSave=true over Extension Relay is delegated to Playwright fallback for safety');
    }
    const qs = new URLSearchParams();
    qs.set('rru', 'addevent');
    if (title) qs.set('subject', title);
    if (startIso) qs.set('startdt', startIso);
    if (endIso) qs.set('enddt', endIso);
    if (body) qs.set('body', body);
    if (location) qs.set('location', location);
    if (Array.isArray(attendees) && attendees.length > 0) qs.set('to', attendees.join(','));
    const composeUrl = `https://outlook.cloud.microsoft/calendar/deeplink/compose?${qs.toString()}`;
    await chrome.tabs.create({ url: composeUrl, active: true });
    return {
      status: 'draft_ready',
      saved: false,
      title,
      startIso,
      endIso,
      attendees,
      composeUrl,
      note: 'Opened Outlook Calendar event draft in Chrome (not saved).',
    };
  }

  if (method === 'calendar_list_events') {
    const calTab = outlookTabs.find((t) => (t.url || '').includes('/calendar'));
    if (calTab) {
      return sendTabRpc(calTab, method, params);
    }
    // Fall back to fresh cached calendar snapshot (< 30 mins old) if available
    const snap = await getMeta('calendarSnapshot', null);
    if (snap && Array.isArray(snap.events) && snap.events.length > 0 && Date.now() - snap.capturedAt < 30 * 60 * 1000) {
      const limit = Number(params.limit || 25);
      return {
        view: params.view || 'cached',
        url: snap.url || 'https://outlook.cloud.microsoft/calendar/',
        cachedAt: new Date(snap.capturedAt).toISOString(),
        count: Math.min(snap.events.length, limit),
        events: snap.events.slice(0, limit),
      };
    }
    throw new Error('No open Outlook Calendar tab in Chrome (falling back to Playwright)');
  }

  if (method === 'm365_debug_dom') {
    const rawTarget = String(params.target || 'teams').toLowerCase();
    const isOutlook = rawTarget === 'outlook' || rawTarget === 'mail' || rawTarget === 'calendar';
    let tab = teamsTabs[0];
    if (isOutlook) {
      if (rawTarget === 'calendar') {
        tab = outlookTabs.find((t) => (t.url || '').includes('/calendar')) || outlookTabs[0];
      } else {
        tab = outlookTabs.find((t) => (t.url || '').includes('/mail') && !(t.url || '').includes('/calendar')) || outlookTabs[0];
      }
    }
    if (!tab) throw new Error(`No open ${rawTarget} tab in Chrome`);
    return sendTabRpc(tab, method, params);
  }

  throw new Error(`Unknown RPC method: ${method}`);
}

async function ensureRelaySynced(configOverride) {
  const config = configOverride || (await loadProactiveConfig());
  const manifest = chrome.runtime.getManifest();
  syncRelayConnection(config.relay, {
    getStatus: async () => {
      const { teamsTabs, outlookTabs } = await findM365Tabs();
      return {
        version: manifest.version,
        teamsOpen: teamsTabs.length > 0,
        outlookOpen: outlookTabs.length > 0,
      };
    },
    onRpcRequest: handleRelayRpc,
    onStateChange: () => {
      broadcastInboxUpdated();
    },
  });
}

function enrichItemComputedFields(item, config, now = Date.now()) {
  const overdueHours = getFollowUpOverdueHours(item, config, now);
  return {
    ...item,
    followUpDue: overdueHours > 0,
    followUpOverdueHours: overdueHours,
  };
}


const NATIVE_HOST_NAME = 'com.m365lite.relay_manager';

function extractPortFromWsUrl(wsUrl) {
  try {
    const u = new URL(wsUrl || 'ws://127.0.0.1:3865/ws');
    const port = Number(u.port || 3865);
    return Number.isInteger(port) && port > 1024 && port < 65535 ? port : 3865;
  } catch {
    return 3865;
  }
}

async function handleRelayControl(action, extra = {}) {
  const config = await loadProactiveConfig();
  const port = extractPortFromWsUrl(extra.url || config.relay?.url);
  const extensionId = chrome.runtime.id;

  const tryNative = () =>
    new Promise((resolve, reject) => {
      if (!chrome.runtime?.sendNativeMessage) {
        reject(new Error('Native messaging unavailable'));
        return;
      }
      chrome.runtime.sendNativeMessage(
        NATIVE_HOST_NAME,
        { action, port, lines: extra.lines },
        (response) => {
          const lastErr = chrome.runtime.lastError;
          if (lastErr) {
            reject(new Error(lastErr.message || 'Native host error'));
            return;
          }
          resolve(response || { ok: false, error: 'Empty native host response' });
        }
      );
    });

  try {
    const res = await tryNative();
    if (action === 'start' || action === 'restart') {
      await ensureRelaySynced(config);
    }
    return { ...res, nativeHostAvailable: true, extensionId };
  } catch (err) {
    // Graceful fallback when Native Messaging Host has not been installed yet
    const nativeErr = err instanceof Error ? err.message : String(err);
    const health = await probeRelayHealth(config.relay?.url);

    if (action === 'status') {
      return {
        ok: true,
        nativeHostAvailable: false,
        nativeError: nativeErr,
        extensionId,
        running: Boolean(health?.ok),
        port,
        autostart: false,
        extensionConnected: Boolean(health?.extensionConnected),
        installedClis: Array.isArray(health?.installedClis) ? health.installedClis : [],
      };
    }

    if (action === 'stop' && health?.ok) {
      try {
        const relayToken = await getRelayToken();
        await fetch(`http://127.0.0.1:${port}/control/shutdown`, {
          method: 'POST',
          headers: { Authorization: `Bearer ${relayToken || ''}` },
          signal: AbortSignal.timeout(2000),
        });
      } catch {
        // Expected when socket closes during shutdown
      }
      return {
        ok: true,
        stopped: true,
        running: false,
        nativeHostAvailable: false,
        extensionId,
        installedClis: Array.isArray(health?.installedClis) ? health.installedClis : [],
      };
    }

    return {
      ok: false,
      nativeHostAvailable: false,
      extensionId,
      running: Boolean(health?.ok),
      error: 'Install the 1-Click Relay Helper first to Start / Restart / Auto-Start from Chrome.',
      nativeError: nativeErr,
    };
  }
}

async function refineDraftForItem(itemId, instruction) {
  const item = await getTriageItem(itemId);
  if (!item) throw new Error('Item not found');
  const config = await loadProactiveConfig();
  const nextReply = await refineDraft(item, instruction, config);
  item.suggestedReply = nextReply;
  item.updatedAt = Date.now();
  await putTriageItem(item);
  await setMeta('lastLlmError', null);
  broadcastInboxUpdated();
  return item;
}


// ---- Phase 4 (Round 1): Chat Threads, Full Context & Notes ----

async function ensureGeneralThread() {
  let general = await getChatThread('general');
  if (!general) {
    const legacy = await getMeta('chatHistory', []);
    const migratedMsgs = Array.isArray(legacy) ? legacy.slice(-40) : [];
    const now = Date.now();
    general = {
      id: 'general',
      title: 'General Inbox',
      kind: 'general',
      itemId: null,
      messages: migratedMsgs,
      createdAt: now,
      updatedAt: migratedMsgs.length > 0 ? migratedMsgs[migratedMsgs.length - 1].at || now : now,
    };
    await putChatThread(general);
    if (migratedMsgs.length > 0) {
      await setMeta('chatHistory', []);
    }
  }
  return general;
}

async function listChatThreadsWithMigration() {
  await ensureGeneralThread();
  return getAllChatThreads();
}

async function getOrCreateItemThread(itemId) {
  const item = await getTriageItem(itemId);
  if (!item) throw new Error('Item not found');
  const threadId = `item:${item.id}`;
  let thread = await getChatThread(threadId);
  const now = Date.now();
  if (!thread) {
    thread = {
      id: threadId,
      title: item.title || item.sender || 'Item Chat',
      kind: 'item',
      itemId: item.id,
      source: item.source,
      messages: [],
      createdAt: now,
      updatedAt: now,
    };
    await putChatThread(thread);
  } else if (thread.title !== item.title && item.title) {
    thread.title = item.title;
    await putChatThread(thread);
  }
  return thread;
}

async function createTopicThread(title = 'New Thread', itemId = null) {
  const now = Date.now();
  const thread = {
    id: `topic:${now}`,
    title: String(title || 'New Thread').trim().slice(0, 80) || 'New Thread',
    kind: 'topic',
    itemId: itemId || null,
    messages: [],
    createdAt: now,
    updatedAt: now,
  };
  await putChatThread(thread);
  return thread;
}

async function fetchFullContextForItem(itemId) {
  const item = await getTriageItem(itemId);
  if (!item) throw new Error('Item not found');

  const { teamsTabs, outlookTabs } = await findM365Tabs();
  let formatted = '';
  let messageCount = 0;

  if (item.source === 'teams') {
    const tab = teamsTabs.find((t) => t.id === item.tabId) || teamsTabs.find((t) => t.active) || teamsTabs[0];
    if (!tab) throw new Error('Open Microsoft Teams Web tab first to read full chat.');
    const data = await sendTabRpc(tab, 'teams_read_chat', {
      chatName: item.title || item.roomId,
      limit: 18,
    });
    const msgs = Array.isArray(data?.messages) ? data.messages : [];
    messageCount = msgs.length;
    if (msgs.length === 0) {
      throw new Error('No messages visible in Teams chat pane yet.');
    }
    formatted = msgs
      .map((m) => `[${m.timestamp || ''}] ${m.sender || 'Unknown'}: ${m.text || ''}`.trim())
      .join('\n')
      .slice(0, 6000);
  } else {
    const isMailTab = (t) => (t.url || '').includes('/mail') && !(t.url || '').includes('/calendar');
    const tab =
      outlookTabs.find((t) => t.id === item.tabId && isMailTab(t)) ||
      outlookTabs.find(isMailTab) ||
      outlookTabs.find((t) => t.id === item.tabId) ||
      outlookTabs[0];
    if (!tab) throw new Error('Open Outlook Mail tab first to read full email.');
    const data = await sendTabRpc(tab, 'mail_read_email', {
      convId: item.convId || undefined,
      query: item.title || item.sender || undefined,
      strict: true,
    });
    const body = String(data?.body || '').trim();
    if (!body) throw new Error('Could not read email body from Outlook tab.');
    const subj = data?.subject ? `Subject: ${data.subject}\n` : '';
    formatted = `${subj}${body}`.slice(0, 6000);
    messageCount = 1;
  }

  item.fullContext = formatted;
  item.fullContextAt = Date.now();
  await putTriageItem(item);
  broadcastInboxUpdated();
  return {
    ok: true,
    item,
    fullContext: formatted,
    charCount: formatted.length,
    messageCount,
  };
}

async function addNoteEntry(itemId, text, source = 'user') {
  const clean = String(text || '').trim().slice(0, 1200);
  if (!clean) throw new Error('Note text is empty');
  const note = {
    id: `n-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    text: clean,
    source,
    createdAt: Date.now(),
  };

  if (itemId) {
    const item = await getTriageItem(itemId);
    if (!item) throw new Error('Item not found');
    const notes = Array.isArray(item.notes) ? item.notes.slice(-19) : [];
    notes.push(note);
    item.notes = notes;
    await putTriageItem(item);
    broadcastInboxUpdated();
    return { ok: true, note, notes, itemId };
  }

  const prev = await getMeta('generalNotes', []);
  const notes = Array.isArray(prev) ? prev.slice(-29) : [];
  notes.push(note);
  await setMeta('generalNotes', notes);
  broadcastInboxUpdated();
  return { ok: true, note, notes, itemId: null };
}

async function deleteNoteEntry(itemId, noteId) {
  if (!noteId) throw new Error('noteId is required');
  if (itemId) {
    const item = await getTriageItem(itemId);
    if (!item) throw new Error('Item not found');
    item.notes = (Array.isArray(item.notes) ? item.notes : []).filter((n) => n.id !== noteId);
    await putTriageItem(item);
    broadcastInboxUpdated();
    return { ok: true, notes: item.notes, itemId };
  }

  const prev = await getMeta('generalNotes', []);
  const notes = (Array.isArray(prev) ? prev : []).filter((n) => n.id !== noteId);
  await setMeta('generalNotes', notes);
  broadcastInboxUpdated();
  return { ok: true, notes, itemId: null };
}

async function getAgentStatus() {
  const [config, tabs, lastScanAt, lastLlmError, items, meetings] = await Promise.all([
    loadProactiveConfig(),
    findM365Tabs(),
    getMeta('lastScanAt', null),
    getMeta('lastLlmError', null),
    getAllTriageItems(),
    getStoredMeetings(),
  ]);

  const now = Date.now();
  const active = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
  const activeMeeting = config.meetingAwareDnd ? findActiveMeeting(meetings, new Date(now)) : null;

  return {
    enabled: config.enabled,
    provider: config.llm.provider,
    model: config.llm.model,
    quietHoursActive: isQuietHoursNow(config.quietHours),
    activeMeeting: activeMeeting
      ? { id: activeMeeting.id, title: activeMeeting.title, timeLabel: activeMeeting.timeLabel }
      : null,
    relay: getRelayState(),
    teamsOpen: tabs.teamsTabs.length > 0,
    outlookOpen: tabs.outlookTabs.length > 0,
    lastScanAt,
    lastLlmError,
    counts: {
      p0: active.filter((i) => i.priority === 'P0').length,
      p1: active.filter((i) => i.priority === 'P1').length,
      p2: active.filter((i) => i.priority === 'P2').length,
      followUps: active.filter((i) => isFollowUpDue(i, config, now)).length,
      snoozed: items.filter((i) => i.status === 'snoozed').length,
      done: items.filter((i) => i.status === 'done').length,
    },
  };
}

// Lifecycle listeners
chrome.runtime.onInstalled.addListener(async () => {
  await ensureAlarms();
  await repairIconGlyphItems().catch((err) => console.warn('[M365] glyph repair failed', err));
  await cleanupStaleMeetingItems();
  await protectOpenTabs();
  await ensureRelaySynced();
  await updateBadge();
});

chrome.runtime.onStartup.addListener(async () => {
  await ensureAlarms();
  await repairIconGlyphItems().catch((err) => console.warn('[M365] glyph repair failed', err));
  await cleanupStaleMeetingItems();
  await protectOpenTabs();
  await ensureRelaySynced();
  await updateBadge();
});

chrome.tabs.onUpdated.addListener(async (tabId, changeInfo, tab) => {
  if (changeInfo.status !== 'complete' || !tab.url) return;
  const isM365 =
    tab.url.includes('teams.cloud.microsoft') ||
    tab.url.includes('teams.microsoft.com') ||
    tab.url.includes('outlook.cloud.microsoft') ||
    tab.url.includes('outlook.office.com') ||
    tab.url.includes('outlook.office365.com') ||
    tab.url.includes('outlook.live.com');

  if (!isM365) return;
  const config = await loadProactiveConfig();
  if (config.protectTabs) {
    chrome.tabs.update(tabId, { autoDiscardable: false }).catch(() => {});
  }
});

chrome.alarms.onAlarm.addListener(async (alarm) => {
  if (alarm.name === HEARTBEAT_ALARM) {
    const config = await loadProactiveConfig();
    await ensureRelaySynced(config);
    await wakeSnoozedItems();
    await protectOpenTabs();
    await checkMeetingTransitions(config);
    await checkOverdueFollowUps(config);
    await checkScheduledDigest(config);
    await triggerScanOnTabs();
  } else if (alarm.name === PRUNE_ALARM) {
    await pruneSeenEvents();
  }
});

chrome.notifications.onClicked.addListener(async (notifId) => {
  chrome.notifications.clear(notifId);
  if (notifId.startsWith('m365-item::')) {
    const itemId = notifId.slice('m365-item::'.length);
    const item = await getTriageItem(itemId);
    if (item) {
      await focusAndSendToSourceTab(item, { type: 'M365_OPEN_ITEM', item });
    }
    return;
  }

  // Follow-up summary, Post-Meeting catch-up, or Digest notification -> focus last window
  const { teamsTabs, outlookTabs } = await findM365Tabs();
  const tab = teamsTabs[0] || outlookTabs[0];
  if (tab?.windowId) {
    await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
    chrome.sidePanel.open({ windowId: tab.windowId }).catch(() => {});
  }
});

chrome.notifications.onButtonClicked.addListener(async (notifId, btnIdx) => {
  if (!notifId.startsWith('m365-item::')) return;
  const itemId = notifId.slice('m365-item::'.length);
  const item = await getTriageItem(itemId);
  chrome.notifications.clear(notifId);
  if (!item) return;

  if (btnIdx === 0) {
    await focusAndSendToSourceTab(item, { type: 'M365_OPEN_ITEM', item });
  } else if (btnIdx === 1) {
    item.status = 'snoozed';
    item.snoozeUntil = Date.now() + 60 * 60 * 1000;
    await putTriageItem(item);
    await updateBadge();
    broadcastInboxUpdated();
  }
});

// Unified message router (Content Script + Side Panel + Popup)
chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || typeof msg !== 'object') return false;

  const handle = async () => {
    switch (msg.type) {
      case 'M365_OBSERVER_EVENTS':
        return processObserverEvents(msg.events, sender.tab, {
          isBaseline: Boolean(msg.isBaseline),
        });

      case 'M365_CALENDAR_SNAPSHOT': {
        if (Array.isArray(msg.events)) {
          await setMeta('calendarSnapshot', {
            events: msg.events,
            capturedAt: msg.capturedAt || Date.now(),
            url: msg.url || '',
          });
          const config = await loadProactiveConfig();
          await checkMeetingTransitions(config);
          broadcastInboxUpdated();
        }
        return { ok: true };
      }

      case 'M365_OPEN_SIDEPANEL': {
        const winId = msg.windowId || sender?.tab?.windowId;
        if (winId) {
          await chrome.sidePanel.open({ windowId: winId });
        }
        return { ok: true };
      }

      case 'M365_GET_INBOX': {
        const [rawItems, status, config, digest] = await Promise.all([
          getAllTriageItems(),
          getAgentStatus(),
          loadProactiveConfig(),
          buildDigestPayload(),
        ]);
        const now = Date.now();
        const items = rawItems.map((i) => enrichItemComputedFields(i, config, now));
        return { items, status, config, digest };
      }

      case 'M365_GET_STATUS':
        return getAgentStatus();

      case 'M365_GET_DIGEST':
        return buildDigestPayload();

      case 'M365_GENERATE_DIGEST_AI': {
        await cleanupStaleMeetingItems();
        const [config, items, meetings, cachedAiDigest] = await Promise.all([
          loadProactiveConfig(),
          getAllTriageItems(),
          getStoredMeetings(),
          getMeta('lastAiDigest', null),
        ]);
        const now = Date.now();
        const todaysMeetings = getTodaysMeetings(meetings, new Date(now));
        const fingerprint = computeDigestFingerprint(items, todaysMeetings, config, now);

        if (!msg.force && cachedAiDigest && cachedAiDigest.summary && cachedAiDigest.fingerprint === fingerprint) {
          return { ...cachedAiDigest, ok: true, cached: true };
        }

        if (isDigestGeneratingNow()) {
          return { ok: true, inProgress: true };
        }

        digestGenerating = true;
        digestGeneratingStartedAt = Date.now();
        broadcastInboxUpdated();
        try {
          const aiSummary = await generateDigestSummary(items, todaysMeetings, config);
          aiSummary.fingerprint = fingerprint;
          await setMeta('lastAiDigest', aiSummary);
          await setMeta('lastLlmError', null);
          return { ...aiSummary, cached: false };
        } finally {
          digestGenerating = false;
          digestGeneratingStartedAt = 0;
          broadcastInboxUpdated();
        }
      }

      case 'M365_PROBE_RELAY':
        return probeRelayHealth(msg.url);

      case 'M365_SAVE_PROACTIVE_CONFIG': {
        const saved = await saveProactiveConfig(msg.config);
        await setMeta('lastLlmError', null);
        await protectOpenTabs();
        await ensureRelaySynced(saved);
        await updateBadge();
        broadcastInboxUpdated();
        return { ok: true, config: saved };
      }

      case 'M365_TEST_LLM': {
        const res = await testLlmConnection(msg.llm);
        if (res && res.ok) {
          await setMeta('lastLlmError', null);
          broadcastInboxUpdated();
        }
        return res;
      }

      case 'M365_DISMISS_LLM_ERROR': {
        await setMeta('lastLlmError', null);
        broadcastInboxUpdated();
        return { ok: true };
      }

      case 'M365_TRIGGER_SCAN': {
        const res = await triggerScanOnTabs({ autoOpen: Boolean(msg.autoOpen) });
        return { ok: true, ...res };
      }

      case 'M365_OPEN_TRIAGE_ITEM': {
        const item = await getTriageItem(msg.id);
        if (!item) return { ok: false, error: 'Item not found' };
        return focusAndSendToSourceTab(item, { type: 'M365_OPEN_ITEM', item });
      }

      case 'M365_INSERT_DRAFT': {
        const item = await getTriageItem(msg.id);
        if (!item) return { ok: false, error: 'Item not found' };
        const text = String(msg.text || item.suggestedReply || '').trim();
        if (!text) return { ok: false, error: 'Draft text is empty' };
        item.suggestedReply = text;
        item.repliedAt = Date.now();
        await putTriageItem(item);
        broadcastInboxUpdated();
        return focusAndSendToSourceTab(item, {
          type: 'M365_INSERT_DRAFT_IN_PAGE',
          item,
          text,
        });
      }

      case 'M365_REGENERATE_DRAFT': {
        const updated = await regenerateDraftForItem(msg.id);
        return { ok: true, item: updated };
      }

      case 'M365_UPDATE_ITEM_STATUS': {
        const item = await getTriageItem(msg.id);
        if (!item) return { ok: false, error: 'Item not found' };
        item.status = msg.status;
        item.snoozeUntil = msg.snoozeMinutes
          ? Date.now() + Number(msg.snoozeMinutes) * 60 * 1000
          : null;
        if (msg.status === 'done') {
          item.repliedAt = Date.now();
          item.missedDuringMeeting = null;
        } else if (msg.status === 'active') {
          item.repliedAt = null;
        }
        item.updatedAt = Date.now();
        await putTriageItem(item);
        await updateBadge();
        broadcastInboxUpdated();
        return { ok: true, item };
      }

      case 'M365_MUTE_ROOM': {
        const item = await getTriageItem(msg.id);
        if (!item) return { ok: false, error: 'Item not found' };
        const config = await loadProactiveConfig();
        const label = item.title || item.sender;
        if (label && !config.mutedRooms.some((r) => r.toLowerCase() === label.toLowerCase())) {
          await saveProactiveConfig({ mutedRooms: [...config.mutedRooms, label] });
        }
        item.status = 'muted';
        item.priority = 'noise';
        await putTriageItem(item);
        await updateBadge();
        broadcastInboxUpdated();
        return { ok: true };
      }

      case 'M365_DELETE_ITEM': {
        await deleteTriageItem(msg.id);
        await updateBadge();
        broadcastInboxUpdated();
        return { ok: true };
      }

      case 'M365_CLEAR_DONE': {
        const removed = await clearItemsByStatus('done');
        await updateBadge();
        broadcastInboxUpdated();
        return { ok: true, removed };
      }

      case 'M365_REFINE_DRAFT': {
        const updated = await refineDraftForItem(msg.id, String(msg.instruction || 'Make it concise'));
        return { ok: true, item: updated };
      }

      case 'M365_CHAT_LIST_THREADS':
      case 'M365_CHAT_HISTORY': {
        const [threads, generalNotes] = await Promise.all([
          listChatThreadsWithMigration(),
          getMeta('generalNotes', []),
        ]);
        const general = threads.find((t) => t.id === 'general') || threads[0];
        return {
          ok: true,
          threads,
          generalNotes: Array.isArray(generalNotes) ? generalNotes : [],
          messages: general?.messages || [],
        };
      }

      case 'M365_CHAT_OPEN_ITEM_THREAD': {
        const thread = await getOrCreateItemThread(msg.itemId);
        const threads = await listChatThreadsWithMigration();
        return { ok: true, thread, threads };
      }

      case 'M365_CHAT_CREATE_THREAD': {
        const thread = await createTopicThread(msg.title, msg.itemId || null);
        const threads = await listChatThreadsWithMigration();
        return { ok: true, thread, threads };
      }

      case 'M365_CHAT_SET_THREAD_FOCUS': {
        const threadId = msg.threadId || 'general';
        let thread = await getChatThread(threadId);
        if (!thread) thread = await ensureGeneralThread();
        thread.itemId = msg.itemId || null;
        thread.updatedAt = Date.now();
        await putChatThread(thread);
        const threads = await listChatThreadsWithMigration();
        return { ok: true, thread, threads };
      }

      case 'M365_CHAT_CLEAR_THREAD':
      case 'M365_CHAT_CLEAR': {
        const threadId = msg.threadId || 'general';
        let thread = await getChatThread(threadId);
        if (!thread) thread = await ensureGeneralThread();
        thread.messages = [];
        thread.updatedAt = Date.now();
        await putChatThread(thread);
        const threads = await listChatThreadsWithMigration();
        return { ok: true, thread, threads, messages: [] };
      }

      case 'M365_CHAT_DELETE_THREAD': {
        const threadId = msg.threadId;
        if (!threadId || threadId === 'general') {
          const general = await ensureGeneralThread();
          general.messages = [];
          general.updatedAt = Date.now();
          await putChatThread(general);
        } else {
          await deleteChatThread(threadId);
        }
        const threads = await listChatThreadsWithMigration();
        return { ok: true, threads };
      }

      case 'M365_CHAT_ASK': {
        const prompt = String(msg.prompt || '').trim();
        if (!prompt) return { ok: false, error: 'Prompt is empty' };

        const threadId = msg.threadId || 'general';
        let thread = await getChatThread(threadId);
        if (!thread) {
          thread = threadId.startsWith('item:') && msg.pinnedItemId
            ? await getOrCreateItemThread(msg.pinnedItemId)
            : await ensureGeneralThread();
        }

        const effectiveItemId = msg.pinnedItemId !== undefined ? msg.pinnedItemId : thread.itemId;
        const [config, items, meetings, generalNotes, pinnedItem] = await Promise.all([
          loadProactiveConfig(),
          getAllTriageItems(),
          getStoredMeetings(),
          getMeta('generalNotes', []),
          effectiveItemId ? getTriageItem(effectiveItemId) : Promise.resolve(null),
        ]);

        const history = Array.isArray(thread.messages) ? thread.messages.slice(-38) : [];
        const replyTo =
          msg.replyTo && msg.replyTo.text
            ? {
                id: msg.replyTo.id || null,
                role: msg.replyTo.role || 'assistant',
                text: String(msg.replyTo.text).slice(0, 600),
              }
            : null;

        const userMsg = {
          id: `u-${Date.now()}`,
          role: 'user',
          text: prompt,
          pinnedItemId: pinnedItem?.id || null,
          pinnedSource: pinnedItem?.source || null,
          pinnedTitle: pinnedItem?.title || null,
          pinnedSender: pinnedItem?.sender || null,
          quoteId: replyTo?.id || null,
          quoteText: replyTo?.text ? replyTo.text.slice(0, 180) : null,
          at: Date.now(),
        };

        const res = await askAgent({
          prompt,
          history,
          items,
          meetings: getTodaysMeetings(meetings),
          pinnedItem,
          fullContext: pinnedItem?.fullContext || '',
          replyTo,
          generalNotes: Array.isArray(generalNotes) ? generalNotes : [],
          config,
        });

        const assistantMsg = {
          id: `a-${Date.now()}`,
          role: 'assistant',
          text: res.reply,
          suggestedDraft: res.suggestedDraft || '',
          targetItemId: res.targetItemId || pinnedItem?.id || null,
          targetSource: res.targetItemSource || pinnedItem?.source || null,
          targetTitle: res.targetItemTitle || pinnedItem?.title || null,
          targetSender: res.targetItemSender || pinnedItem?.sender || null,
          provider: res.provider,
          model: res.model,
          at: Date.now(),
        };

        thread.messages = [...history, userMsg, assistantMsg].slice(-40);
        thread.updatedAt = Date.now();
        if (thread.kind === 'topic' && (!thread.title || thread.title === 'New Thread')) {
          thread.title = prompt.slice(0, 42);
        }
        await putChatThread(thread);
        await setMeta('lastLlmError', null);
        const threads = await listChatThreadsWithMigration();
        return { ok: true, thread, threads, message: assistantMsg, messages: thread.messages };
      }

      case 'M365_FETCH_ITEM_CONTEXT':
        return fetchFullContextForItem(msg.id);

      case 'M365_ADD_NOTE':
        return addNoteEntry(msg.itemId || null, msg.text, msg.source || 'user');

      case 'M365_DELETE_NOTE':
        return deleteNoteEntry(msg.itemId || null, msg.noteId);

      case 'M365_RELAY_CONTROL':
        return handleRelayControl(msg.action || 'status', {
          url: msg.url,
          lines: msg.lines,
        });

      default:
        return null;
    }
  };

  handle()
    .then((result) => {
      if (result !== null) sendResponse(result);
    })
    .catch((err) => {
      sendResponse({ ok: false, error: err instanceof Error ? err.message : String(err) });
    });

  return true;
});

ensureAlarms();
ensureRelaySynced();
