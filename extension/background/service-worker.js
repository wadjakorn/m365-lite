import {
  getAllTriageItems,
  getTriageItem,
  putTriageItem,
  deleteTriageItem,
  clearItemsByStatus,
  hasSeenEvent,
  markSeenEvent,
  pruneSeenEvents,
  getMeta,
  setMeta,
} from './db.js';
import {
  loadProactiveConfig,
  saveProactiveConfig,
  makeFingerprint,
  isQuietHoursNow,
  evaluateRules,
} from './rules.js';
import { enrichWithLlm, testLlmConnection } from './llm.js';

const HEARTBEAT_ALARM = 'm365-proactive-heartbeat';
const PRUNE_ALARM = 'm365-proactive-prune';
const NOTIFY_COOLDOWN_MS = 2 * 60 * 1000;
const TEAMS_URL_PATTERNS = ['https://teams.cloud.microsoft/*', 'https://teams.microsoft.com/*'];
const OUTLOOK_URL_PATTERNS = [
  'https://outlook.cloud.microsoft/*',
  'https://outlook.office.com/*',
  'https://outlook.office365.com/*',
  'https://outlook.live.com/*',
];

const PRIORITY_RANK = { P0: 3, P1: 2, P2: 1, noise: 0 };

async function ensureAlarms() {
  const existingHeartbeat = await chrome.alarms.get(HEARTBEAT_ALARM);
  if (!existingHeartbeat) {
    chrome.alarms.create(HEARTBEAT_ALARM, { periodInMinutes: 1 });
  }
  const existingPrune = await chrome.alarms.get(PRUNE_ALARM);
  if (!existingPrune) {
    chrome.alarms.create(PRUNE_ALARM, { periodInMinutes: 360 });
  }
}

async function findM365Tabs() {
  const [teamsTabs, outlookTabs] = await Promise.all([
    chrome.tabs.query({ url: TEAMS_URL_PATTERNS }),
    chrome.tabs.query({ url: OUTLOOK_URL_PATTERNS }),
  ]);
  return { teamsTabs, outlookTabs };
}

async function protectOpenTabs() {
  const config = await loadProactiveConfig();
  if (!config.protectTabs) return;
  const { teamsTabs, outlookTabs } = await findM365Tabs();
  for (const tab of [...teamsTabs, ...outlookTabs]) {
    if (tab.id && tab.autoDiscardable !== false) {
      chrome.tabs.update(tab.id, { autoDiscardable: false }).catch(() => {});
    }
  }
}

async function updateBadge() {
  const config = await loadProactiveConfig();
  if (!config.enabled) {
    await chrome.action.setBadgeText({ text: '' });
    return;
  }

  const items = await getAllTriageItems();
  const active = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
  const p0Count = active.filter((i) => i.priority === 'P0').length;
  const actionableCount = active.filter((i) => i.priority === 'P0' || i.priority === 'P1').length;

  if (p0Count > 0) {
    await chrome.action.setBadgeBackgroundColor({ color: '#ef4444' });
    await chrome.action.setBadgeText({ text: String(p0Count > 99 ? '99+' : p0Count) });
  } else if (actionableCount > 0) {
    await chrome.action.setBadgeBackgroundColor({ color: '#6366f1' });
    await chrome.action.setBadgeText({ text: String(actionableCount > 99 ? '99+' : actionableCount) });
  } else {
    await chrome.action.setBadgeText({ text: '' });
  }
}

function broadcastInboxUpdated() {
  chrome.runtime.sendMessage({ type: 'M365_INBOX_UPDATED' }).catch(() => {
    // No side panel open — expected
  });
}

async function maybeNotify(item, config, isEscalated, isBaseline) {
  if (isBaseline) return;
  if (!config.enabled) return;
  if (item.status !== 'active') return;

  const wantsNotify =
    (item.priority === 'P0' && config.notifyP0) ||
    (item.priority === 'P1' && config.notifyP1);
  if (!wantsNotify) return;

  if (isQuietHoursNow(config.quietHours)) {
    const canBreak = item.priority === 'P0' && item.isVip && config.quietHours.allowVipBreakthrough;
    if (!canBreak) return;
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

    // Only ingest unread items unless already tracked
    const itemId = `${event.source}:${event.roomId}`;
    const existing = await getTriageItem(itemId);

    // If item was previously active/unread and is now marked read in Teams/Outlook, auto-resolve if preview unchanged
    if (!event.unread) {
      if (existing && existing.status === 'active' && existing.preview === event.preview) {
        existing.unread = false;
        await putTriageItem(existing);
      }
      continue;
    }

    const fp = makeFingerprint(event);
    const alreadySeen = await hasSeenEvent(fp);
    if (alreadySeen) continue;

    await markSeenEvent(fp);

    const ruleResult = evaluateRules(event, config);

    // Skip LLM for muted/noise or baseline flood beyond cap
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

    // If snoozed and not escalated to P0, keep snoozed; otherwise resurface as active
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
      unread: true,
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
      createdAt: existing?.createdAt || now,
      updatedAt: now,
      lastNotifiedAt: existing?.lastNotifiedAt || 0,
    };

    await putTriageItem(item);
    await maybeNotify(item, config, isEscalated, isBaseline);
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

async function triggerScanOnTabs() {
  const config = await loadProactiveConfig();
  if (!config.enabled) return { tabsPinged: 0 };

  const { teamsTabs, outlookTabs } = await findM365Tabs();
  const targets = [
    ...(config.watchTeams ? teamsTabs : []),
    ...(config.watchOutlook ? outlookTabs : []),
  ];

  let pinged = 0;
  for (const tab of targets) {
    if (!tab.id) continue;
    try {
      await chrome.tabs.sendMessage(tab.id, { type: 'M365_SCAN_NOW' });
      pinged++;
    } catch {
      // Content script might not be ready on newly loading tab
    }
  }
  return { tabsPinged: pinged };
}

async function focusAndSendToSourceTab(item, payload) {
  const patterns = item.source === 'teams' ? TEAMS_URL_PATTERNS : OUTLOOK_URL_PATTERNS;
  const tabs = await chrome.tabs.query({ url: patterns });

  let targetTab = tabs.find((t) => t.id === item.tabId) || tabs[0];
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
    const res = await chrome.tabs.sendMessage(targetTab.id, payload);
    return res || { ok: true };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

async function regenerateDraftForItem(itemId) {
  const item = await getTriageItem(itemId);
  if (!item) throw new Error('Item not found');
  const config = await loadProactiveConfig();
  if (config.llm.provider === 'none') {
    throw new Error('Configure an LLM provider in Settings first to generate drafts.');
  }

  // Try fetching fresh thread context passively if tab is open on this room
  let recentMessages = (item.history || []).map((h) => ({ sender: h.sender, text: h.text }));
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

async function getAgentStatus() {
  const [config, tabs, lastScanAt, lastLlmError, items] = await Promise.all([
    loadProactiveConfig(),
    findM365Tabs(),
    getMeta('lastScanAt', null),
    getMeta('lastLlmError', null),
    getAllTriageItems(),
  ]);

  const active = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
  return {
    enabled: config.enabled,
    provider: config.llm.provider,
    model: config.llm.model,
    quietHoursActive: isQuietHoursNow(config.quietHours),
    teamsOpen: tabs.teamsTabs.length > 0,
    outlookOpen: tabs.outlookTabs.length > 0,
    lastScanAt,
    lastLlmError,
    counts: {
      p0: active.filter((i) => i.priority === 'P0').length,
      p1: active.filter((i) => i.priority === 'P1').length,
      p2: active.filter((i) => i.priority === 'P2').length,
      snoozed: items.filter((i) => i.status === 'snoozed').length,
      done: items.filter((i) => i.status === 'done').length,
    },
  };
}

// Lifecycle listeners
chrome.runtime.onInstalled.addListener(async () => {
  await ensureAlarms();
  await protectOpenTabs();
  await updateBadge();
});

chrome.runtime.onStartup.addListener(async () => {
  await ensureAlarms();
  await protectOpenTabs();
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
    await wakeSnoozedItems();
    await protectOpenTabs();
    await triggerScanOnTabs();
  } else if (alarm.name === PRUNE_ALARM) {
    await pruneSeenEvents();
  }
});

chrome.notifications.onClicked.addListener(async (notifId) => {
  if (!notifId.startsWith('m365-item::')) return;
  const itemId = notifId.slice('m365-item::'.length);
  const item = await getTriageItem(itemId);
  chrome.notifications.clear(notifId);
  if (item) {
    await focusAndSendToSourceTab(item, { type: 'M365_OPEN_ITEM', item });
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

      case 'M365_OPEN_SIDEPANEL': {
        const winId = msg.windowId || sender?.tab?.windowId;
        if (winId) {
          await chrome.sidePanel.open({ windowId: winId });
        }
        return { ok: true };
      }

      case 'M365_GET_INBOX': {
        const [items, status, config] = await Promise.all([
          getAllTriageItems(),
          getAgentStatus(),
          loadProactiveConfig(),
        ]);
        return { items, status, config };
      }

      case 'M365_GET_STATUS':
        return getAgentStatus();

      case 'M365_SAVE_PROACTIVE_CONFIG': {
        const saved = await saveProactiveConfig(msg.config);
        await protectOpenTabs();
        await updateBadge();
        broadcastInboxUpdated();
        return { ok: true, config: saved };
      }

      case 'M365_TEST_LLM':
        return testLlmConnection(msg.llm);

      case 'M365_TRIGGER_SCAN': {
        const res = await triggerScanOnTabs();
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
        await putTriageItem(item);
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
