(() => {
  const { LLM_PRESETS, normalizeProactiveConfig } = globalThis.M365LiteConfig;

  const RELAY_MODEL_PRESETS = {
    auto: [{ value: '', label: 'Default (auto)' }],
    claude: [
      { value: '', label: 'Default (account default)' },
      { value: 'haiku', label: 'Haiku (Fast & light)' },
      { value: 'sonnet', label: 'Sonnet (Balanced)' },
      { value: 'opus', label: 'Opus (Deep reasoning)' },
      { value: '__custom__', label: 'Custom model...' },
    ],
    codex: [
      { value: '', label: 'Default (account default)' },
      { value: 'gpt-5.4-mini', label: 'gpt-5.4-mini (Fast)' },
      { value: 'gpt-5.4', label: 'gpt-5.4 (Standard)' },
      { value: 'o4-mini', label: 'o4-mini' },
      { value: '__custom__', label: 'Custom model...' },
    ],
    agy: [
      { value: '', label: 'Default (account default)' },
      { value: 'gemini-4-hydrogen-medium', label: 'Gemini 4 Hydrogen (Fast)' },
      { value: 'gemini-4-carbon-medium', label: 'Gemini 4 Carbon (Balanced)' },
      { value: 'gemini-4-neon-medium', label: 'Gemini 4 Neon (Deep)' },
      { value: '__custom__', label: 'Custom model...' },
    ],
  };

  let currentMode = 'inbox'; // inbox | chat | digest
  let currentFilter = 'active'; // active | P0 | P1 | followups | snoozed | done
  let state = { items: [], status: null, config: null, digest: null };
  let chatThreads = [];
  let activeThreadId = 'general';
  let generalNotes = [];
  let replyToMsg = null;
  let readingFullContext = false;
  let openCardNoteIds = new Set();
  let openCardDraftIds = new Set();
  let inboxSearchQuery = '';
  let openMoreMenuId = null;
  const THEME_STORAGE_KEY = 'm365_lite_theme';

  function applyTheme(theme) {
    const t = theme === 'light' ? 'light' : 'dark';
    document.documentElement.dataset.theme = t;
    try { localStorage.setItem(THEME_STORAGE_KEY, t); } catch {}
  }

  // Apply cached theme immediately to avoid flash
  try {
    const cachedTheme = localStorage.getItem(THEME_STORAGE_KEY);
    if (cachedTheme === 'light' || cachedTheme === 'dark') {
      document.documentElement.dataset.theme = cachedTheme;
    }
  } catch {}

  if (chrome.storage?.local) {
    chrome.storage.local.get([THEME_STORAGE_KEY], (res) => {
      if (res && (res[THEME_STORAGE_KEY] === 'light' || res[THEME_STORAGE_KEY] === 'dark')) {
        applyTheme(res[THEME_STORAGE_KEY]);
      }
    });
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area === 'local' && changes[THEME_STORAGE_KEY]?.newValue) {
        applyTheme(changes[THEME_STORAGE_KEY].newValue);
      }
    });
  }
  let chatBusy = false;
  let digestBusy = false;
  let detectedClis = [];
  let toastTimer = null;

  const viewInbox = document.getElementById('view-inbox');
  const viewSettings = document.getElementById('view-settings');
  const itemListEl = document.getElementById('item-list');
  const digestPanelEl = document.getElementById('digest-panel');
  const chatPanelEl = document.getElementById('chat-panel');
  const emptyStateEl = document.getElementById('empty-state');
  const doneToolbarEl = document.getElementById('done-toolbar');
  const alertBannerEl = document.getElementById('alert-banner');
  const toastEl = document.getElementById('toast');

  function sendBg(msg) {
    return chrome.runtime.sendMessage(msg);
  }

  function showToast(text) {
    toastEl.textContent = text;
    toastEl.classList.add('visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toastEl.classList.remove('visible'), 2500);
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function formatInlineMd(rawLine) {
    const inlineCodes = [];
    let s = escapeHtml(rawLine);
    s = s.replace(/`([^`]+)`/g, (_, code) => {
      const idx = inlineCodes.length;
      inlineCodes.push(`<code>${code}</code>`);
      return `\u0000IC${idx}\u0000`;
    });
    s = s.replace(/\*\*([^\n*]+(?:\*(?!\*)[^\n*]*)*)\*\*/g, '<strong>$1</strong>');
    s = s.replace(/(^|[\s(\[])\*([^\s*][^\n*]*?)\*(?=[\s).,!?:;\]]|$)/g, '$1<em>$2</em>');
    s = s.replace(/\u0000IC(\d+)\u0000/g, (_, idx) => inlineCodes[Number(idx)] || '');
    return s;
  }

  function renderMarkdownSafe(text) {
    const src = String(text || '').replace(/\r\n/g, '\n');
    const codeBlocks = [];
    const withPlaceholders = src.replace(/```[a-zA-Z0-9_-]*\n?([\s\S]*?)```/g, (_, code) => {
      const idx = codeBlocks.length;
      codeBlocks.push(`<pre><code>${escapeHtml(code.replace(/\n$/, ''))}</code></pre>`);
      return `\n\u0000CB${idx}\u0000\n`;
    });

    const lines = withPlaceholders.split('\n');
    const out = [];
    let listType = null;
    let paraLines = [];

    const flushPara = () => {
      if (paraLines.length > 0) {
        out.push(`<p>${paraLines.map(formatInlineMd).join('<br />')}</p>`);
        paraLines = [];
      }
    };
    const closeList = () => {
      if (listType) {
        out.push(listType === 'ol' ? '</ol>' : '</ul>');
        listType = null;
      }
    };

    for (const rawLine of lines) {
      const trimmed = rawLine.trim();
      const cbMatch = trimmed.match(/^\u0000CB(\d+)\u0000$/);
      if (cbMatch) {
        flushPara();
        closeList();
        out.push(codeBlocks[Number(cbMatch[1])] || '');
        continue;
      }
      if (!trimmed) {
        flushPara();
        closeList();
        continue;
      }
      const hMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
      if (hMatch) {
        flushPara();
        closeList();
        const tag = hMatch[1].length <= 2 ? 'h3' : 'h4';
        out.push(`<${tag}>${formatInlineMd(hMatch[2])}</${tag}>`);
        continue;
      }
      const bqMatch = trimmed.match(/^>\s?(.*)$/);
      if (bqMatch) {
        flushPara();
        closeList();
        out.push(`<blockquote>${formatInlineMd(bqMatch[1])}</blockquote>`);
        continue;
      }
      const ulMatch = trimmed.match(/^[-*•]\s+(.+)$/);
      if (ulMatch) {
        flushPara();
        if (listType !== 'ul') {
          closeList();
          out.push('<ul>');
          listType = 'ul';
        }
        out.push(`<li>${formatInlineMd(ulMatch[1])}</li>`);
        continue;
      }
      const olMatch = trimmed.match(/^\d+\.\s+(.+)$/);
      if (olMatch) {
        flushPara();
        if (listType !== 'ol') {
          closeList();
          out.push('<ol>');
          listType = 'ol';
        }
        out.push(`<li>${formatInlineMd(olMatch[1])}</li>`);
        continue;
      }
      closeList();
      paraLines.push(rawLine);
    }
    flushPara();
    closeList();
    return out.join('');
  }

  function getActiveThread() {
    return (
      chatThreads.find((t) => t.id === activeThreadId) ||
      chatThreads.find((t) => t.id === 'general') ||
      chatThreads[0] || {
        id: 'general',
        kind: 'general',
        title: 'General Inbox',
        itemId: null,
        messages: [],
      }
    );
  }

  function renderReplyBar() {
    const bar = document.getElementById('chat-reply-bar');
    const txt = document.getElementById('chat-reply-text');
    if (replyToMsg && replyToMsg.text) {
      txt.textContent = replyToMsg.text.replace(/\s+/g, ' ').slice(0, 120);
      bar.classList.remove('hidden');
    } else {
      bar.classList.add('hidden');
      txt.textContent = '';
    }
  }

  function formatRelativeTime(ts) {
    if (!ts) return '';
    const diff = Math.max(0, Date.now() - ts);
    const min = Math.floor(diff / 60_000);
    if (min < 1) return 'just now';
    if (min < 60) return `${min}m ago`;
    const hr = Math.floor(min / 60);
    if (hr < 24) return `${hr}h ago`;
    return `${Math.floor(hr / 24)}d ago`;
  }

  function parseListInput(text) {
    return String(text || '')
      .split(/[\n,]+/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  function switchTab(target) {
    if (target === 'chat' || target === 'digest') {
      currentMode = target;
    } else if (target === 'inbox') {
      currentMode = 'inbox';
    } else {
      currentMode = 'inbox';
      currentFilter = target;
    }
    document
      .querySelectorAll('#primary-nav .pnav-btn')
      .forEach((b) => b.classList.toggle('active', b.dataset.mode === currentMode));
    document
      .querySelectorAll('#filter-tabs .sfilter')
      .forEach((t) => t.classList.toggle('active', t.dataset.filter === currentFilter));
    renderInbox();
  }

  // ---- Subscription Brand & Model Picker Helpers ----

  function parseRelayModelString(modelStr) {
    const raw = String(modelStr || 'auto').trim();
    if (!raw || raw === 'auto' || raw === 'default') {
      return { brand: 'auto', subModel: '' };
    }
    const idx = raw.indexOf(':');
    if (idx !== -1) {
      const b = raw.slice(0, idx).toLowerCase();
      const m = raw.slice(idx + 1).trim();
      if (['claude', 'codex', 'agy'].includes(b)) {
        return { brand: b, subModel: m };
      }
    }
    const lower = raw.toLowerCase();
    if (['claude', 'codex', 'agy'].includes(lower)) {
      return { brand: lower, subModel: '' };
    }
    return { brand: 'auto', subModel: '' };
  }

  function buildRelayModelString() {
    const brand = document.getElementById('cfg-relay-brand').value || 'auto';
    if (brand === 'auto') return 'auto';
    const presetVal = document.getElementById('cfg-relay-model-preset').value;
    if (!presetVal) return brand;
    if (presetVal === '__custom__') {
      const custom = document.getElementById('cfg-relay-custom-model').value.trim();
      return custom ? `${brand}:${custom}` : brand;
    }
    return `${brand}:${presetVal}`;
  }

  function updateBrandLabelsWithDetectedClis() {
    const sel = document.getElementById('cfg-relay-brand');
    const labels = {
      auto: 'Auto (best installed)',
      claude: 'Claude (claude)',
      codex: 'Codex (codex)',
      agy: 'Antigravity (agy)',
    };
    for (const opt of sel.options) {
      const base = labels[opt.value] || opt.value;
      if (opt.value !== 'auto' && detectedClis.includes(opt.value)) {
        opt.textContent = `${base} ✓`;
      } else {
        opt.textContent = base;
      }
    }
  }

  function populateRelayModelPresets(brand, selectedSubModel = '') {
    const sel = document.getElementById('cfg-relay-model-preset');
    const customWrap = document.getElementById('relay-custom-model-wrap');
    const customInput = document.getElementById('cfg-relay-custom-model');
    const presets = RELAY_MODEL_PRESETS[brand] || RELAY_MODEL_PRESETS.auto;

    sel.innerHTML = '';
    for (const p of presets) {
      const opt = document.createElement('option');
      opt.value = p.value;
      opt.textContent = p.label;
      sel.appendChild(opt);
    }

    const known = presets.some((p) => p.value === selectedSubModel && p.value !== '__custom__');
    if (known) {
      sel.value = selectedSubModel;
      customWrap.classList.add('hidden');
      customInput.value = '';
    } else if (selectedSubModel && brand !== 'auto') {
      sel.value = '__custom__';
      customWrap.classList.remove('hidden');
      customInput.value = selectedSubModel;
    } else {
      sel.value = '';
      customWrap.classList.add('hidden');
      customInput.value = '';
    }

    document.getElementById('cfg-llm-model').value = buildRelayModelString();
  }

  function syncRelayPickerFromModelInput(modelStr) {
    const { brand, subModel } = parseRelayModelString(modelStr);
    document.getElementById('cfg-relay-brand').value = brand;
    populateRelayModelPresets(brand, subModel);
  }

  function toggleLlmFieldsVisibility() {
    const provider = document.getElementById('cfg-llm-provider').value;
    const isNone = provider === 'none';
    const isRelay = provider === 'relay';

    document.getElementById('llm-fields').classList.toggle('hidden', isNone);
    document.getElementById('relay-model-picker').classList.toggle('hidden', !isRelay);
    document.getElementById('llm-model-wrap').classList.toggle('hidden', isRelay);
    document.getElementById('llm-apikey-wrap').classList.toggle('hidden', isRelay);
    document.getElementById('llm-endpoint-wrap').classList.toggle('hidden', isRelay);
  }

  // ---- Relay Service Control (Start / Stop / Restart / Auto-Start / Logs) ----

  // ---- Relay onboarding checklist ----
  let platformOs = null;
  async function getPlatformOs() {
    if (platformOs) return platformOs;
    try {
      platformOs = (await chrome.runtime.getPlatformInfo()).os; // 'mac' | 'win' | 'linux' | ...
    } catch {
      platformOs = 'linux';
    }
    return platformOs;
  }

  function setupInstructions(os, extId) {
    if (os === 'win') {
      return {
        hint: 'Double-click <code>installers\\Install-M365-Lite-Relay.bat</code> in the m365-lite folder (needs Node.js 20+). If it asks for the Extension ID, paste the one below. Or run in a terminal:',
        cmd: `installers\\Install-M365-Lite-Relay.bat`,
      };
    }
    if (os === 'mac') {
      return {
        hint: 'Double-click <code>installers/Install M365 Lite Relay.command</code> in the m365-lite folder (needs Node.js 20+), or run in Terminal from that folder:',
        cmd: `./installers/install.sh --extension-id ${extId}`,
      };
    }
    return {
      hint: 'Run in a terminal from the m365-lite folder (needs Node.js 20+):',
      cmd: `./installers/install.sh --extension-id ${extId}`,
    };
  }

  function renderRelayOnboarding(res) {
    const list = document.getElementById('relay-onboard');
    if (!list) return;
    const relay = state.status?.relay || {};
    const installed = Boolean(res.nativeHostAvailable);
    const running = Boolean(res.running);
    const connected = Boolean(relay.connected || res.extensionConnected);
    const llmOn = (state.config?.llm?.provider || 'none') !== 'none';
    const tokenProblem = /token/i.test(String(relay.lastError || ''));

    const steps = [
      {
        done: installed,
        title: 'Install the Relay on this computer',
        detail: installed
          ? 'Native Helper registered — Start/Stop work from here.'
          : 'One-time: run the installer shown below, then press Re-check.',
        action: installed ? null : { id: 'recheck', label: 'Re-check' },
      },
      {
        done: running,
        title: 'Relay is running',
        detail: running ? 'Runs in the background and starts on login.' : 'Not responding on 127.0.0.1.',
        action: running || !installed ? null : { id: 'start', label: 'Start' },
      },
      {
        done: connected,
        title: 'Connect this extension',
        detail: connected
          ? 'Connected — MCP / CLI now use your open Teams & Outlook tabs.'
          : tokenProblem
            ? 'Token rejected — press Connect again; if it persists re-run the installer.'
            : relay.lastError || 'Turns on the WebSocket link to the Relay.',
        action: connected || !running ? null : { id: 'connect', label: 'Connect' },
      },
      {
        done: llmOn,
        title: 'Pick an AI (optional)',
        detail: llmOn
          ? `Using ${state.config.llm.provider}.`
          : 'Use your claude / codex / agy CLI subscription — no API key needed.',
        action: llmOn || !connected ? null : { id: 'use-llm', label: 'Use Relay CLI' },
      },
    ];

    const firstOpen = steps.findIndex((s) => !s.done);
    list.innerHTML = steps
      .map((s, i) => {
        const cls = s.done ? 'done' : i === firstOpen ? 'current' : 'todo';
        const btn = s.action
          ? `<button type="button" class="btn small ${i === firstOpen ? 'primary' : 'ghost'}" data-onboard="${s.action.id}">${s.action.label}</button>`
          : '';
        return `<li class="${cls}"><span class="ob-mark">${s.done ? '✓' : i + 1}</span><div class="ob-body"><strong>${escapeHtml(s.title)}</strong><span class="hint">${escapeHtml(s.detail)}</span></div>${btn}</li>`;
      })
      .join('');
  }

  function renderRelayControlStatus(res) {
    const srvBadge = document.getElementById('relay-srv-badge');
    const helperBadge = document.getElementById('relay-helper-badge');
    const clisText = document.getElementById('relay-clis-text');
    const autoCheck = document.getElementById('cfg-relay-autostart');
    const setupBox = document.getElementById('relay-setup-box');
    const setupCmd = document.getElementById('relay-setup-cmd');

    if (Array.isArray(res.installedClis)) {
      detectedClis = res.installedClis;
      updateBrandLabelsWithDetectedClis();
    }

    srvBadge.className = `chip ${res.running ? 'on' : 'off'}`;
    srvBadge.textContent = res.running ? 'Running' : 'Stopped';

    helperBadge.className = `chip ${res.nativeHostAvailable ? 'on' : 'off'}`;
    helperBadge.textContent = res.nativeHostAvailable ? 'Helper OK' : 'Helper Needed';

    clisText.textContent =
      detectedClis.length > 0 ? `CLIs: ${detectedClis.join(', ')}` : 'No local AI CLI detected yet';

    autoCheck.checked = Boolean(res.autostart);
    autoCheck.disabled = !res.nativeHostAvailable;

    document.getElementById('btn-relay-start').disabled = !res.nativeHostAvailable || Boolean(res.running);
    document.getElementById('btn-relay-restart').disabled = !res.nativeHostAvailable;
    document.getElementById('btn-relay-stop').disabled = !res.running;
    document.getElementById('btn-relay-logs').disabled = !res.nativeHostAvailable;

    if (!res.nativeHostAvailable) {
      const extId = res.extensionId || chrome.runtime.id;
      getPlatformOs().then((os) => {
        const { hint, cmd } = setupInstructions(os, extId);
        document.getElementById('relay-setup-hint').innerHTML =
          `${hint}<br>Extension ID: <code>${escapeHtml(extId)}</code>`;
        setupCmd.value = cmd;
      });
      setupBox.classList.remove('hidden');
    } else {
      setupBox.classList.add('hidden');
    }
    renderRelayOnboarding(res);
  }

  async function refreshRelayControl() {
    const url = document.getElementById('cfg-relay-url').value.trim();
    const res = await sendBg({ type: 'M365_RELAY_CONTROL', action: 'status', url });
    if (res) renderRelayControlStatus(res);
    return res;
  }

  // ---- Header, Counts, Digest, Chat & Inbox Renderers ----

  function renderHeader() {
    const s = state.status;
    if (!s) return;

    const chipTeams = document.getElementById('chip-teams');
    const chipOutlook = document.getElementById('chip-outlook');
    const chipRelay = document.getElementById('chip-relay');
    const chipMeeting = document.getElementById('chip-meeting');
    const chipLlm = document.getElementById('chip-llm');

    chipTeams.className = `chip ${s.teamsOpen ? 'on' : 'off'}`;
    chipOutlook.className = `chip ${s.outlookOpen ? 'on' : 'off'}`;

    if (s.relay?.enabled || s.relay?.connected) {
      chipRelay.classList.remove('hidden');
      chipRelay.className = `chip ${s.relay.connected ? 'on' : 'off'}`;
      chipRelay.textContent = s.relay.connected ? 'Relay' : 'Relay off';
      chipRelay.title = s.relay.connected
        ? `Connected to Local Relay (CLIs: ${(s.relay.installedClis || []).join(', ') || 'none'})`
        : s.relay.lastError || 'Local Relay disconnected';
    } else {
      chipRelay.classList.add('hidden');
    }

    if (s.activeMeeting) {
      chipMeeting.classList.remove('hidden');
      chipMeeting.textContent = 'In Meeting';
      chipMeeting.title = `Meeting-Aware Quiet Mode: ${s.activeMeeting.title} (${s.activeMeeting.timeLabel || ''})`;
    } else {
      chipMeeting.classList.add('hidden');
    }

    if (s.provider && s.provider !== 'none') {
      const label = s.provider === 'relay' ? (s.model || 'auto') : s.model || s.provider;
      chipLlm.textContent = label.slice(0, 18);
      chipLlm.title = `LLM: ${s.provider} (${s.model || 'default'})`;
    } else {
      chipLlm.textContent = 'Rules Only';
      chipLlm.title = 'Offline rules-only mode (configure an LLM in Settings)';
    }

    if (!s.enabled) {
      alertBannerEl.textContent = 'Proactive Agent is paused. Open ⚙ Settings to enable it.';
      alertBannerEl.classList.remove('hidden');
    } else if (s.lastLlmError?.message) {
      alertBannerEl.innerHTML = `<span>LLM fallback to rules: ${escapeHtml(s.lastLlmError.message)}</span> <button id="btn-dismiss-err" class="link-btn" type="button" style="float:right;margin-left:8px;">✕</button>`;
      const dismissBtn = document.getElementById('btn-dismiss-err');
      if (dismissBtn) {
        dismissBtn.addEventListener('click', async () => {
          await sendBg({ type: 'M365_DISMISS_LLM_ERROR' });
          alertBannerEl.classList.add('hidden');
        });
      }
      alertBannerEl.classList.remove('hidden');
    } else if (s.activeMeeting) {
      alertBannerEl.textContent = `📅 In meeting "${s.activeMeeting.title}" — non-VIP popups paused until meeting ends.`;
      alertBannerEl.classList.remove('hidden');
    } else if (s.quietHoursActive) {
      alertBannerEl.textContent = '🌙 Quiet Hours active — non-VIP OS popups are suppressed.';
      alertBannerEl.classList.remove('hidden');
    } else {
      alertBannerEl.classList.add('hidden');
    }
  }

  function renderCounts() {
    const items = state.items || [];
    const active = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
    document.getElementById('cnt-active').textContent = String(active.length);
    document.getElementById('cnt-all').textContent = String(active.length);
    document.getElementById('cnt-p0').textContent = String(
      active.filter((i) => i.priority === 'P0').length
    );
    document.getElementById('cnt-p1').textContent = String(
      active.filter((i) => i.priority === 'P1').length
    );
    document.getElementById('cnt-followups').textContent = String(
      active.filter((i) => i.followUpDue).length
    );
    document.getElementById('cnt-snoozed').textContent = String(
      items.filter((i) => i.status === 'snoozed').length
    );
    document.getElementById('cnt-done').textContent = String(
      items.filter((i) => i.status === 'done').length
    );
    const digestSpinner = document.getElementById('digest-nav-spinner');
    if (digestSpinner) {
      const isDigestGen = digestBusy || Boolean(state.digest?.generating);
      digestSpinner.classList.toggle('hidden', !isDigestGen);
    }
  }

  function resolveMessageContext(msg, focusedItem, allItems) {
    const id = msg.role === 'user'
      ? (msg.pinnedItemId || null)
      : (msg.targetItemId || msg.pinnedItemId || null);
    let item = id ? allItems.find((i) => i.id === id) || null : null;

    const rawTitle = msg.role === 'user'
      ? (msg.pinnedTitle || item?.title || null)
      : (msg.targetTitle || msg.pinnedTitle || item?.title || null);

    // Match legacy migrated messages by title if itemId was not stored in v2.2
    if (!item && rawTitle) {
      item = allItems.find((i) => i.title === rawTitle) || null;
    }

    const source = msg.role === 'user'
      ? (msg.pinnedSource || item?.source || null)
      : (msg.targetSource || msg.pinnedSource || item?.source || null);
    const title = rawTitle || item?.title || null;
    const itemId = id || item?.id || null;

    // Fallback to thread focused item if message is inside a per-item thread
    if (!title && focusedItem) {
      return {
        itemId: focusedItem.id,
        source: focusedItem.source,
        title: focusedItem.title,
      };
    }

    if (!title) return null;
    return { itemId, source, title };
  }

  function renderChatPanel() {
    const thread = getActiveThread();
    activeThreadId = thread.id;
    const allItems = state.items || [];
    // General Inbox thread is always overview mode (never pinned to a single email)
    const focusedItem =
      thread.id !== 'general' && thread.itemId
        ? allItems.find((i) => i.id === thread.itemId) || null
        : null;

    // 1) Single Unified Conversation / Context Picker
    const ctxSel = document.getElementById('chat-context-select');
    ctxSel.innerHTML = '';

    const generalThread = chatThreads.find((t) => t.id === 'general');
    const genCount = Array.isArray(generalThread?.messages) ? generalThread.messages.length : 0;

    const grpOverview = document.createElement('optgroup');
    grpOverview.label = 'Overview';
    const optGen = document.createElement('option');
    optGen.value = 'thread:general';
    optGen.textContent = `🌐 All Inbox + Calendar${genCount > 0 ? ` (${genCount})` : ''}`;
    grpOverview.appendChild(optGen);
    ctxSel.appendChild(grpOverview);

    // Per-item conversations (active + snoozed + any item that already has a chat thread)
    const itemThreadsMap = new Map();
    for (const t of chatThreads) {
      if (t.kind === 'item' && t.itemId) {
        itemThreadsMap.set(t.itemId, t);
      }
    }

    const selectableItems = allItems
      .filter((i) => (i.status !== 'done' && i.priority !== 'noise') || itemThreadsMap.has(i.id))
      .sort((a, b) => {
        const aMsgs = itemThreadsMap.get(a.id)?.messages?.length || 0;
        const bMsgs = itemThreadsMap.get(b.id)?.messages?.length || 0;
        if (aMsgs > 0 && bMsgs === 0) return -1;
        if (bMsgs > 0 && aMsgs === 0) return 1;
        return (b.updatedAt || 0) - (a.updatedAt || 0);
      });

    if (focusedItem && !selectableItems.some((i) => i.id === focusedItem.id)) {
      selectableItems.unshift(focusedItem);
    }

    if (selectableItems.length > 0) {
      const grpItems = document.createElement('optgroup');
      grpItems.label = 'Emails & Teams Chats';
      for (const it of selectableItems.slice(0, 40)) {
        const opt = document.createElement('option');
        opt.value = `item:${it.id}`;
        const icon = it.source === 'teams' ? '💬' : '📧';
        const cnt = itemThreadsMap.get(it.id)?.messages?.length || 0;
        const suffix = cnt > 0 ? ` (${cnt})` : '';
        opt.textContent = `${icon} [${it.priority}] ${(it.title || '').slice(0, 42)}${suffix}`;
        grpItems.appendChild(opt);
      }
      ctxSel.appendChild(grpItems);
    }

    const customTopics = chatThreads
      .filter((t) => t.kind === 'topic')
      .sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
    if (customTopics.length > 0) {
      const grpTopics = document.createElement('optgroup');
      grpTopics.label = 'Custom Topics';
      for (const t of customTopics) {
        const opt = document.createElement('option');
        opt.value = `thread:${t.id}`;
        const cnt = Array.isArray(t.messages) ? t.messages.length : 0;
        opt.textContent = `📝 ${(t.title || 'New Thread').slice(0, 38)}${cnt > 0 ? ` (${cnt})` : ''}`;
        grpTopics.appendChild(opt);
      }
      ctxSel.appendChild(grpTopics);
    }

    // Select active option
    if (thread.id === 'general') {
      ctxSel.value = 'thread:general';
    } else if (focusedItem) {
      ctxSel.value = `item:${focusedItem.id}`;
    } else {
      ctxSel.value = `thread:${thread.id}`;
    }

    const delThreadBtn = document.getElementById('btn-chat-delete-thread');
    delThreadBtn.classList.toggle('hidden', thread.id === 'general');

    // 2) Focus Card (expands when an email/chat is selected; slim Notes strip in General mode)
    const focusCard = document.getElementById('chat-focus-card');
    const focusDetail = document.getElementById('chat-focus-detail');
    focusCard.classList.toggle('focused', Boolean(focusedItem));
    focusDetail.classList.toggle('hidden', !focusedItem);

    if (focusedItem) {
      const pClass = focusedItem.priority === 'P0' ? 'p0' : focusedItem.priority === 'P1' ? 'p1' : 'p2';
      const fullBadge = focusedItem.fullContext
        ? `<span class="badge ctx" title="Full content cached (${focusedItem.fullContext.length} chars)">Full</span>`
        : '';
      document.getElementById('chat-focus-badges').innerHTML = `
        <span class="badge ${pClass}">${escapeHtml(focusedItem.priority)}</span>
        <span class="badge src">${focusedItem.source === 'teams' ? 'Teams' : 'Outlook'}</span>
        ${focusedItem.isVip ? '<span class="badge vip">VIP</span>' : ''}
        ${fullBadge}
      `;
      document.getElementById('chat-focus-title').textContent = focusedItem.title || '';
      const senderPrefix = focusedItem.sender ? `From: ${focusedItem.sender} · ` : '';
      document.getElementById('chat-focus-preview').textContent = `${senderPrefix}${focusedItem.summary || focusedItem.preview || ''}`;

      const readFullBtn = document.getElementById('btn-chat-read-full');
      readFullBtn.disabled = readingFullContext;
      readFullBtn.textContent = readingFullContext
        ? 'Reading...'
        : focusedItem.fullContext
        ? 'Refresh Full'
        : 'Read Full';
    }

    // 3) Notes strip
    const activeNotes = focusedItem
      ? Array.isArray(focusedItem.notes)
        ? focusedItem.notes
        : []
      : Array.isArray(generalNotes)
      ? generalNotes
      : [];
    document.getElementById('chat-notes-title').textContent = focusedItem
      ? `Item Notes (${activeNotes.length})`
      : `General Notes (${activeNotes.length})`;

    const noteFormEl = document.getElementById('chat-note-form');
    const isSlimNotes = !focusedItem && activeNotes.length === 0 && noteFormEl.classList.contains('hidden');
    focusCard.classList.toggle('slim', isSlimNotes);

    const notesListEl = document.getElementById('chat-notes-list');
    notesListEl.innerHTML = '';
    notesListEl.classList.toggle('hidden', activeNotes.length === 0);
    for (const n of activeNotes) {
      const chip = document.createElement('div');
      chip.className = 'note-chip';
      chip.innerHTML = `
        <span class="note-text">${escapeHtml(n.text)}</span>
        <button class="note-del" type="button" title="Delete note">✕</button>
      `;
      chip.querySelector('.note-del').addEventListener('click', async () => {
        const res = await sendBg({
          type: 'M365_DELETE_NOTE',
          itemId: focusedItem ? focusedItem.id : null,
          noteId: n.id,
        });
        if (res && res.ok) {
          showToast('Note removed');
          await refresh();
        }
      });
      notesListEl.appendChild(chip);
    }

    // 4) Dynamic Quick Chips
    const chipsEl = document.getElementById('chat-quick-chips');
    const chipList = focusedItem
      ? [
          { label: 'สรุปประเด็น', prompt: 'สรุปประเด็นสำคัญและสิ่งที่อีกฝ่ายต้องการจากรายการนี้ให้หน่อย' },
          { label: 'ร่างคำตอบสุภาพ', prompt: 'ร่างคำตอบแบบสุภาพ กระชับ ให้หน่อย' },
          { label: 'ขอรายละเอียดเพิ่ม', prompt: 'ช่วยร่างคำตอบรับทราบและขอรายละเอียดเพิ่มเติมหน่อย' },
          { label: 'Action ที่ต้องทำ', prompt: 'แยก action items และกำหนดเวลาจากรายการนี้ให้หน่อย' },
        ]
      : [
          { label: 'สรุปเรื่องด่วน', prompt: 'สรุปเรื่องด่วนและงานที่ต้องทำวันนี้ให้หน่อย' },
          { label: 'ที่ยังไม่ตอบ', prompt: 'มีรายการไหนที่ยังไม่ได้ตอบและควรรีบติดตามบ้าง' },
          { label: 'สรุปประชุมวันนี้', prompt: 'สรุปตารางประชุมวันนี้และสิ่งที่ต้องเตรียม' },
          { label: 'ร่างคำตอบ', prompt: 'ร่างคำตอบแบบสุภาพ กระชับ ให้หน่อย' },
        ];
    chipsEl.innerHTML = chipList
      .map((c) => `<button class="qchip" data-prompt="${escapeHtml(c.prompt)}" type="button">${escapeHtml(c.label)}</button>`)
      .join('');

    renderReplyBar();

    // 5) Messages with per-message Context Tag Pill
    const box = document.getElementById('chat-messages');
    box.innerHTML = '';
    const messages = Array.isArray(thread.messages) ? thread.messages : [];

    chipsEl.classList.toggle('hidden', messages.length === 0);

    if (messages.length === 0) {
      const hasLlm = state.config?.llm?.provider && state.config.llm.provider !== 'none';
      const starterWrap = document.createElement('div');
      starterWrap.className = 'chat-empty-starter';

      const lead = document.createElement('div');
      lead.className = 'chat-empty-lead';
      if (!hasLlm) {
        lead.innerHTML = '<strong>Configure AI to start chatting</strong>เลือก LLM Provider หรือ Local Relay CLI ใน Settings ก่อนเริ่มใช้งานครับ';
      } else if (focusedItem) {
        lead.innerHTML = `<strong>${escapeHtml(focusedItem.title)}</strong>เลือกคำสั่งด้านล่าง หรือกด Read Full เพื่อวิเคราะห์เนื้อหาเต็ม`;
      } else {
        lead.innerHTML = '<strong>Ask your M365 Assistant</strong>ถามสรุปงานด่วน ประชุมวันนี้ หรือเลือกแชท/เมลด้านบน';
      }
      starterWrap.appendChild(lead);

      if (hasLlm) {
        const grid = document.createElement('div');
        grid.className = 'chat-starter-grid';
        const starters = focusedItem
          ? [
              { title: 'สรุปประเด็นสำคัญ', sub: 'แยกใจความและสิ่งที่อีกฝ่ายขอ', prompt: 'สรุปประเด็นสำคัญและสิ่งที่อีกฝ่ายต้องการจากรายการนี้ให้หน่อย' },
              { title: 'ร่างคำตอบสุภาพ', sub: 'พร้อมกด Insert Draft ทันที', prompt: 'ร่างคำตอบแบบสุภาพ กระชับ ให้หน่อย' },
              { title: 'ขอรายละเอียดเพิ่ม', sub: 'ตอบรับทราบและถามจุดที่ขาด', prompt: 'ช่วยร่างคำตอบรับทราบและขอรายละเอียดเพิ่มเติมหน่อย' },
              { title: 'Action & เดดไลน์', sub: 'ลิสต์งานที่ต้องทำต่อ', prompt: 'แยก action items และกำหนดเวลาจากรายการนี้ให้หน่อย' },
            ]
          : [
              { title: 'สรุปเรื่องด่วนวันนี้', sub: 'เรียงลำดับ P0 / P1 ที่ต้องรีบจัดการ', prompt: 'สรุปเรื่องด่วนและงานที่ต้องทำวันนี้ให้หน่อย' },
              { title: 'รายการที่ยังไม่ตอบ', sub: 'เช็กแชทและเมลที่ค้างติดตาม', prompt: 'มีรายการไหนที่ยังไม่ได้ตอบและควรรีบติดตามบ้าง' },
              { title: 'เตรียมตัวก่อนประชุม', sub: 'เช็กตารางวันนี้และบริบทที่เกี่ยวข้อง', prompt: 'สรุปตารางประชุมวันนี้และสิ่งที่ต้องเตรียม' },
              { title: 'ช่วยร่างคำตอบ', sub: 'สร้างข้อความตอบกลับอย่างกระชับ', prompt: 'ร่างคำตอบแบบสุภาพ กระชับ ให้หน่อย' },
            ];
        for (const s of starters) {
          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'starter-card';
          btn.innerHTML = `<span class="starter-title">${escapeHtml(s.title)}</span><span class="starter-sub">${escapeHtml(s.sub)}</span>`;
          btn.addEventListener('click', () => sendChatMessage(s.prompt));
          grid.appendChild(btn);
        }
        starterWrap.appendChild(grid);
      }
      box.appendChild(starterWrap);
      return;
    }

    for (let i = 0; i < messages.length; i++) {
      const msg = messages[i];
      const prevMsg = i > 0 ? messages[i - 1] : null;
      const bubble = document.createElement('div');
      bubble.className = `chat-bubble ${msg.role === 'user' ? 'user' : 'assistant'}`;

      // Per-message Context Tag: clearly shows which Outlook email / Teams chat this message refers to
      let msgCtx = resolveMessageContext(msg, focusedItem, allItems);
      if (!msgCtx && msg.role === 'assistant' && prevMsg?.role === 'user') {
        msgCtx = resolveMessageContext(prevMsg, focusedItem, allItems);
      }
      if (msgCtx && msgCtx.title) {
        const ctxBar = document.createElement('div');
        const srcCls = msgCtx.source === 'teams' ? 'teams' : msgCtx.source === 'outlook' ? 'outlook' : '';
        const srcLabel = msgCtx.source === 'teams' ? '💬 Teams' : msgCtx.source === 'outlook' ? '📧 Outlook' : '📌';
        ctxBar.className = `chat-msg-ctx ${srcCls}`;
        ctxBar.innerHTML = `
          <button class="chat-msg-ctx-btn" type="button" title="${escapeHtml(msgCtx.title)}">${srcLabel} · ${escapeHtml(msgCtx.title)}</button>
          ${msgCtx.itemId ? '<button class="chat-msg-ctx-open" type="button" title="Open in Teams / Outlook">↗</button>' : ''}
        `;
        if (msgCtx.itemId) {
          ctxBar.querySelector('.chat-msg-ctx-btn').addEventListener('click', async () => {
            const res = await sendBg({ type: 'M365_CHAT_OPEN_ITEM_THREAD', itemId: msgCtx.itemId });
            if (res && res.ok && res.thread) {
              chatThreads = res.threads || chatThreads;
              activeThreadId = res.thread.id;
              replyToMsg = null;
              renderChatPanel();
            }
          });
          ctxBar.querySelector('.chat-msg-ctx-open').addEventListener('click', async () => {
            const res = await sendBg({ type: 'M365_OPEN_TRIAGE_ITEM', id: msgCtx.itemId });
            if (!res?.ok) showToast(res?.error || 'Could not open item');
          });
        }
        bubble.appendChild(ctxBar);
      }

      if (msg.quoteText) {
        const qb = document.createElement('div');
        qb.className = 'chat-quote-block';
        qb.textContent = `↩ ${msg.quoteText}`;
        bubble.appendChild(qb);
      }

      const body = document.createElement('div');
      body.className = 'md-content';
      if (msg.role === 'assistant') {
        body.innerHTML = renderMarkdownSafe(msg.text);
      } else {
        body.innerHTML = `<p>${escapeHtml(msg.text).replace(/\n/g, '<br />')}</p>`;
      }
      bubble.appendChild(body);

      if (msg.role === 'assistant' && msg.suggestedDraft) {
        const draftTargetId = msg.targetItemId || focusedItem?.id || null;
        const draftCard = document.createElement('div');
        draftCard.className = 'chat-draft-card';
        draftCard.innerHTML = `
          <div class="hint">Suggested Draft (never auto-sent)</div>
          <div class="chat-draft-text">${escapeHtml(msg.suggestedDraft)}</div>
          <div class="chat-draft-actions">
            <button class="btn ghost small" data-act="copy" type="button">Copy</button>
            ${
              draftTargetId
                ? '<button class="btn primary small" data-act="insert" type="button">Insert Draft</button>'
                : ''
            }
          </div>
        `;
        draftCard.querySelector('[data-act="copy"]').addEventListener('click', async () => {
          await navigator.clipboard.writeText(msg.suggestedDraft).catch(() => {});
          showToast('Draft copied');
        });
        const ins = draftCard.querySelector('[data-act="insert"]');
        if (ins && draftTargetId) {
          ins.addEventListener('click', async () => {
            const res = await sendBg({
              type: 'M365_INSERT_DRAFT',
              id: draftTargetId,
              text: msg.suggestedDraft,
            });
            showToast(res.ok ? res.note || 'Draft inserted' : res.error || 'Insert failed');
          });
        }
        bubble.appendChild(draftCard);
      }

      const footer = document.createElement('div');
      footer.className = 'chat-bubble-footer';

      const meta = document.createElement('div');
      meta.className = 'chat-meta';
      meta.textContent = `${formatRelativeTime(msg.at)}${
        msg.role === 'assistant' && msg.model ? ` · ${msg.model}` : ''
      }`;
      footer.appendChild(meta);

      if (msg.id !== 'tmp') {
        const acts = document.createElement('div');
        acts.className = 'chat-bubble-actions';
        acts.innerHTML = `
          <button class="bubble-act-btn" data-bact="reply" type="button" title="Quote & reply to this message">↩ Reply</button>
          <button class="bubble-act-btn" data-bact="note" type="button" title="Save to Notes (Agent memory)">📌 Note</button>
          <button class="bubble-act-btn" data-bact="copy" type="button" title="Copy message">Copy</button>
        `;
        acts.querySelector('[data-bact="reply"]').addEventListener('click', () => {
          replyToMsg = { id: msg.id, role: msg.role, text: msg.text };
          renderReplyBar();
          document.getElementById('chat-input').focus();
        });
        acts.querySelector('[data-bact="note"]').addEventListener('click', async () => {
          const snippet = String(msg.text || '').trim().slice(0, 400);
          if (!snippet) return;
          const noteItemId = focusedItem?.id || msgCtx?.itemId || null;
          const res = await sendBg({
            type: 'M365_ADD_NOTE',
            itemId: noteItemId,
            text: snippet,
            source: msg.role === 'assistant' ? 'chat' : 'user',
          });
          if (res && res.ok) {
            showToast(noteItemId ? 'Saved to item notes' : 'Saved to general notes');
            await refresh();
          } else {
            showToast(res?.error || 'Could not save note');
          }
        });
        acts.querySelector('[data-bact="copy"]').addEventListener('click', async () => {
          await navigator.clipboard.writeText(msg.text || '').catch(() => {});
          showToast('Copied');
        });
        footer.appendChild(acts);
      }

      bubble.appendChild(footer);
      box.appendChild(bubble);
    }

    if (chatBusy) {
      const thinking = document.createElement('div');
      thinking.className = 'chat-bubble assistant';
      thinking.textContent = 'Thinking...';
      box.appendChild(thinking);
    }

    box.scrollTop = box.scrollHeight;
  }

  async function sendChatPrompt(rawPrompt) {
    const prompt = String(rawPrompt || '').trim();
    if (!prompt || chatBusy) return;
    chatBusy = true;

    const thread = getActiveThread();
    const effectiveItemId = thread.id === 'general' ? null : (thread.itemId || null);
    const focusedItem = effectiveItemId
      ? (state.items || []).find((i) => i.id === effectiveItemId) || null
      : null;
    const quotePayload = replyToMsg ? { ...replyToMsg } : null;
    replyToMsg = null;

    const input = document.getElementById('chat-input');
    const sendBtn = document.getElementById('btn-chat-send');
    input.value = '';
    sendBtn.disabled = true;

    const optimisticMsg = {
      id: 'tmp',
      role: 'user',
      text: prompt,
      pinnedItemId: focusedItem?.id || null,
      pinnedSource: focusedItem?.source || null,
      pinnedTitle: focusedItem?.title || null,
      quoteText: quotePayload ? quotePayload.text.slice(0, 180) : null,
      at: Date.now(),
    };
    thread.messages = [...(thread.messages || []), optimisticMsg];
    renderChatPanel();

    const res = await sendBg({
      type: 'M365_CHAT_ASK',
      threadId: thread.id,
      prompt,
      pinnedItemId: effectiveItemId,
      replyTo: quotePayload,
    });

    chatBusy = false;
    sendBtn.disabled = false;

    if (res && res.ok && Array.isArray(res.threads)) {
      chatThreads = res.threads;
      if (res.thread?.id) activeThreadId = res.thread.id;
      renderChatPanel();
    } else {
      thread.messages = (thread.messages || []).filter((m) => m.id !== 'tmp');
      renderChatPanel();
      showToast(res?.error || 'Agent chat failed');
    }
  }

  function openChatWithContextQuote({ quoteText, prefill = '', threadId = 'general' }) {
    activeThreadId = threadId;
    replyToMsg = quoteText ? { id: `digest-${Date.now()}`, role: 'assistant', text: quoteText } : null;
    switchTab('chat');
    const inp = document.getElementById('chat-input');
    if (prefill) {
      inp.value = prefill;
      inp.setSelectionRange(0, prefill.length);
    }
    inp.focus();
  }

  function renderDigestPanel() {
    const d = state.digest;
    if (!d) return;

    document.getElementById('kpi-p0').textContent = String(d.counts?.p0 || 0);
    document.getElementById('kpi-p1').textContent = String(d.counts?.p1 || 0);
    document.getElementById('kpi-overdue').textContent = String(d.counts?.overdue || 0);
    document.getElementById('kpi-meetings').textContent = String(d.counts?.meetings || 0);

    const isGenerating = digestBusy || Boolean(d.generating);
    const genBtn = document.getElementById('btn-gen-digest');
    const statusBadge = document.getElementById('digest-ai-status');

    if (isGenerating) {
      statusBadge.className = 'digest-status';
      statusBadge.textContent = 'Generating in background...';
      genBtn.disabled = true;
      genBtn.className = 'btn ghost small';
      genBtn.textContent = 'Working...';
      genBtn.title = 'Generating Executive Briefing in background';
    } else if (d.aiSummary && d.aiSummary.summary) {
      genBtn.disabled = false;
      if (d.aiSummaryUpToDate) {
        statusBadge.className = 'digest-status is-fresh';
        statusBadge.textContent = 'Up to date';
        genBtn.className = 'btn ghost small';
        genBtn.textContent = 'Refresh';
        genBtn.dataset.force = '1';
        genBtn.title = 'No new changes — click to force regenerate';
      } else {
        statusBadge.className = 'digest-status is-stale';
        statusBadge.textContent = 'New updates available';
        genBtn.className = 'btn primary small';
        genBtn.textContent = '✦ Update';
        genBtn.dataset.force = '0';
        genBtn.title = 'New messages/meetings detected — click to refresh summary';
      }
    } else {
      genBtn.disabled = false;
      statusBadge.className = 'digest-status hidden';
      genBtn.className = 'btn primary small';
      genBtn.textContent = '✦ Summary';
      genBtn.dataset.force = '0';
      genBtn.title = 'Generate AI Executive Summary';
    }

    const aiBody = document.getElementById('digest-ai-body');
    const loaderHtml = isGenerating
      ? `<div class="digest-loader"><span class="digest-spinner"></span><span>กำลังสร้าง Executive Briefing ด้วย AI... (สลับไปแท็บอื่นรอได้เลย)</span></div>`
      : '';
    if (d.aiSummary && d.aiSummary.summary) {
      const hl = (d.aiSummary.highlights || [])
        .map((h) => `<li>${escapeHtml(h)}</li>`)
        .join('');
      const acts = (d.aiSummary.nextActions || [])
        .map((a) => `<li>${escapeHtml(a)}</li>`)
        .join('');
      aiBody.innerHTML = `
        ${loaderHtml}
        <div class="${isGenerating ? 'digest-stale-body' : ''}">
        <div class="digest-headline">${escapeHtml(d.aiSummary.headline || 'Executive Briefing')}</div>
        <div>${escapeHtml(d.aiSummary.summary)}</div>
        ${hl ? `<div class="digest-section-title">Highlights</div><ul class="digest-bullets">${hl}</ul>` : ''}
        ${acts ? `<div class="digest-section-title">Next Actions</div><ul class="digest-bullets">${acts}</ul>` : ''}
        </div>
        <div class="digest-ai-foot">
          <span class="hint">Generated ${escapeHtml(formatRelativeTime(d.aiSummary.generatedAt))} via ${escapeHtml(d.aiSummary.provider || 'LLM')}</span>
          <div class="digest-row-actions">
            <button class="btn ghost small" data-digest-act="ask-summary" type="button">Ask</button>
            <button class="btn ghost small" data-digest-act="note-summary" type="button">Note</button>
          </div>
        </div>
      `;

      const summaryBundle = [
        `Executive Briefing: ${d.aiSummary.headline || ''}`,
        d.aiSummary.summary,
        ...(d.aiSummary.nextActions || []).map((a) => `- ${a}`),
      ]
        .filter(Boolean)
        .join('\n')
        .slice(0, 600);

      aiBody.querySelector('[data-digest-act="ask-summary"]').addEventListener('click', () => {
        openChatWithContextQuote({
          quoteText: summaryBundle,
          prefill: '',
          threadId: 'general',
        });
      });

      aiBody.querySelector('[data-digest-act="note-summary"]').addEventListener('click', async () => {
        const res = await sendBg({
          type: 'M365_ADD_NOTE',
          itemId: null,
          text: summaryBundle.slice(0, 400),
          source: 'digest',
        });
        if (res && res.ok) {
          showToast('Saved briefing to General Notes');
          await refresh();
        } else {
          showToast(res?.error || 'Could not save note');
        }
      });
    } else {
      const hasLlm = state.config?.llm?.provider && state.config.llm.provider !== 'none';
      aiBody.innerHTML = loaderHtml || `<p class="hint">${
        hasLlm
          ? 'Click "✦ AI Summary" to generate a Morning/EOD executive briefing.'
          : 'Configure an LLM provider (or Local Relay CLI) in ⚙ Settings to enable AI Executive Summary.'
      }</p>`;
    }

    const meetingsList = document.getElementById('digest-meetings-list');
    const meetings = d.meetings || [];
    meetingsList.innerHTML = '';
    if (meetings.length === 0) {
      const emptyWrap = document.createElement('div');
      emptyWrap.className = 'digest-empty-row';
      emptyWrap.innerHTML = `
        <p class="hint">No meetings captured yet. Open Outlook Calendar once to sync today's schedule.</p>
        <button class="btn ghost small" type="button">Open Calendar</button>
      `;
      emptyWrap.querySelector('button').addEventListener('click', () => {
        chrome.tabs.create({ url: 'https://outlook.cloud.microsoft/calendar/view/week', active: true });
      });
      meetingsList.appendChild(emptyWrap);
    } else {
      const nowMs = Date.now();
      for (const m of meetings) {
        const isPast = Number.isFinite(Number(m.endMs)) && Number(m.endMs) > 0 && Number(m.endMs) < nowMs;
        const startLabel = (m.timeLabel || '').split(/[–-]/)[0]?.trim() || (m.allDay ? 'All day' : '—');
        const row = document.createElement('div');
        row.className = `digest-row${isPast ? ' is-past' : ''}`;
        row.innerHTML = `
          <div class="digest-cal-time">${escapeHtml(startLabel)}</div>
          <div class="digest-row-main">
            <div class="digest-row-title">${escapeHtml(m.title)}</div>
            <div class="digest-row-sub">${escapeHtml(m.timeLabel || '')}${isPast ? ' · Ended' : ''}</div>
          </div>
          <div class="digest-row-actions">
            <button class="btn ghost xs" data-act="prep" type="button" title="Prepare for this meeting with Agent">Prep</button>
          </div>
        `;
        row.querySelector('[data-act="prep"]').addEventListener('click', () => {
          const mtgInfo = `📅 Meeting: ${m.title}${m.timeLabel ? ` (${m.timeLabel})` : ''}${m.rawDetails && m.rawDetails !== m.timeLabel ? ` — ${m.rawDetails}` : ''}`;
          openChatWithContextQuote({
            quoteText: mtgInfo,
            prefill: `ช่วยเตรียมตัวสำหรับประชุม "${m.title}" หน่อย มีเมลหรือแชทไหนที่เกี่ยวข้อง และควรเตรียมประเด็นอะไรบ้าง?`,
            threadId: 'general',
          });
        });
        meetingsList.appendChild(row);
      }
    }

    const topList = document.getElementById('digest-top-list');
    const topItems = d.topItems || [];
    if (topItems.length === 0) {
      topList.innerHTML = '<p class="hint">No active priority items.</p>';
    } else {
      topList.innerHTML = '';
      for (const item of topItems) {
        const pClass = item.priority === 'P0' ? 'p0' : item.priority === 'P1' ? 'p1' : 'p2';
        const row = document.createElement('div');
        row.className = 'digest-row';
        row.innerHTML = `
          <div class="digest-row-main">
            <div class="digest-row-title">
              <span class="badge ${pClass}">${escapeHtml(item.priority)}</span>
              ${item.followUpDue ? `<span class="badge warn">⏰ ${escapeHtml(String(item.followUpOverdueHours))}h</span>` : ''}
              ${escapeHtml(item.title)}
            </div>
            <div class="digest-row-sub">${escapeHtml(item.summary || '')}</div>
          </div>
          <div class="digest-row-actions">
            <button class="btn ghost small" data-act="ask" type="button" title="Ask Agent about this item">Ask</button>
            <button class="btn small" data-act="open" type="button">Open</button>
          </div>
        `;
        row.querySelector('[data-act="ask"]').addEventListener('click', async () => {
          const res = await sendBg({ type: 'M365_CHAT_OPEN_ITEM_THREAD', itemId: item.id });
          if (res && res.ok && res.thread) {
            chatThreads = res.threads || chatThreads;
            activeThreadId = res.thread.id;
            replyToMsg = null;
          }
          switchTab('chat');
          document.getElementById('chat-input').focus();
        });
        row.querySelector('[data-act="open"]').addEventListener('click', async () => {
          const res = await sendBg({ type: 'M365_OPEN_TRIAGE_ITEM', id: item.id });
          if (!res?.ok) showToast(res?.error || 'Could not open item');
          else if (res.via === 'search') showToast(res.note || 'Opened via search');
        });
        topList.appendChild(row);
      }
    }
  }

  function filterItems() {
    const items = state.items || [];
    const rank = { P0: 3, P1: 2, P2: 1, noise: 0 };

    let filtered;
    if (currentFilter === 'active') {
      filtered = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
    } else if (currentFilter === 'P0' || currentFilter === 'P1') {
      filtered = items.filter((i) => i.status === 'active' && i.priority === currentFilter);
    } else if (currentFilter === 'followups') {
      filtered = items.filter((i) => i.status === 'active' && i.followUpDue);
    } else if (currentFilter === 'snoozed') {
      filtered = items.filter((i) => i.status === 'snoozed');
    } else if (currentFilter === 'done') {
      filtered = items.filter((i) => i.status === 'done');
    } else {
      filtered = items;
    }

    const q = inboxSearchQuery.trim().toLowerCase();
    if (q) {
      filtered = filtered.filter((i) => {
        const hay = `${i.title || ''} ${i.sender || ''} ${i.summary || ''} ${i.preview || ''} ${i.reason || ''}`.toLowerCase();
        return hay.includes(q);
      });
    }

    return filtered.sort((a, b) => {
      if (currentFilter === 'active' || currentFilter === 'followups') {
        const diff = (rank[b.priority] || 0) - (rank[a.priority] || 0);
        if (diff !== 0) return diff;
      }
      if (currentFilter === 'followups') {
        return (a.updatedAt || 0) - (b.updatedAt || 0);
      }
      return (b.updatedAt || 0) - (a.updatedAt || 0);
    });
  }

  function renderInbox() {
    renderHeader();
    renderCounts();

    const isInbox = currentMode === 'inbox';
    const isDigest = currentMode === 'digest';
    const isChat = currentMode === 'chat';
    document.getElementById('inbox-controls').classList.toggle('hidden', !isInbox);
    digestPanelEl.classList.toggle('hidden', !isDigest);
    chatPanelEl.classList.toggle('hidden', !isChat);
    itemListEl.classList.toggle('hidden', !isInbox);
    doneToolbarEl.classList.toggle('hidden', !isInbox || currentFilter !== 'done');

    if (isChat) {
      emptyStateEl.classList.add('hidden');
      renderChatPanel();
      return;
    }

    if (isDigest) {
      emptyStateEl.classList.add('hidden');
      renderDigestPanel();
      return;
    }

    const visible = filterItems();
    itemListEl.innerHTML = '';
    if (visible.length === 0) {
      emptyStateEl.classList.remove('hidden');
      document.getElementById('empty-desc').textContent =
        currentFilter === 'followups'
          ? 'No overdue unreplied items right now.'
          : 'Keep your Teams or Outlook Web tab open — incoming unread messages will be triaged here automatically.';
      return;
    }
    emptyStateEl.classList.add('hidden');

    const hasLlm = state.config?.llm?.provider && state.config.llm.provider !== 'none';

    for (const item of visible) {
      const pClass = item.priority === 'P0' ? 'p0' : item.priority === 'P1' ? 'p1' : 'p2';
      const card = document.createElement('article');
      card.className = `card ${pClass}`;
      card.dataset.id = item.id;

      const snoozeInfo =
        item.status === 'snoozed' && item.snoozeUntil
          ? ` · wakes ${new Date(item.snoozeUntil).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`
          : '';
      const itemNotes = Array.isArray(item.notes) ? item.notes : [];
      const itemThread = chatThreads.find((t) => t.id === `item:${item.id}`);
      const threadMsgCount = Array.isArray(itemThread?.messages) ? itemThread.messages.length : 0;
      const noteFormOpen = openCardNoteIds.has(item.id);
      const draftText = (item.suggestedReply || '').trim();
      const hasDraftText = Boolean(draftText);
      const draftEditorOpen = openCardDraftIds.has(item.id);
      const moreOpen = openMoreMenuId === item.id;
      const sourceLabel = item.source === 'teams' ? 'Teams' : 'Outlook';
      const bylineParts = [];
      // items stored before the icon-glyph fix may hold a Fluent icon (Private Use Area) as sender
      const sender = String(item.sender || '').replace(/[\uE000-\uF8FF\u200B-\u200D\u2060\uFEFF]/g, '').trim();
      if (sender && sender !== item.title) bylineParts.push(sender);
      if (item.reason) bylineParts.push(item.reason);

      card.innerHTML = `
        <div class="card-meta">
          <div class="badges">
            <span class="badge ${pClass}">${escapeHtml(item.priority)}</span>
            <span class="meta-src">${sourceLabel}</span>
            ${item.isVip ? '<span class="badge vip">VIP</span>' : ''}
            ${item.readUnreplied && !item.unread ? '<span class="badge unreplied" title="Opened in Teams, waiting for your reply">Unreplied</span>' : ''}
            ${item.followUpDue ? `<span class="badge warn">${escapeHtml(String(item.followUpOverdueHours))}h due</span>` : ''}
            ${item.missedDuringMeeting ? '<span class="badge meeting">In Meeting</span>' : ''}
            ${threadMsgCount > 0 ? `<span class="badge src">${threadMsgCount} chat</span>` : ''}
          </div>
          <span class="time">${escapeHtml(formatRelativeTime(item.updatedAt))}${escapeHtml(snoozeInfo)}</span>
        </div>
        <div>
          <button class="card-title-btn" data-act="open" type="button" title="Open in ${sourceLabel}">
            ${escapeHtml(item.title)}<span class="card-title-ext" aria-hidden="true">↗</span>
          </button>
        </div>
        ${bylineParts.length > 0 ? `<div class="card-byline">${escapeHtml(bylineParts.join(' · '))}</div>` : ''}
        <div class="card-summary">${escapeHtml(item.summary || item.preview)}</div>
        ${
          itemNotes.length > 0 || noteFormOpen
            ? `<div class="card-notes">
                ${itemNotes
                  .map(
                    (n) =>
                      `<div class="note-chip"><span class="note-text">${escapeHtml(n.text)}</span><button class="note-del" data-del-note="${escapeHtml(n.id)}" type="button" title="Delete note">✕</button></div>`
                  )
                  .join('')}
                <form class="note-form ${noteFormOpen ? '' : 'hidden'}" data-card-note-form="1">
                  <input type="text" placeholder="Add a note for this item (Agent remembers it)..." />
                  <button class="btn primary small" type="submit">Save</button>
                </form>
              </div>`
            : ''
        }
        ${
          hasDraftText && !draftEditorOpen
            ? `<div class="draft-preview-bar">
                <div class="draft-preview-copy" title="${escapeHtml(draftText)}">
                  <strong>Draft:</strong>${escapeHtml(draftText)}
                </div>
                <div class="draft-preview-acts">
                  <button class="btn primary xs" data-act="insert-preview" type="button">Insert</button>
                  <button class="btn ghost xs" data-act="toggle-draft" type="button">Edit</button>
                </div>
              </div>`
            : ''
        }
        ${
          draftEditorOpen
            ? `<div class="draft-box">
                <div class="draft-label">
                  <span>Draft Reply · never auto-sent</span>
                  <div class="draft-label-actions">
                    ${hasLlm ? `<button class="link-btn" data-act="regen" type="button">✦ AI Draft</button>` : ''}
                    <button class="link-btn" data-act="close-draft" type="button">Collapse</button>
                  </div>
                </div>
                <textarea class="draft-input" rows="2" placeholder="${
                  hasLlm ? 'Click ✦ AI Draft or type a quick reply...' : 'Type a quick reply (or configure an LLM in Settings)...'
                }">${escapeHtml(item.suggestedReply || '')}</textarea>
                <div class="draft-foot">
                  ${
                    hasLlm
                      ? `<div class="refine-row">
                           <button class="refine-pill" data-refine="Make the reply shorter and more concise." type="button">Shorter</button>
                           <button class="refine-pill" data-refine="Make the reply polite and professional." type="button">Polite</button>
                           <button class="refine-pill" data-refine="Write a brief acknowledgement that I received this and will follow up." type="button">Quick Ack</button>
                         </div>`
                      : '<span></span>'
                  }
                  <button class="btn primary small" data-act="insert" type="button">Insert Draft</button>
                </div>
              </div>`
            : ''
        }
        <div class="card-actions">
          <div class="card-actions-left">
            ${
              !draftEditorOpen && !hasDraftText
                ? `<button class="btn primary small" data-act="${hasLlm ? 'quick-draft' : 'toggle-draft'}" type="button">${hasLlm ? '✦ Draft' : 'Reply'}</button>`
                : ''
            }
            <button class="btn small" data-act="ask" type="button">Ask AI</button>
          </div>
          <div class="card-actions-right">
            ${
              item.status !== 'done'
                ? `<button class="icon-btn sm ghost" data-act="snooze" type="button" title="Snooze 1 hour" aria-label="Snooze 1 hour">
                     <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15 14"/></svg>
                   </button>
                   <button class="icon-btn sm ghost" data-act="done" type="button" title="Mark as done" aria-label="Mark done">
                     <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
                   </button>`
                : `<button class="btn ghost xs" data-act="reopen" type="button">Reopen</button>`
            }
            <div class="card-more-wrap">
              <button class="icon-btn sm ghost" data-act="more" type="button" title="More actions" aria-label="More actions" aria-expanded="${moreOpen ? 'true' : 'false'}">
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="5" cy="12" r="1.4"/><circle cx="12" cy="12" r="1.4"/><circle cx="19" cy="12" r="1.4"/></svg>
              </button>
              ${
                moreOpen
                  ? `<div class="card-more-menu" role="menu">
                      <button class="menu-item" data-act="open-menu" type="button">Open in ${sourceLabel} ↗</button>
                      <button class="menu-item" data-act="toggle-draft" type="button">${hasDraftText ? 'Edit draft' : 'Write reply'}</button>
                      <button class="menu-item" data-act="note" type="button">${noteFormOpen ? 'Hide note form' : 'Add note'}</button>
                      <button class="menu-item danger" data-act="mute" type="button">Mute sender / room</button>
                    </div>`
                  : ''
              }
            </div>
          </div>
        </div>
      `;

      const draftEl = card.querySelector('.draft-input');

      const openHandler = async () => {
        openMoreMenuId = null;
        const res = await sendBg({ type: 'M365_OPEN_TRIAGE_ITEM', id: item.id });
        if (!res?.ok) showToast(res?.error || 'Could not open item');
        else if (res.via === 'search') showToast(res.note || 'Opened via search');
      };
      card.querySelectorAll('[data-act="open"], [data-act="open-menu"]').forEach((btn) => {
        btn.addEventListener('click', openHandler);
      });

      const moreBtn = card.querySelector('[data-act="more"]');
      if (moreBtn) {
        moreBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          openMoreMenuId = openMoreMenuId === item.id ? null : item.id;
          renderInbox();
        });
      }

      card.querySelectorAll('[data-act="toggle-draft"]').forEach((btn) => {
        btn.addEventListener('click', () => {
          openMoreMenuId = null;
          openCardDraftIds.add(item.id);
          renderInbox();
          const ta = itemListEl.querySelector(`article[data-id="${CSS.escape(item.id)}"] .draft-input`);
          if (ta) ta.focus();
        });
      });

      const closeDraftBtn = card.querySelector('[data-act="close-draft"]');
      if (closeDraftBtn) {
        closeDraftBtn.addEventListener('click', () => {
          openCardDraftIds.delete(item.id);
          renderInbox();
        });
      }

      const insertPreviewBtn = card.querySelector('[data-act="insert-preview"]');
      if (insertPreviewBtn) {
        insertPreviewBtn.addEventListener('click', async () => {
          const res = await sendBg({ type: 'M365_INSERT_DRAFT', id: item.id, text: draftText });
          showToast(res.ok ? res.note || 'Draft inserted' : res.error || 'Insert failed');
        });
      }

      const quickDraftBtn = card.querySelector('[data-act="quick-draft"]');
      if (quickDraftBtn) {
        quickDraftBtn.addEventListener('click', async () => {
          openCardDraftIds.add(item.id);
          quickDraftBtn.textContent = 'Drafting...';
          quickDraftBtn.disabled = true;
          const res = await sendBg({ type: 'M365_REGENERATE_DRAFT', id: item.id });
          if (res.ok && res.item) {
            showToast('Draft ready');
            await refresh();
          } else {
            quickDraftBtn.disabled = false;
            quickDraftBtn.textContent = '✦ Draft';
            renderInbox();
            showToast(res.error || 'Draft generation failed');
          }
        });
      }

      card.querySelector('[data-act="ask"]').addEventListener('click', async () => {
        const res = await sendBg({ type: 'M365_CHAT_OPEN_ITEM_THREAD', itemId: item.id });
        if (res && res.ok && res.thread) {
          chatThreads = res.threads || chatThreads;
          activeThreadId = res.thread.id;
          replyToMsg = null;
        }
        switchTab('chat');
        document.getElementById('chat-input').focus();
      });

      const noteBtn = card.querySelector('[data-act="note"]');
      if (noteBtn) {
        noteBtn.addEventListener('click', () => {
          openMoreMenuId = null;
          if (openCardNoteIds.has(item.id)) {
            openCardNoteIds.delete(item.id);
          } else {
            openCardNoteIds.add(item.id);
          }
          renderInbox();
          const inp = itemListEl.querySelector(`article[data-id="${CSS.escape(item.id)}"] [data-card-note-form] input`);
          if (inp) inp.focus();
        });
      }

      card.querySelectorAll('[data-del-note]').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const res = await sendBg({
            type: 'M365_DELETE_NOTE',
            itemId: item.id,
            noteId: btn.dataset.delNote,
          });
          if (res && res.ok) {
            showToast('Note removed');
            await refresh();
          }
        });
      });

      const cardNoteForm = card.querySelector('[data-card-note-form]');
      if (cardNoteForm) {
        cardNoteForm.addEventListener('submit', async (e) => {
          e.preventDefault();
          const inp = cardNoteForm.querySelector('input');
          const text = (inp?.value || '').trim();
          if (!text) return;
          const res = await sendBg({
            type: 'M365_ADD_NOTE',
            itemId: item.id,
            text,
            source: 'user',
          });
          if (res && res.ok) {
            openCardNoteIds.delete(item.id);
            showToast('Note saved');
            await refresh();
          } else {
            showToast(res?.error || 'Could not save note');
          }
        });
      }

      const insertBtn = card.querySelector('[data-act="insert"]');
      if (insertBtn && draftEl) {
        insertBtn.addEventListener('click', async () => {
          const text = draftEl.value.trim();
          if (!text) {
            showToast('Write or generate a draft first');
            return;
          }
          const res = await sendBg({ type: 'M365_INSERT_DRAFT', id: item.id, text });
          showToast(res.ok ? res.note || 'Draft inserted' : res.error || 'Insert failed');
        });
      }

      const regenBtn = card.querySelector('[data-act="regen"]');
      if (regenBtn) {
        regenBtn.addEventListener('click', async () => {
          regenBtn.textContent = 'Drafting...';
          regenBtn.disabled = true;
          const res = await sendBg({ type: 'M365_REGENERATE_DRAFT', id: item.id });
          regenBtn.disabled = false;
          regenBtn.textContent = '✦ AI Draft';
          if (res.ok && res.item) {
            draftEl.value = res.item.suggestedReply || '';
            showToast('Draft updated');
            await refresh();
          } else {
            showToast(res.error || 'Draft generation failed');
          }
        });
      }

      card.querySelectorAll('[data-refine]').forEach((pill) => {
        pill.addEventListener('click', async () => {
          const orig = pill.textContent;
          pill.disabled = true;
          pill.textContent = '...';
          const res = await sendBg({
            type: 'M365_REFINE_DRAFT',
            id: item.id,
            instruction: pill.dataset.refine,
          });
          pill.disabled = false;
          pill.textContent = orig;
          if (res.ok && res.item) {
            draftEl.value = res.item.suggestedReply || '';
            showToast('Draft refined');
          } else {
            showToast(res.error || 'Refine failed');
          }
        });
      });

      const snoozeBtn = card.querySelector('[data-act="snooze"]');
      if (snoozeBtn) {
        snoozeBtn.addEventListener('click', async () => {
          await sendBg({
            type: 'M365_UPDATE_ITEM_STATUS',
            id: item.id,
            status: 'snoozed',
            snoozeMinutes: 60,
          });
          showToast('Snoozed for 1 hour');
          await refresh();
        });
      }

      const doneBtn = card.querySelector('[data-act="done"]');
      if (doneBtn) {
        doneBtn.addEventListener('click', async () => {
          await sendBg({ type: 'M365_UPDATE_ITEM_STATUS', id: item.id, status: 'done' });
          await refresh();
        });
      }

      const reopenBtn = card.querySelector('[data-act="reopen"]');
      if (reopenBtn) {
        reopenBtn.addEventListener('click', async () => {
          await sendBg({ type: 'M365_UPDATE_ITEM_STATUS', id: item.id, status: 'active' });
          await refresh();
        });
      }

      const muteBtn = card.querySelector('[data-act="mute"]');
      if (muteBtn) muteBtn.addEventListener('click', async () => {
        openMoreMenuId = null;
        await sendBg({ type: 'M365_MUTE_ROOM', id: item.id });
        showToast(`Muted "${item.title}"`);
        await refresh();
      });

      itemListEl.appendChild(card);
    }
  }

  function populateSettingsForm(cfg) {
    const c = normalizeProactiveConfig(cfg);
    document.getElementById('cfg-enabled').checked = c.enabled;
    document.getElementById('cfg-notifyP0').checked = c.notifyP0;
    document.getElementById('cfg-notifyP1').checked = c.notifyP1;
    document.getElementById('cfg-protectTabs').checked = c.protectTabs;
    document.getElementById('cfg-watchTeams').checked = c.watchTeams;
    document.getElementById('cfg-watchOutlook').checked = c.watchOutlook;

    document.getElementById('cfg-relay-enabled').checked = c.relay.enabled;
    document.getElementById('cfg-relay-url').value = c.relay.url;
    document.getElementById('cfg-relay-token').value = c.relay.token || '';

    document.getElementById('cfg-llm-provider').value = c.llm.provider;
    document.getElementById('cfg-llm-endpoint').value = c.llm.endpoint;
    document.getElementById('cfg-llm-model').value = c.llm.model;
    document.getElementById('cfg-llm-apikey').value = c.llm.apiKey;
    document.getElementById('cfg-replyLanguage').value = c.replyLanguage;
    document.getElementById('cfg-llm-instructions').value = c.llm.customInstructions;

    if (c.llm.provider === 'relay') {
      syncRelayPickerFromModelInput(c.llm.model || 'auto');
    } else {
      syncRelayPickerFromModelInput('auto');
    }

    document.getElementById('cfg-followup-hours').value = String(c.followUpHours);
    document.getElementById('cfg-followup-reminder').checked = c.followUpReminder;
    document.getElementById('cfg-track-read-unreplied-teams').checked = c.trackReadUnrepliedTeams;
    document.getElementById('cfg-auto-clear-replied-teams').checked = c.autoClearRepliedTeams;
    document.getElementById('cfg-meeting-dnd').checked = c.meetingAwareDnd;
    document.getElementById('cfg-digest-morning').checked = c.digest.morningEnabled;
    document.getElementById('cfg-digest-morning-time').value = c.digest.morningTime;
    document.getElementById('cfg-digest-eod').checked = c.digest.eodEnabled;
    document.getElementById('cfg-digest-eod-time').value = c.digest.eodTime;

    document.getElementById('cfg-vipList').value = c.vipList.join('\n');
    document.getElementById('cfg-urgentKeywords').value = c.urgentKeywords.join(', ');
    document.getElementById('cfg-mutedRooms').value = c.mutedRooms.join('\n');

    document.getElementById('cfg-quiet-enabled').checked = c.quietHours.enabled;
    document.getElementById('cfg-quiet-start').value = c.quietHours.start;
    document.getElementById('cfg-quiet-end').value = c.quietHours.end;
    document.getElementById('cfg-quiet-vip').checked = c.quietHours.allowVipBreakthrough;

    toggleLlmFieldsVisibility();
  }

  function readSettingsForm() {
    const provider = document.getElementById('cfg-llm-provider').value;
    const model =
      provider === 'relay'
        ? buildRelayModelString()
        : document.getElementById('cfg-llm-model').value.trim();
    const endpoint =
      provider === 'relay'
        ? LLM_PRESETS.relay.endpoint
        : document.getElementById('cfg-llm-endpoint').value.trim();

    return {
      enabled: document.getElementById('cfg-enabled').checked,
      notifyP0: document.getElementById('cfg-notifyP0').checked,
      notifyP1: document.getElementById('cfg-notifyP1').checked,
      protectTabs: document.getElementById('cfg-protectTabs').checked,
      watchTeams: document.getElementById('cfg-watchTeams').checked,
      watchOutlook: document.getElementById('cfg-watchOutlook').checked,
      replyLanguage: document.getElementById('cfg-replyLanguage').value,
      vipList: parseListInput(document.getElementById('cfg-vipList').value),
      urgentKeywords: parseListInput(document.getElementById('cfg-urgentKeywords').value),
      mutedRooms: parseListInput(document.getElementById('cfg-mutedRooms').value),
      relay: {
        enabled: document.getElementById('cfg-relay-enabled').checked,
        url: document.getElementById('cfg-relay-url').value.trim() || 'ws://127.0.0.1:3865/ws',
        token: document.getElementById('cfg-relay-token').value.trim(),
      },
      followUpHours: Number(document.getElementById('cfg-followup-hours').value) || 2,
      followUpReminder: document.getElementById('cfg-followup-reminder').checked,
      trackReadUnrepliedTeams: document.getElementById('cfg-track-read-unreplied-teams').checked,
      autoClearRepliedTeams: document.getElementById('cfg-auto-clear-replied-teams').checked,
      meetingAwareDnd: document.getElementById('cfg-meeting-dnd').checked,
      digest: {
        morningEnabled: document.getElementById('cfg-digest-morning').checked,
        morningTime: document.getElementById('cfg-digest-morning-time').value || '09:00',
        eodEnabled: document.getElementById('cfg-digest-eod').checked,
        eodTime: document.getElementById('cfg-digest-eod-time').value || '17:30',
      },
      quietHours: {
        enabled: document.getElementById('cfg-quiet-enabled').checked,
        start: document.getElementById('cfg-quiet-start').value || '20:00',
        end: document.getElementById('cfg-quiet-end').value || '08:30',
        allowVipBreakthrough: document.getElementById('cfg-quiet-vip').checked,
      },
      llm: {
        provider,
        endpoint,
        model,
        apiKey: provider === 'relay' ? '' : document.getElementById('cfg-llm-apikey').value.trim(),
        customInstructions: document.getElementById('cfg-llm-instructions').value.trim(),
      },
    };
  }

  async function maybeRequestHostPermission(endpoint) {
    if (!endpoint) return true;
    try {
      const origin = `${new URL(endpoint).origin}/*`;
      const has = await chrome.permissions.contains({ origins: [origin] });
      if (has) return true;
      return await chrome.permissions.request({ origins: [origin] });
    } catch {
      return true;
    }
  }

  function showSettingsView(open) {
    viewInbox.classList.toggle('hidden', open);
    viewSettings.classList.toggle('hidden', !open);
    if (open) {
      populateSettingsForm(state.config);
      document.getElementById('test-llm-result').textContent = '';
      document.getElementById('relay-probe-result').textContent = '';
      document.getElementById('relay-logs-box').classList.add('hidden');
      refreshRelayControl();
    }
  }

  async function refresh() {
    const [res, chatRes] = await Promise.all([
      sendBg({ type: 'M365_GET_INBOX' }),
      sendBg({ type: 'M365_CHAT_LIST_THREADS' }),
    ]);
    if (res && res.items) {
      state = res;
      if (Array.isArray(res.status?.relay?.installedClis)) {
        detectedClis = res.status.relay.installedClis;
      }
    }
    if (chatRes && Array.isArray(chatRes.threads)) {
      chatThreads = chatRes.threads;
      if (!chatThreads.some((t) => t.id === activeThreadId)) {
        activeThreadId = 'general';
      }
    }
    if (chatRes && Array.isArray(chatRes.generalNotes)) {
      generalNotes = chatRes.generalNotes;
    }
    renderInbox();
  }

  // ---- Event Bindings ----

  document.getElementById('primary-nav').addEventListener('click', (e) => {
    const btn = e.target.closest('.pnav-btn');
    if (!btn) return;
    switchTab(btn.dataset.mode);
  });

  document.getElementById('filter-tabs').addEventListener('click', (e) => {
    const btn = e.target.closest('.sfilter');
    if (!btn) return;
    switchTab(btn.dataset.filter);
  });

  const searchInputEl = document.getElementById('inbox-search');
  const searchClearBtn = document.getElementById('btn-search-clear');
  if (searchInputEl && searchClearBtn) {
    searchInputEl.addEventListener('input', () => {
      inboxSearchQuery = searchInputEl.value;
      searchClearBtn.classList.toggle('hidden', !inboxSearchQuery);
      renderInbox();
    });
    searchClearBtn.addEventListener('click', () => {
      inboxSearchQuery = '';
      searchInputEl.value = '';
      searchClearBtn.classList.add('hidden');
      renderInbox();
      searchInputEl.focus();
    });
  }

  document.querySelectorAll('[data-kpi-filter]').forEach((btn) => {
    btn.addEventListener('click', () => {
      switchTab(btn.dataset.kpiFilter);
    });
  });

  document.addEventListener('click', (e) => {
    if (openMoreMenuId && !e.target.closest('.card-more-wrap')) {
      openMoreMenuId = null;
      renderInbox();
    }
  });

  document.getElementById('btn-theme')?.addEventListener('click', () => {
    const next = document.documentElement.dataset.theme === 'light' ? 'dark' : 'light';
    applyTheme(next);
    chrome.storage?.local?.set({ [THEME_STORAGE_KEY]: next });
  });

  document.getElementById('btn-scan').addEventListener('click', async () => {
    const scanBtn = document.getElementById('btn-scan');
    scanBtn.classList.add('is-spinning');
    setTimeout(() => scanBtn.classList.remove('is-spinning'), 900);
    const res = await sendBg({ type: 'M365_TRIGGER_SCAN', autoOpen: true });
    if (!res) {
      showToast('Scan failed');
      return;
    }
    if (res.disabled) {
      showToast('Proactive Agent is paused — enable in ⚙ Settings');
    } else if (Array.isArray(res.opened) && res.opened.length > 0) {
      const openedNames = res.opened.join(' & ');
      showToast(
        res.tabsPinged > 0
          ? `Opened ${openedNames} · Scanning ${res.tabsPinged} open tab(s)...`
          : `Opened ${openedNames} in background — scanning shortly...`
      );
      setTimeout(refresh, 4500);
    } else if (res.tabsPinged > 0) {
      const cleanedNote = res.cleanedStale > 0 ? ` · Cleaned ${res.cleanedStale} old/canceled invite(s)` : '';
      showToast(
        (res.reconnected
          ? `Reconnected & scanning ${res.tabsPinged} tab(s)...`
          : `Scanning ${res.tabsPinged} tab(s)...`) + cleanedNote
      );
    } else if (res.woken > 0) {
      showToast(`Waking ${res.woken} sleeping tab(s) to scan...`);
      setTimeout(refresh, 4500);
    } else if (res.foundTabs > 0) {
      showToast('Teams/Outlook tab is still loading — retrying shortly...');
      setTimeout(refresh, 3500);
    } else {
      showToast('Watch Teams & Outlook are both off in ⚙ Settings');
    }
    setTimeout(refresh, 1400);
  });

  document.getElementById('btn-settings').addEventListener('click', () => {
    const isCurrentlyOpen = !viewSettings.classList.contains('hidden');
    showSettingsView(!isCurrentlyOpen);
  });

  document.getElementById('btn-back').addEventListener('click', () => showSettingsView(false));

  document.getElementById('btn-clear-done').addEventListener('click', async () => {
    await sendBg({ type: 'M365_CLEAR_DONE' });
    showToast('Cleared done items');
    await refresh();
  });

  document.getElementById('btn-empty-teams').addEventListener('click', () => {
    chrome.tabs.create({ url: 'https://teams.cloud.microsoft/' });
  });
  document.getElementById('btn-empty-outlook').addEventListener('click', () => {
    chrome.tabs.create({ url: 'https://outlook.cloud.microsoft/mail/' });
  });

  // Chat bindings (Single Unified Picker, Read Full, Notes, Quote-Reply)
  document.getElementById('chat-context-select').addEventListener('change', async (e) => {
    const val = String(e.target.value || 'thread:general');
    replyToMsg = null;
    if (val === 'thread:general') {
      activeThreadId = 'general';
      renderChatPanel();
      return;
    }
    if (val.startsWith('item:')) {
      const itemId = val.slice(5);
      const res = await sendBg({ type: 'M365_CHAT_OPEN_ITEM_THREAD', itemId });
      if (res && res.ok && res.thread) {
        chatThreads = res.threads || chatThreads;
        activeThreadId = res.thread.id;
        renderChatPanel();
      }
      return;
    }
    if (val.startsWith('thread:')) {
      activeThreadId = val.slice(7) || 'general';
      renderChatPanel();
    }
  });

  document.getElementById('btn-chat-new-thread').addEventListener('click', async () => {
    const res = await sendBg({ type: 'M365_CHAT_CREATE_THREAD', title: 'New Thread' });
    if (res && res.ok && res.thread) {
      chatThreads = res.threads || chatThreads;
      activeThreadId = res.thread.id;
      replyToMsg = null;
      renderChatPanel();
      document.getElementById('chat-input').focus();
      showToast('New topic thread created');
    }
  });

  document.getElementById('btn-chat-clear').addEventListener('click', async () => {
    const res = await sendBg({ type: 'M365_CHAT_CLEAR_THREAD', threadId: activeThreadId });
    if (res && res.ok && Array.isArray(res.threads)) {
      chatThreads = res.threads;
    }
    replyToMsg = null;
    renderChatPanel();
    showToast('Conversation cleared');
  });

  document.getElementById('btn-chat-delete-thread').addEventListener('click', async () => {
    if (activeThreadId === 'general') return;
    const res = await sendBg({ type: 'M365_CHAT_DELETE_THREAD', threadId: activeThreadId });
    if (res && res.ok && Array.isArray(res.threads)) {
      chatThreads = res.threads;
      activeThreadId = 'general';
      replyToMsg = null;
      renderChatPanel();
      showToast('Conversation deleted');
    }
  });

  document.getElementById('btn-chat-open-item').addEventListener('click', async () => {
    const thread = getActiveThread();
    if (!thread.itemId) return;
    const res = await sendBg({ type: 'M365_OPEN_TRIAGE_ITEM', id: thread.itemId });
    if (!res?.ok) showToast(res?.error || 'Could not open item');
    else if (res.via === 'search') showToast(res.note || 'Opened via search');
  });

  document.getElementById('btn-chat-read-full').addEventListener('click', async () => {
    const thread = getActiveThread();
    if (!thread.itemId || readingFullContext) return;
    readingFullContext = true;
    renderChatPanel();
    const res = await sendBg({ type: 'M365_FETCH_ITEM_CONTEXT', id: thread.itemId });
    readingFullContext = false;
    if (res && res.ok) {
      showToast(
        res.messageCount > 1
          ? `Loaded ${res.messageCount} messages (${res.charCount} chars)`
          : `Loaded full email (${res.charCount} chars)`
      );
      await refresh();
    } else {
      renderChatPanel();
      showToast(res?.error || 'Could not read full context from tab');
    }
  });

  document.getElementById('btn-chat-toggle-note').addEventListener('click', () => {
    const form = document.getElementById('chat-note-form');
    form.classList.toggle('hidden');
    const fc = document.getElementById('chat-focus-card');
    if (fc && !form.classList.contains('hidden')) {
      fc.classList.remove('slim');
      document.getElementById('chat-note-input').focus();
    }
  });

  document.getElementById('chat-note-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const inp = document.getElementById('chat-note-input');
    const text = inp.value.trim();
    if (!text) return;
    const thread = getActiveThread();
    const noteItemId = thread.id === 'general' ? null : (thread.itemId || null);
    const res = await sendBg({
      type: 'M365_ADD_NOTE',
      itemId: noteItemId,
      text,
      source: 'user',
    });
    if (res && res.ok) {
      inp.value = '';
      document.getElementById('chat-note-form').classList.add('hidden');
      showToast('Note saved');
      await refresh();
    } else {
      showToast(res?.error || 'Could not save note');
    }
  });

  document.getElementById('btn-chat-cancel-reply').addEventListener('click', () => {
    replyToMsg = null;
    renderReplyBar();
  });

  document.getElementById('chat-quick-chips').addEventListener('click', (e) => {
    const btn = e.target.closest('.qchip');
    if (!btn) return;
    sendChatPrompt(btn.dataset.prompt);
  });

  document.getElementById('chat-form').addEventListener('submit', (e) => {
    e.preventDefault();
    sendChatPrompt(document.getElementById('chat-input').value);
  });

  document.getElementById('chat-input').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      sendChatPrompt(e.currentTarget.value);
    }
  });

  // Digest binding (uses smart fingerprint cache; persists loader across tab switches & refreshes)
  document.getElementById('btn-gen-digest').addEventListener('click', async (e) => {
    if (digestBusy || state.digest?.generating) return;
    const btn = e.currentTarget;
    const force = btn.dataset.force === '1';
    digestBusy = true;
    renderCounts();
    renderDigestPanel();
    try {
      const res = await sendBg({ type: 'M365_GENERATE_DIGEST_AI', force });
      digestBusy = false;
      if (res && res.ok) {
        if (!res.inProgress) {
          showToast(res.cached ? 'Already up to date (no new changes)' : 'Executive summary updated');
        }
        await refresh();
      } else {
        await refresh();
        showToast(res?.error || 'Could not generate AI summary');
      }
    } catch (err) {
      digestBusy = false;
      await refresh();
      showToast(err instanceof Error ? err.message : 'Could not generate AI summary');
    }
  });

  // Relay control bindings
  document.getElementById('btn-relay-start').addEventListener('click', async () => {
    showToast('Starting Local Relay...');
    const res = await sendBg({
      type: 'M365_RELAY_CONTROL',
      action: 'start',
      url: document.getElementById('cfg-relay-url').value.trim(),
    });
    if (res) renderRelayControlStatus(res);
    showToast(res?.running ? 'Local Relay started' : res?.error || 'Could not start Relay');
  });

  document.getElementById('btn-relay-stop').addEventListener('click', async () => {
    showToast('Stopping Local Relay...');
    const res = await sendBg({
      type: 'M365_RELAY_CONTROL',
      action: 'stop',
      url: document.getElementById('cfg-relay-url').value.trim(),
    });
    if (res) renderRelayControlStatus(res);
    showToast(res?.running ? res?.error || 'Could not stop Relay' : 'Local Relay stopped');
  });

  document.getElementById('btn-relay-restart').addEventListener('click', async () => {
    showToast('Restarting Local Relay...');
    const res = await sendBg({
      type: 'M365_RELAY_CONTROL',
      action: 'restart',
      url: document.getElementById('cfg-relay-url').value.trim(),
    });
    if (res) renderRelayControlStatus(res);
    showToast(res?.running ? 'Local Relay restarted' : res?.error || 'Restart failed');
  });

  document.getElementById('cfg-relay-autostart').addEventListener('change', async (e) => {
    const enable = e.target.checked;
    const res = await sendBg({
      type: 'M365_RELAY_CONTROL',
      action: enable ? 'enable_autostart' : 'disable_autostart',
      url: document.getElementById('cfg-relay-url').value.trim(),
    });
    if (res) renderRelayControlStatus(res);
    showToast(enable ? 'Auto-start on login enabled' : 'Auto-start disabled');
  });

  document.getElementById('btn-relay-logs').addEventListener('click', async () => {
    const logsBox = document.getElementById('relay-logs-box');
    if (!logsBox.classList.contains('hidden')) {
      logsBox.classList.add('hidden');
      return;
    }
    const res = await sendBg({ type: 'M365_RELAY_CONTROL', action: 'logs', lines: 35 });
    logsBox.textContent =
      res?.ok && Array.isArray(res.lines) && res.lines.length > 0
        ? res.lines.join('\n')
        : res?.error || '(No logs yet)';
    logsBox.classList.remove('hidden');
  });

  document.getElementById('relay-onboard').addEventListener('click', async (e) => {
    const btn = e.target.closest('[data-onboard]');
    if (!btn) return;
    btn.disabled = true;
    const action = btn.dataset.onboard;
    try {
      if (action === 'start') {
        document.getElementById('btn-relay-start').click();
        return;
      }
      if (action === 'connect') {
        const cfg = readSettingsForm();
        cfg.relay.enabled = true;
        document.getElementById('cfg-relay-enabled').checked = true;
        const res = await sendBg({ type: 'M365_SAVE_PROACTIVE_CONFIG', config: cfg });
        if (res?.ok) state.config = res.config;
        await new Promise((r) => setTimeout(r, 1200)); // let the WebSocket handshake finish
        await refresh();
      }
      if (action === 'use-llm') {
        document.getElementById('btn-use-relay-llm').click();
        showToast('Relay CLI selected — press Save to keep it');
      }
      await refreshRelayControl();
    } finally {
      btn.disabled = false;
    }
  });

  document.getElementById('btn-copy-setup-cmd').addEventListener('click', async () => {
    const val = document.getElementById('relay-setup-cmd').value;
    await navigator.clipboard.writeText(val).catch(() => {});
    showToast('Setup command copied');
  });

  document.getElementById('btn-probe-relay').addEventListener('click', async () => {
    const resEl = document.getElementById('relay-probe-result');
    resEl.className = 'test-result';
    resEl.textContent = 'Checking...';
    const res = await refreshRelayControl();
    if (res && res.running) {
      resEl.classList.add('ok');
      const clis = (res.installedClis || []).join(', ') || 'none';
      resEl.textContent = `Running · CLIs: ${clis}`;
    } else {
      resEl.classList.add('err');
      resEl.textContent = 'Relay stopped';
    }
  });

  document.getElementById('btn-use-relay-llm').addEventListener('click', () => {
    const preset = LLM_PRESETS.relay;
    document.getElementById('cfg-relay-enabled').checked = true;
    document.getElementById('cfg-llm-provider').value = 'relay';
    document.getElementById('cfg-llm-endpoint').value = preset.endpoint;
    document.getElementById('cfg-llm-model').value = preset.defaultModel;
    document.getElementById('cfg-llm-apikey').value = '';
    syncRelayPickerFromModelInput(preset.defaultModel);
    toggleLlmFieldsVisibility();
    showToast('Switched LLM to Local Relay CLI (save to apply)');
  });

  // Subscription Brand & Model Picker bindings
  document.getElementById('cfg-relay-brand').addEventListener('change', (e) => {
    populateRelayModelPresets(e.target.value, '');
  });

  document.getElementById('cfg-relay-model-preset').addEventListener('change', (e) => {
    const isCustom = e.target.value === '__custom__';
    document.getElementById('relay-custom-model-wrap').classList.toggle('hidden', !isCustom);
    document.getElementById('cfg-llm-model').value = buildRelayModelString();
  });

  document.getElementById('cfg-relay-custom-model').addEventListener('input', () => {
    document.getElementById('cfg-llm-model').value = buildRelayModelString();
  });

  document.getElementById('cfg-llm-provider').addEventListener('change', (e) => {
    const provider = e.target.value;
    const preset = LLM_PRESETS[provider] || LLM_PRESETS.none;
    document.getElementById('cfg-llm-endpoint').value = preset.endpoint;
    document.getElementById('cfg-llm-model').value = preset.defaultModel;
    if (provider === 'relay') {
      syncRelayPickerFromModelInput(preset.defaultModel);
    }
    toggleLlmFieldsVisibility();
  });

  document.getElementById('btn-toggle-key').addEventListener('click', (e) => {
    const input = document.getElementById('cfg-llm-apikey');
    const isHidden = input.type === 'password';
    input.type = isHidden ? 'text' : 'password';
    e.target.textContent = isHidden ? 'Hide' : 'Show';
  });

  document.getElementById('btn-test-llm').addEventListener('click', async () => {
    const cfg = readSettingsForm();
    const resEl = document.getElementById('test-llm-result');
    resEl.className = 'test-result';
    resEl.textContent = 'Testing...';

    await maybeRequestHostPermission(cfg.llm.endpoint);
    const res = await sendBg({ type: 'M365_TEST_LLM', llm: cfg.llm });
    if (res.ok) {
      resEl.classList.add('ok');
      resEl.textContent = res.latencyMs ? `Connected (${res.latencyMs}ms)` : res.message || 'OK';
    } else {
      resEl.classList.add('err');
      resEl.textContent = res.error || 'Connection failed';
    }
  });

  document.getElementById('settings-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const cfg = readSettingsForm();
    if (cfg.llm.provider !== 'none' && cfg.llm.endpoint) {
      await maybeRequestHostPermission(cfg.llm.endpoint);
    }
    const res = await sendBg({ type: 'M365_SAVE_PROACTIVE_CONFIG', config: cfg });
    if (res.ok) {
      state.config = res.config;
      showToast('Settings saved');
      showSettingsView(false);
      await refresh();
    } else {
      showToast(res.error || 'Failed to save settings');
    }
  });

  chrome.runtime.onMessage.addListener((msg) => {
    if (msg && msg.type === 'M365_INBOX_UPDATED') {
      if (chatBusy) return;
      const ae = document.activeElement;
      if (ae && itemListEl.contains(ae) && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA')) {
        return;
      }
      refresh();
    }
  });

  refresh();
})();
