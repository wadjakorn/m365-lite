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

  let currentFilter = 'active';
  let state = { items: [], status: null, config: null, digest: null };
  let chatHistory = [];
  let pinnedChatItemId = null;
  let chatBusy = false;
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

  function switchTab(filter) {
    currentFilter = filter;
    document
      .querySelectorAll('#filter-tabs .tab')
      .forEach((t) => t.classList.toggle('active', t.dataset.filter === filter));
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
      claude: 'Claude Code (claude)',
      codex: 'OpenAI Codex (codex)',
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
    srvBadge.textContent = res.running ? '● Running' : '○ Stopped';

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
      setupCmd.value = `node bridge/bin/m365-lite.mjs service install --extension-id ${extId}`;
      setupBox.classList.remove('hidden');
    } else {
      setupBox.classList.add('hidden');
    }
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
      const label = s.provider === 'relay' ? `Relay:${s.model || 'auto'}` : s.model || s.provider;
      chipLlm.textContent = label.slice(0, 22);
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
  }

  function renderChatPanel() {
    const pinnedItem = pinnedChatItemId
      ? (state.items || []).find((i) => i.id === pinnedChatItemId)
      : null;

    const ctxLabel = document.getElementById('chat-context-label');
    const unpinBtn = document.getElementById('btn-chat-unpin');
    if (pinnedItem) {
      ctxLabel.textContent = `Focus: ${pinnedItem.title}`;
      unpinBtn.classList.remove('hidden');
    } else {
      pinnedChatItemId = null;
      ctxLabel.textContent = 'Context: All Inbox + Calendar';
      unpinBtn.classList.add('hidden');
    }

    const box = document.getElementById('chat-messages');
    box.innerHTML = '';

    if (chatHistory.length === 0) {
      const hasLlm = state.config?.llm?.provider && state.config.llm.provider !== 'none';
      const welcome = document.createElement('div');
      welcome.className = 'chat-bubble assistant';
      welcome.textContent = hasLlm
        ? 'สวัสดีครับ! ถามสรุปแชท/เมล/ประชุมวันนี้ หรือให้ช่วยร่างคำตอบได้เลย (กดปุ่ม 💬 Ask บนการ์ดเพื่อเจาะจงข้อความนั้นก็ได้ครับ)'
        : 'ตั้งค่า LLM Provider หรือ Local Relay CLI ใน ⚙ Settings ก่อน เพื่อเริ่มคุยกับ Agent ในช่องแชทนี้ครับ';
      box.appendChild(welcome);
      return;
    }

    for (const msg of chatHistory) {
      const bubble = document.createElement('div');
      bubble.className = `chat-bubble ${msg.role === 'user' ? 'user' : 'assistant'}`;
      bubble.innerHTML = `<div>${escapeHtml(msg.text)}</div>`;

      if (msg.role === 'assistant' && msg.suggestedDraft) {
        const draftCard = document.createElement('div');
        draftCard.className = 'chat-draft-card';
        draftCard.innerHTML = `
          <div class="hint">Suggested Draft (never auto-sent)</div>
          <div class="chat-draft-text">${escapeHtml(msg.suggestedDraft)}</div>
          <div class="chat-draft-actions">
            <button class="btn ghost small" data-act="copy" type="button">Copy</button>
            ${
              msg.targetItemId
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
        if (ins) {
          ins.addEventListener('click', async () => {
            const res = await sendBg({
              type: 'M365_INSERT_DRAFT',
              id: msg.targetItemId,
              text: msg.suggestedDraft,
            });
            showToast(res.ok ? res.note || 'Draft inserted' : res.error || 'Insert failed');
          });
        }
        bubble.appendChild(draftCard);
      }

      const meta = document.createElement('div');
      meta.className = 'chat-meta';
      meta.textContent = `${msg.pinnedTitle ? `[${msg.pinnedTitle}] · ` : ''}${formatRelativeTime(msg.at)}${
        msg.role === 'assistant' && msg.model ? ` · ${msg.model}` : ''
      }`;
      bubble.appendChild(meta);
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

    const input = document.getElementById('chat-input');
    const sendBtn = document.getElementById('btn-chat-send');
    input.value = '';
    sendBtn.disabled = true;

    // Optimistic user turn
    chatHistory = [
      ...chatHistory,
      { id: 'tmp', role: 'user', text: prompt, at: Date.now() },
    ];
    renderChatPanel();

    const res = await sendBg({
      type: 'M365_CHAT_ASK',
      prompt,
      pinnedItemId: pinnedChatItemId,
    });

    chatBusy = false;
    sendBtn.disabled = false;

    if (res && res.ok && Array.isArray(res.messages)) {
      chatHistory = res.messages;
      renderChatPanel();
    } else {
      chatHistory = chatHistory.filter((m) => m.id !== 'tmp');
      renderChatPanel();
      showToast(res?.error || 'Agent chat failed');
    }
  }

  function renderDigestPanel() {
    const d = state.digest;
    if (!d) return;

    document.getElementById('kpi-p0').textContent = String(d.counts?.p0 || 0);
    document.getElementById('kpi-p1').textContent = String(d.counts?.p1 || 0);
    document.getElementById('kpi-overdue').textContent = String(d.counts?.overdue || 0);
    document.getElementById('kpi-meetings').textContent = String(d.counts?.meetings || 0);

    const aiBody = document.getElementById('digest-ai-body');
    if (d.aiSummary && d.aiSummary.summary) {
      const hl = (d.aiSummary.highlights || [])
        .map((h) => `<li>${escapeHtml(h)}</li>`)
        .join('');
      const acts = (d.aiSummary.nextActions || [])
        .map((a) => `<li>${escapeHtml(a)}</li>`)
        .join('');
      aiBody.innerHTML = `
        <div class="digest-headline">${escapeHtml(d.aiSummary.headline || 'Executive Briefing')}</div>
        <div>${escapeHtml(d.aiSummary.summary)}</div>
        ${hl ? `<div class="digest-section-title">Highlights</div><ul class="digest-bullets">${hl}</ul>` : ''}
        ${acts ? `<div class="digest-section-title">Next Actions</div><ul class="digest-bullets">${acts}</ul>` : ''}
        <div class="hint">Generated ${escapeHtml(formatRelativeTime(d.aiSummary.generatedAt))} via ${escapeHtml(d.aiSummary.provider || 'LLM')}</div>
      `;
    } else {
      const hasLlm = state.config?.llm?.provider && state.config.llm.provider !== 'none';
      aiBody.innerHTML = `<p class="hint">${
        hasLlm
          ? 'Click "✦ AI Summary" to generate a Morning/EOD executive briefing.'
          : 'Configure an LLM provider (or Local Relay CLI) in ⚙ Settings to enable AI Executive Summary.'
      }</p>`;
    }

    const meetingsList = document.getElementById('digest-meetings-list');
    const meetings = d.meetings || [];
    if (meetings.length === 0) {
      meetingsList.innerHTML =
        '<p class="hint">No meetings captured yet. Open Outlook Calendar tab once to sync today\'s schedule.</p>';
    } else {
      meetingsList.innerHTML = meetings
        .map(
          (m) => `
          <div class="digest-row">
            <div class="digest-row-main">
              <div class="digest-row-title">${escapeHtml(m.title)}</div>
              <div class="digest-row-sub">${escapeHtml(m.timeLabel || m.rawDetails || '')}</div>
            </div>
          </div>`
        )
        .join('');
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
          <button class="btn small" type="button">Open</button>
        `;
        row.querySelector('button').addEventListener('click', async () => {
          const res = await sendBg({ type: 'M365_OPEN_TRIAGE_ITEM', id: item.id });
          if (!res.ok) showToast(res.error || 'Could not open item');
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

    const isDigest = currentFilter === 'digest';
    const isChat = currentFilter === 'chat';
    digestPanelEl.classList.toggle('hidden', !isDigest);
    chatPanelEl.classList.toggle('hidden', !isChat);
    itemListEl.classList.toggle('hidden', isDigest || isChat);
    doneToolbarEl.classList.toggle('hidden', currentFilter !== 'done');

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

      card.innerHTML = `
        <div class="card-meta">
          <div class="badges">
            <span class="badge ${pClass}">${escapeHtml(item.priority)}</span>
            <span class="badge src">${item.source === 'teams' ? 'Teams' : 'Outlook'}</span>
            ${item.isVip ? '<span class="badge vip">VIP</span>' : ''}
            ${item.mentioned ? '<span class="badge p0">@mention</span>' : ''}
            ${item.followUpDue ? `<span class="badge warn">⏰ ${escapeHtml(String(item.followUpOverdueHours))}h</span>` : ''}
            ${item.missedDuringMeeting ? '<span class="badge meeting">📅 In Meeting</span>' : ''}
          </div>
          <span class="time">${escapeHtml(formatRelativeTime(item.updatedAt))}${escapeHtml(snoozeInfo)}</span>
        </div>
        <div class="card-title">${escapeHtml(item.title)}</div>
        ${item.source === 'outlook' && item.sender ? `<div class="card-sender">From: ${escapeHtml(item.sender)}</div>` : ''}
        ${item.reason ? `<div class="card-reason">${escapeHtml(item.reason)}</div>` : ''}
        <div class="card-summary">${escapeHtml(item.summary || item.preview)}</div>
        <div class="draft-box">
          <div class="draft-label">
            <span>Draft Reply (never auto-sent)</span>
            ${hasLlm ? `<button class="link-btn" data-act="regen" type="button">✦ AI Draft</button>` : ''}
          </div>
          <textarea class="draft-input" rows="2" placeholder="${
            hasLlm ? 'Click ✦ AI Draft or type a quick reply...' : 'Type a quick reply (or configure an LLM in ⚙)...'
          }">${escapeHtml(item.suggestedReply || '')}</textarea>
          ${
            hasLlm
              ? `<div class="refine-row">
                   <button class="refine-pill" data-refine="Make the reply shorter and more concise." type="button">Shorter</button>
                   <button class="refine-pill" data-refine="Make the reply polite and professional." type="button">Polite</button>
                   <button class="refine-pill" data-refine="Write a brief acknowledgement that I received this and will follow up." type="button">Quick Ack</button>
                 </div>`
              : ''
          }
        </div>
        <div class="card-actions">
          <button class="btn primary small" data-act="insert" type="button">Insert Draft</button>
          <button class="btn small" data-act="ask" type="button">💬 Ask</button>
          <button class="btn small" data-act="open" type="button">Open</button>
          ${
            item.status !== 'done'
              ? `<button class="btn small" data-act="snooze" type="button">Snooze 1h</button>
                 <button class="btn small" data-act="done" type="button">Done</button>`
              : `<button class="btn small" data-act="reopen" type="button">Reopen</button>`
          }
          <button class="btn small danger" data-act="mute" type="button">Mute</button>
        </div>
      `;

      const draftEl = card.querySelector('.draft-input');

      card.querySelector('[data-act="open"]').addEventListener('click', async () => {
        const res = await sendBg({ type: 'M365_OPEN_TRIAGE_ITEM', id: item.id });
        if (!res.ok) showToast(res.error || 'Could not open item');
      });

      card.querySelector('[data-act="ask"]').addEventListener('click', () => {
        pinnedChatItemId = item.id;
        switchTab('chat');
        document.getElementById('chat-input').focus();
      });

      card.querySelector('[data-act="insert"]').addEventListener('click', async () => {
        const text = draftEl.value.trim();
        if (!text) {
          showToast('Write or generate a draft first');
          return;
        }
        const res = await sendBg({ type: 'M365_INSERT_DRAFT', id: item.id, text });
        showToast(res.ok ? res.note || 'Draft inserted' : res.error || 'Insert failed');
      });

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

      card.querySelector('[data-act="mute"]').addEventListener('click', async () => {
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
      },
      followUpHours: Number(document.getElementById('cfg-followup-hours').value) || 2,
      followUpReminder: document.getElementById('cfg-followup-reminder').checked,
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
      sendBg({ type: 'M365_CHAT_HISTORY' }),
    ]);
    if (res && res.items) {
      state = res;
      if (Array.isArray(res.status?.relay?.installedClis)) {
        detectedClis = res.status.relay.installedClis;
      }
    }
    if (chatRes && Array.isArray(chatRes.messages)) {
      chatHistory = chatRes.messages;
    }
    renderInbox();
  }

  // ---- Event Bindings ----

  document.getElementById('filter-tabs').addEventListener('click', (e) => {
    const btn = e.target.closest('.tab');
    if (!btn) return;
    switchTab(btn.dataset.filter);
  });

  document.getElementById('btn-scan').addEventListener('click', async () => {
    const res = await sendBg({ type: 'M365_TRIGGER_SCAN' });
    showToast(res.tabsPinged > 0 ? `Scanning ${res.tabsPinged} tab(s)...` : 'Open Teams or Outlook tab first');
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

  // Chat bindings
  document.getElementById('btn-chat-unpin').addEventListener('click', () => {
    pinnedChatItemId = null;
    renderChatPanel();
  });

  document.getElementById('btn-chat-clear').addEventListener('click', async () => {
    await sendBg({ type: 'M365_CHAT_CLEAR' });
    chatHistory = [];
    renderChatPanel();
    showToast('Chat cleared');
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

  // Digest binding
  document.getElementById('btn-gen-digest').addEventListener('click', async (e) => {
    const btn = e.currentTarget;
    btn.disabled = true;
    btn.textContent = 'Generating...';
    const res = await sendBg({ type: 'M365_GENERATE_DIGEST_AI' });
    btn.disabled = false;
    btn.textContent = '✦ AI Summary';
    if (res && res.ok) {
      showToast('Executive summary updated');
      await refresh();
    } else {
      showToast(res?.error || 'Could not generate AI summary');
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
      refresh();
    }
  });

  refresh();
})();
