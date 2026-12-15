(() => {
  const { LLM_PRESETS, normalizeProactiveConfig } = globalThis.M365LiteConfig;

  let currentFilter = 'active';
  let state = { items: [], status: null, config: null, digest: null };
  let toastTimer = null;

  const viewInbox = document.getElementById('view-inbox');
  const viewSettings = document.getElementById('view-settings');
  const itemListEl = document.getElementById('item-list');
  const digestPanelEl = document.getElementById('digest-panel');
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
    toastTimer = setTimeout(() => toastEl.classList.remove('visible'), 2400);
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
        : s.relay.lastError || 'Local Relay disconnected (run: m365-lite relay)';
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
      alertBannerEl.textContent = `LLM fallback to rules: ${s.lastLlmError.message}`;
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
        return (a.updatedAt || 0) - (b.updatedAt || 0); // Oldest overdue first
      }
      return (b.updatedAt || 0) - (a.updatedAt || 0);
    });
  }

  function renderInbox() {
    renderHeader();
    renderCounts();

    const isDigest = currentFilter === 'digest';
    digestPanelEl.classList.toggle('hidden', !isDigest);
    itemListEl.classList.toggle('hidden', isDigest);
    doneToolbarEl.classList.toggle('hidden', currentFilter !== 'done');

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
        </div>
        <div class="card-actions">
          <button class="btn primary small" data-act="insert" type="button">Insert Draft</button>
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
        provider: document.getElementById('cfg-llm-provider').value,
        endpoint: document.getElementById('cfg-llm-endpoint').value.trim(),
        model: document.getElementById('cfg-llm-model').value.trim(),
        apiKey: document.getElementById('cfg-llm-apikey').value.trim(),
        customInstructions: document.getElementById('cfg-llm-instructions').value.trim(),
      },
    };
  }

  function toggleLlmFieldsVisibility() {
    const provider = document.getElementById('cfg-llm-provider').value;
    document.getElementById('llm-fields').classList.toggle('hidden', provider === 'none');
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
    }
  }

  async function refresh() {
    const res = await sendBg({ type: 'M365_GET_INBOX' });
    if (res && res.items) {
      state = res;
      renderInbox();
    }
  }

  // Event bindings
  document.getElementById('filter-tabs').addEventListener('click', (e) => {
    const btn = e.target.closest('.tab');
    if (!btn) return;
    currentFilter = btn.dataset.filter;
    document.querySelectorAll('.tab').forEach((t) => t.classList.toggle('active', t === btn));
    renderInbox();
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

  document.getElementById('btn-probe-relay').addEventListener('click', async () => {
    const url = document.getElementById('cfg-relay-url').value.trim();
    const resEl = document.getElementById('relay-probe-result');
    resEl.className = 'test-result';
    resEl.textContent = 'Checking...';
    const res = await sendBg({ type: 'M365_PROBE_RELAY', url });
    if (res && res.ok) {
      resEl.classList.add('ok');
      const clis = (res.installedClis || []).join(', ') || 'none';
      resEl.textContent = `Online · CLIs: ${clis}`;
    } else {
      resEl.classList.add('err');
      resEl.textContent = res?.error || 'Offline';
    }
  });

  document.getElementById('btn-use-relay-llm').addEventListener('click', () => {
    const preset = LLM_PRESETS.relay;
    document.getElementById('cfg-relay-enabled').checked = true;
    document.getElementById('cfg-llm-provider').value = 'relay';
    document.getElementById('cfg-llm-endpoint').value = preset.endpoint;
    document.getElementById('cfg-llm-model').value = preset.defaultModel;
    document.getElementById('cfg-llm-apikey').value = '';
    toggleLlmFieldsVisibility();
    showToast('Switched LLM to Local Relay CLI (save to apply)');
  });

  document.getElementById('cfg-llm-provider').addEventListener('change', (e) => {
    const provider = e.target.value;
    const preset = LLM_PRESETS[provider] || LLM_PRESETS.none;
    document.getElementById('cfg-llm-endpoint').value = preset.endpoint;
    document.getElementById('cfg-llm-model').value = preset.defaultModel;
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
