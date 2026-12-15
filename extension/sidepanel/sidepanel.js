(() => {
  const { LLM_PRESETS, PROACTIVE_DEFAULTS, normalizeProactiveConfig } = globalThis.M365LiteConfig;

  let currentFilter = 'active';
  let state = { items: [], status: null, config: normalizeProactiveConfig(PROACTIVE_DEFAULTS) };
  let toastTimer = null;

  const viewInbox = document.getElementById('view-inbox');
  const viewSettings = document.getElementById('view-settings');
  const itemListEl = document.getElementById('item-list');
  const emptyStateEl = document.getElementById('empty-state');
  const doneToolbarEl = document.getElementById('done-toolbar');
  const alertBannerEl = document.getElementById('alert-banner');
  const toastEl = document.getElementById('toast');

  function sendBg(msg) {
    return new Promise((resolve) => {
      chrome.runtime.sendMessage(msg, (res) => {
        if (chrome.runtime.lastError) {
          resolve({ ok: false, error: chrome.runtime.lastError.message });
          return;
        }
        resolve(res || {});
      });
    });
  }

  function showToast(text) {
    toastEl.textContent = text;
    toastEl.classList.add('visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toastEl.classList.remove('visible'), 2400);
  }

  function formatRelativeTime(ts) {
    if (!ts) return '';
    const diffSec = Math.max(0, Math.floor((Date.now() - ts) / 1000));
    if (diffSec < 60) return 'just now';
    const mins = Math.floor(diffSec / 60);
    if (mins < 60) return `${mins}m ago`;
    const hrs = Math.floor(mins / 60);
    if (hrs < 24) return `${hrs}h ago`;
    return `${Math.floor(hrs / 24)}d ago`;
  }

  function parseListInput(raw) {
    return String(raw || '')
      .split(/[\n,]+/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function renderHeader() {
    const st = state.status;
    if (!st) return;

    const chipTeams = document.getElementById('chip-teams');
    const chipOutlook = document.getElementById('chip-outlook');
    const chipLlm = document.getElementById('chip-llm');

    chipTeams.classList.toggle('on', Boolean(st.teamsOpen));
    chipTeams.textContent = st.teamsOpen ? 'Teams ●' : 'Teams ○';

    chipOutlook.classList.toggle('on', Boolean(st.outlookOpen));
    chipOutlook.textContent = st.outlookOpen ? 'Outlook ●' : 'Outlook ○';

    const preset = LLM_PRESETS[st.provider] || LLM_PRESETS.none;
    chipLlm.textContent =
      st.provider === 'none'
        ? 'Rules Only'
        : `${st.provider}${st.model ? ` · ${st.model.split('/').pop()}` : ''}`;
    chipLlm.title = preset.label;

    if (!st.enabled) {
      alertBannerEl.textContent = 'Proactive Agent is paused. Enable it in Settings (⚙).';
      alertBannerEl.classList.remove('hidden');
    } else if (st.lastLlmError?.message) {
      alertBannerEl.textContent = `LLM fallback to rules: ${st.lastLlmError.message}`;
      alertBannerEl.classList.remove('hidden');
    } else if (st.quietHoursActive) {
      alertBannerEl.textContent = 'Quiet Hours active — OS popups paused (items still collected here).';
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
    document.getElementById('cnt-snoozed').textContent = String(
      items.filter((i) => i.status === 'snoozed').length
    );
    document.getElementById('cnt-done').textContent = String(
      items.filter((i) => i.status === 'done').length
    );
  }

  function filterItems() {
    const items = state.items || [];
    const rank = { P0: 3, P1: 2, P2: 1, noise: 0 };

    let filtered;
    if (currentFilter === 'active') {
      filtered = items.filter((i) => i.status === 'active' && i.priority !== 'noise');
    } else if (currentFilter === 'P0' || currentFilter === 'P1') {
      filtered = items.filter((i) => i.status === 'active' && i.priority === currentFilter);
    } else if (currentFilter === 'snoozed') {
      filtered = items.filter((i) => i.status === 'snoozed');
    } else if (currentFilter === 'done') {
      filtered = items.filter((i) => i.status === 'done');
    } else {
      filtered = items;
    }

    return filtered.sort((a, b) => {
      if (currentFilter === 'active') {
        const diff = (rank[b.priority] || 0) - (rank[a.priority] || 0);
        if (diff !== 0) return diff;
      }
      return (b.updatedAt || 0) - (a.updatedAt || 0);
    });
  }

  function renderInbox() {
    renderHeader();
    renderCounts();

    doneToolbarEl.classList.toggle('hidden', currentFilter !== 'done');
    const visible = filterItems();

    itemListEl.innerHTML = '';
    if (visible.length === 0) {
      emptyStateEl.classList.remove('hidden');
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
            showToast(res.error || 'LLM draft failed');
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

    document.getElementById('cfg-llm-provider').value = c.llm.provider;
    document.getElementById('cfg-llm-endpoint').value = c.llm.endpoint;
    document.getElementById('cfg-llm-model').value = c.llm.model;
    document.getElementById('cfg-llm-apikey').value = c.llm.apiKey;
    document.getElementById('cfg-replyLanguage').value = c.replyLanguage;
    document.getElementById('cfg-llm-instructions').value = c.llm.customInstructions;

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
