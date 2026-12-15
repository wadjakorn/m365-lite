(() => {
  const { DEFAULTS, STORAGE_KEY, SHORTCUTS, normalizeSettings } = globalThis.M365LiteConfig;

  const BOOL_KEYS = [
    'enabled',
    'hideAppBar',
    'hideTopBar',
    'hideRibbon',
    'hideSidebar',
    'compactMode',
    'hideClutter',
    'privacyBlur',
    'showFloatingPill',
  ];

  let current = normalizeSettings(DEFAULTS);
  let statusTimer = null;

  const controlsEl = document.getElementById('controls');
  const widthInput = document.getElementById('opt-sidebarWidth');
  const widthVal = document.getElementById('sidebar-width-val');
  const statusEl = document.getElementById('status-msg');
  const shortcutList = document.getElementById('shortcut-list');

  function setStatus(text, isError = false) {
    statusEl.textContent = text;
    statusEl.style.color = isError ? '#f87171' : '#34d399';
    clearTimeout(statusTimer);
    statusTimer = setTimeout(() => {
      statusEl.textContent = '';
    }, 2200);
  }

  function render() {
    BOOL_KEYS.forEach((key) => {
      const input = document.getElementById(`opt-${key}`);
      if (input) input.checked = Boolean(current[key]);
    });
    widthInput.value = String(current.sidebarWidth);
    widthVal.textContent = `${current.sidebarWidth}px`;
    controlsEl.classList.toggle('is-disabled', !current.enabled);
  }

  function save(patch) {
    current = normalizeSettings(Object.assign({}, current, patch));
    render();
    chrome.storage.sync.set({ [STORAGE_KEY]: current });
  }

  SHORTCUTS.forEach((item) => {
    const li = document.createElement('li');
    const span = document.createElement('span');
    span.textContent = item.label;
    const kbd = document.createElement('span');
    kbd.className = 'kbd';
    kbd.textContent = item.keys;
    li.append(span, kbd);
    shortcutList.appendChild(li);
  });

  BOOL_KEYS.forEach((key) => {
    const input = document.getElementById(`opt-${key}`);
    if (!input) return;
    input.addEventListener('change', () => {
      save({ [key]: input.checked });
    });
  });

  widthInput.addEventListener('input', () => {
    const value = Number(widthInput.value);
    widthVal.textContent = `${value}px`;
    save({ sidebarWidth: value });
  });

  document.getElementById('btn-open-inbox').addEventListener('click', async () => {
    try {
      const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
      if (tab && tab.windowId && chrome.sidePanel && chrome.sidePanel.open) {
        await chrome.sidePanel.open({ windowId: tab.windowId });
        window.close();
      } else {
        setStatus('Side Panel requires Chrome 114+', true);
      }
    } catch (err) {
      setStatus(err?.message || 'Unable to open Side Panel', true);
    }
  });

  chrome.runtime.sendMessage({ type: 'M365_GET_STATUS' }, (st) => {
    if (chrome.runtime.lastError || !st || !st.counts) return;
    const badge = document.getElementById('inbox-badge');
    if (!badge) return;
    const p0 = st.counts.p0 || 0;
    const total = p0 + (st.counts.p1 || 0);
    if (total > 0) {
      badge.textContent = p0 > 0 ? `${p0} urgent` : String(total);
      badge.classList.toggle('urgent', p0 > 0);
      badge.classList.remove('hidden');
    }
  });

  document.getElementById('btn-open-teams').addEventListener('click', () => {
    chrome.tabs.create({ url: 'https://teams.cloud.microsoft/' });
  });
  document.getElementById('btn-open-mail').addEventListener('click', () => {
    chrome.tabs.create({ url: 'https://outlook.cloud.microsoft/mail/' });
  });
  document.getElementById('btn-open-calendar').addEventListener('click', () => {
    chrome.tabs.create({ url: 'https://outlook.cloud.microsoft/calendar/view/week' });
  });

  document.getElementById('btn-reset').addEventListener('click', () => {
    current = normalizeSettings(DEFAULTS);
    render();
    chrome.storage.sync.set({ [STORAGE_KEY]: current }, () => {
      setStatus('Defaults restored');
    });
  });

  document.getElementById('btn-debug').addEventListener('click', async () => {
    try {
      const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
      if (!tab || !tab.id) {
        setStatus('Open a Teams or Outlook tab first', true);
        return;
      }
      chrome.tabs.sendMessage(tab.id, { type: 'M365_GET_DIAGNOSTICS' }, async (res) => {
        if (chrome.runtime.lastError || !res) {
          setStatus('Open Teams or Outlook tab first', true);
          return;
        }
        await navigator.clipboard.writeText(JSON.stringify(res, null, 2));
        setStatus('DOM debug info copied');
      });
    } catch {
      setStatus('Unable to copy debug info', true);
    }
  });

  chrome.storage.sync.get([STORAGE_KEY], (res) => {
    current = normalizeSettings(res[STORAGE_KEY]);
    render();
  });

  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== 'sync' || !changes[STORAGE_KEY]) return;
    current = normalizeSettings(changes[STORAGE_KEY].newValue);
    render();
  });
})();
