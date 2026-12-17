(() => {
  const { DEFAULTS, LITE_SUB_KEYS, STORAGE_KEY, normalizeSettings, applyLiteToggle } =
    globalThis.M365LiteConfig;
  const LOCAL_MIRROR_KEY = 'm365-lite-settings-v1';

  const HOST = location.hostname.toLowerCase();
  const APP_TYPE = HOST.includes('outlook.') ? 'outlook' : 'teams';

  let settings = loadLocalMirror();
  let pillHost = null;
  let pillShadow = null;
  let menuOpen = false;
  let toastTimer = null;
  let layoutRaf = null;
  const originalGridStyles = new WeakMap();

  function loadLocalMirror() {
    try {
      const raw = localStorage.getItem(LOCAL_MIRROR_KEY);
      return raw ? normalizeSettings(JSON.parse(raw)) : normalizeSettings(DEFAULTS);
    } catch {
      return normalizeSettings(DEFAULTS);
    }
  }

  function saveLocalMirror(next) {
    try {
      localStorage.setItem(LOCAL_MIRROR_KEY, JSON.stringify(next));
    } catch {
      // Ignore storage restrictions
    }
  }

  function persistSettings(patch) {
    const next = normalizeSettings(Object.assign({}, settings, patch));
    settings = next;
    saveLocalMirror(next);
    applySettings();
    try {
      chrome.storage.sync.set({ [STORAGE_KEY]: next });
    } catch {
      // Extension reloaded
    }
  }

  function applyRootClasses() {
    const root = document.documentElement;
    if (!root) return;

    root.classList.add(APP_TYPE === 'outlook' ? 'm365-app-outlook' : 'm365-app-teams');
    root.classList.toggle('m365-enabled', Boolean(settings.enabled));
    root.classList.toggle('m365-hide-appbar', Boolean(settings.hideAppBar));
    root.classList.toggle('m365-hide-topbar', Boolean(settings.hideTopBar));
    root.classList.toggle('m365-hide-ribbon', Boolean(settings.hideRibbon));
    root.classList.toggle('m365-hide-sidebar', Boolean(settings.hideSidebar));
    root.classList.toggle('m365-compact', Boolean(settings.compactMode));
    root.classList.toggle('m365-hide-clutter', Boolean(settings.hideClutter));
    root.classList.toggle('m365-blur', Boolean(settings.privacyBlur));
    root.style.setProperty('--m365-sidebar-width', `${settings.sidebarWidth}px`);
  }

  const PATCHED_STYLE_PROPS = [
    'grid-template-columns',
    'grid-template-rows',
    'display',
    'width',
    'min-width',
    'max-width',
    'flex',
    'flex-basis',
    'margin-left',
    'padding-left',
    'left',
    'right',
    'overflow',
  ];

  function rememberGridStyle(el) {
    if (!originalGridStyles.has(el)) {
      const saved = {};
      for (const prop of PATCHED_STYLE_PROPS) {
        saved[prop] = {
          value: el.style.getPropertyValue(prop),
          priority: el.style.getPropertyPriority(prop),
        };
      }
      originalGridStyles.set(el, saved);
    }
  }

  function patchLayoutStyles(el, styleMap) {
    if (!el) return;
    rememberGridStyle(el);
    for (const [prop, val] of Object.entries(styleMap)) {
      el.style.setProperty(prop, val, 'important');
    }
    el.setAttribute('data-m365-grid-patched', '1');
  }

  function restoreAllGridOverrides() {
    document.querySelectorAll('[data-m365-grid-patched="1"]').forEach((el) => {
      const orig = originalGridStyles.get(el);
      if (orig) {
        for (const prop of PATCHED_STYLE_PROPS) {
          const entry = orig[prop];
          if (entry && entry.value) {
            el.style.setProperty(prop, entry.value, entry.priority || '');
          } else {
            el.style.removeProperty(prop);
          }
        }
      } else {
        for (const prop of PATCHED_STYLE_PROPS) {
          el.style.removeProperty(prop);
        }
      }
      el.removeAttribute('data-m365-grid-patched');
    });
  }

  function findLayoutAreas() {
    if (APP_TYPE === 'outlook') {
      return {
        nav: document.querySelector('#LeftRail') || document.querySelector('[data-app-section="LeftRail"]'),
        titleBar: document.querySelector('#OwaTitleBar, #O365_NavHeader, #SuiteNavWrapper, #o365header, [role="banner"]'),
        ribbon: document.querySelector('[data-app-section="Ribbon"]') || document.querySelector('#RibbonRoot'),
        midNav:
          document.querySelector('[data-app-section="NavigationPane"]') ||
          document.querySelector('[data-app-section="CalendarLeftNavigationPane"]') ||
          document.querySelector('#leftPaneContainer') ||
          document.querySelector('#MainModule [role="navigation"]') ||
          document.querySelector('[aria-label="Navigation pane" i]'),
        main:
          document.querySelector('[data-app-section="MessageList"]') ||
          document.querySelector('#MailList') ||
          document.querySelector('[data-app-section="CalendarModuleSurface"]') ||
          document.querySelector('[data-app-section="MailReadCompose"]') ||
          document.querySelector('#MainModule'),
      };
    }

    return {
      nav:
        document.querySelector('[data-tid="app-layout-area--nav"]') ||
        document.querySelector('[data-tid="app-bar-wrapper"]'),
      titleBar:
        document.querySelector('[data-tid="app-layout-area--title-bar"]') ||
        document.querySelector('[data-tid="title-bar"]'),
      ribbon: null,
      midNav:
        document.querySelector('[data-tid="app-layout-area--mid-nav"]') ||
        document.querySelector('[data-tid="app-layout-area--sub-nav"]'),
      main: document.querySelector('[data-tid="app-layout-area--main"]'),
    };
  }

  function collapseExclusivePaneAncestors(paneEl, mainEl, protectedEl) {
    if (!paneEl || !mainEl) return null;
    let cur = paneEl;
    let highest = paneEl;
    for (let depth = 0; depth < 8; depth++) {
      const parent = cur.parentElement;
      if (!parent || parent === document.body || parent === document.documentElement) break;
      if (parent.contains(mainEl)) {
        // parent is the Lowest Common Ancestor (shell) containing both pane and main
        break;
      }
      if (protectedEl && parent.contains(protectedEl)) {
        break;
      }
      highest = parent;
      cur = parent;
    }

    const collapseCss = {
      display: 'none',
      width: '0px',
      'min-width': '0px',
      'max-width': '0px',
      flex: '0 0 0px',
      'margin-left': '0px',
      'padding-left': '0px',
      overflow: 'hidden',
    };

    patchLayoutStyles(highest, collapseCss);

    // Also collapse an immediately following thin resize splitter if present
    const nextSib = highest.nextElementSibling;
    if (
      nextSib &&
      !nextSib.contains(mainEl) &&
      !(protectedEl && nextSib.contains(protectedEl))
    ) {
      const sibRect = nextSib.getBoundingClientRect();
      const role = nextSib.getAttribute('role') || '';
      if (
        role === 'separator' ||
        (sibRect.width > 0 && sibRect.width <= 16 && (nextSib.innerText || '').trim() === '')
      ) {
        patchLayoutStyles(nextSib, collapseCss);
      }
    }

    return highest.parentElement;
  }

  function collapseOutlookGaps() {
    const { nav, midNav, main } = findLayoutAreas();
    if (!main) return;

    const protectedNav = !settings.hideAppBar ? nav : null;

    // 1. Collapse App Rail exclusive wrappers if hideAppBar is ON
    let appRailShell = null;
    if (settings.hideAppBar && nav) {
      appRailShell = collapseExclusivePaneAncestors(nav, main, null);
    }

    // 2. Collapse Folder / Navigation Pane exclusive wrappers + splitter if hideSidebar is ON
    let folderShell = null;
    if (settings.hideSidebar && midNav) {
      folderShell = collapseExclusivePaneAncestors(midNav, main, protectedNav);
    }

    if (!settings.hideSidebar && !settings.hideAppBar) return;

    const navRect = protectedNav ? protectedNav.getBoundingClientRect() : null;
    const expectedLeft = navRect && navRect.width > 0 ? Math.round(navRect.right) : 0;

    // 3. If common shell(s) use CSS Grid, collapse any leading gap column track
    const shellsToCheck = [folderShell, appRailShell].filter(Boolean);
    for (const shell of shellsToCheck) {
      if (main.getBoundingClientRect().left <= expectedLeft + 12) break;
      const cs = getComputedStyle(shell);
      if (!cs.display.includes('grid')) continue;
      const cols = cs.gridTemplateColumns.trim().split(/\s+/).filter(Boolean);
      if (cols.length < 2) continue;
      const updated = cols.slice();
      let changed = false;
      if (settings.hideAppBar && parseFloat(updated[0]) > 0 && (!protectedNav || !shell.contains(protectedNav))) {
        updated[0] = '0px';
        changed = true;
      }
      if (settings.hideSidebar) {
        const idx = protectedNav && shell.contains(protectedNav) && updated.length >= 3 ? 1 : 0;
        if (parseFloat(updated[idx]) > 0) {
          updated[idx] = '0px';
          changed = true;
        }
      }
      if (changed) {
        updated[updated.length - 1] = '1fr';
        patchLayoutStyles(shell, { 'grid-template-columns': updated.join(' ') });
      }
    }

    // 4. Final geometry sweep: if Mail List / Calendar still has a left gap > 12px,
    // collapse empty left-side wrapper siblings or remove left margin/padding/offset pushing it right
    let cur = main;
    for (let depth = 0; depth < 8 && cur && cur !== document.body && cur !== document.documentElement; depth++) {
      const mainRect = main.getBoundingClientRect();
      const gap = mainRect.left - expectedLeft;
      if (gap <= 12) break;

      const cs = getComputedStyle(cur);
      const ml = parseFloat(cs.marginLeft) || 0;
      if (ml >= 12) {
        patchLayoutStyles(cur, { 'margin-left': '0px' });
        continue;
      }

      const pl = parseFloat(cs.paddingLeft) || 0;
      const curRect = cur.getBoundingClientRect();
      if (pl >= 12 && curRect.left <= expectedLeft + 12 && curRect.left + pl >= mainRect.left - 8) {
        patchLayoutStyles(cur, { 'padding-left': '0px' });
        continue;
      }

      if (cs.position === 'absolute' || cs.position === 'relative') {
        const leftPx = parseFloat(cs.left) || 0;
        if (leftPx >= 12 && Math.abs(leftPx - gap) <= 40) {
          const patch = { left: `${expectedLeft}px` };
          if (cs.position === 'absolute') {
            patch.right = '0px';
            patch.width = 'auto';
          }
          patchLayoutStyles(cur, patch);
          continue;
        }
      }

      // Check empty preceding sibling occupying the left gap (e.g., an empty folder pane host)
      let prev = cur.previousElementSibling;
      let collapsedSib = false;
      while (prev) {
        if (
          !prev.contains(main) &&
          !(protectedNav && prev.contains(protectedNav))
        ) {
          const pr = prev.getBoundingClientRect();
          const txt = (prev.innerText || '').trim();
          const hasVisibleContent = txt.length > 0 && pr.width > 16;
          if (
            pr.width > 0 &&
            pr.right <= mainRect.left + 8 &&
            (!hasVisibleContent || (settings.hideSidebar && midNav && prev.contains(midNav)))
          ) {
            patchLayoutStyles(prev, {
              display: 'none',
              width: '0px',
              'min-width': '0px',
              'max-width': '0px',
              flex: '0 0 0px',
              overflow: 'hidden',
            });
            collapsedSib = true;
          }
        }
        prev = prev.previousElementSibling;
      }
      if (collapsedSib && main.getBoundingClientRect().left <= expectedLeft + 12) break;

      cur = cur.parentElement;
    }
  }

  function collapseGridIfGapped() {
    restoreAllGridOverrides();
    if (!settings.enabled) return;
    if (APP_TYPE === 'outlook') {
      collapseOutlookGaps();
      return;
    }
    if (APP_TYPE !== 'teams') return;

    const { nav, titleBar, midNav, main } = findLayoutAreas();
    const shell =
      (nav && nav.parentElement) ||
      (titleBar && titleBar.parentElement) ||
      (main && main.parentElement);

    if (!shell) return;
    const shellStyle = getComputedStyle(shell);
    if (!shellStyle.display.includes('grid')) return;

    const cols = shellStyle.gridTemplateColumns.trim().split(/\s+/).filter(Boolean);
    const rows = shellStyle.gridTemplateRows.trim().split(/\s+/).filter(Boolean);

    let nextCols = null;
    let nextRows = null;

    if (settings.hideTopBar && titleBar && rows.length >= 2) {
      const refEl = (midNav && !settings.hideSidebar ? midNav : main) || main;
      if (refEl && refEl.getBoundingClientRect().top > 8) {
        const updated = rows.slice();
        updated[0] = '0px';
        updated[updated.length - 1] = '1fr';
        nextRows = updated.join(' ');
      }
    }

    if (cols.length >= 2) {
      const updated = cols.slice();
      let changed = false;

      if (settings.hideAppBar && nav) {
        const firstVisible = !settings.hideSidebar && midNav ? midNav : main;
        if (firstVisible && firstVisible.getBoundingClientRect().left > 8) {
          updated[0] = '0px';
          changed = true;
        }
      }

      if (settings.hideSidebar && midNav && main) {
        const mainLeft = main.getBoundingClientRect().left;
        if (cols.length >= 3 && mainLeft > 80) {
          updated[1] = '0px';
          changed = true;
        } else if (cols.length === 2 && mainLeft > 80) {
          updated[0] = '0px';
          changed = true;
        }
      }

      if (changed) {
        updated[updated.length - 1] = '1fr';
        nextCols = updated.join(' ');
      }
    }

    if (nextCols || nextRows) {
      rememberGridStyle(shell);
      if (nextCols) shell.style.setProperty('grid-template-columns', nextCols, 'important');
      if (nextRows) shell.style.setProperty('grid-template-rows', nextRows, 'important');
      shell.setAttribute('data-m365-grid-patched', '1');
    }
  }

  function scheduleLayoutSync() {
    if (layoutRaf !== null) return;
    layoutRaf = requestAnimationFrame(() => {
      layoutRaf = null;
      collapseGridIfGapped();
    });
  }

  function findNativeNavButton(keywords) {
    const selector =
      APP_TYPE === 'outlook'
        ? '#LeftRail button, #LeftRail a, [data-app-section="LeftRail"] button, [data-app-section="LeftRail"] a'
        : '[data-tid="app-layout-area--nav"] button, [data-tid="app-bar"] button, [data-tid="app-bar-wrapper"] button';

    const candidates = Array.from(document.querySelectorAll(selector));
    for (const kw of keywords) {
      const lower = kw.toLowerCase();
      const match = candidates.find((el) => {
        const label = (
          el.getAttribute('aria-label') ||
          el.getAttribute('title') ||
          el.getAttribute('data-tid') ||
          el.textContent ||
          ''
        ).toLowerCase();
        return label.includes(lower);
      });
      if (match) return match;
    }
    return null;
  }

  function navigateSection(section) {
    if (section === 'inbox') {
      chrome.runtime.sendMessage({ type: 'M365_OPEN_SIDEPANEL' }).catch(() => {});
      return;
    }
    if (section === 'search') {
      if (settings.enabled && settings.hideTopBar) {
        persistSettings(applyLiteToggle(settings, 'hideTopBar', { nextVal: false, appType: APP_TYPE }));
      }
      setTimeout(() => {
        const searchInput =
          APP_TYPE === 'outlook'
            ? document.querySelector('#topSearchInput') ||
              document.querySelector('#O365_NavHeader input[type="search"], #O365_NavHeader input[aria-label*="Search" i]') ||
              document.querySelector('input[aria-label*="Search" i]')
            : document.querySelector('input[data-tid="AUTOSUGGEST_INPUT"]') ||
              document.querySelector('[data-tid="app-layout-area--title-bar"] input') ||
              document.querySelector('input[type="search"], input[aria-label*="Search" i]');

        if (searchInput) {
          searchInput.focus();
          searchInput.click();
          showToast('Search focused');
        } else {
          showToast(APP_TYPE === 'outlook' ? 'Press / or Alt+Q to search' : 'Press Cmd/Ctrl + E to search');
        }
      }, 60);
      return;
    }

    if (APP_TYPE === 'outlook') {
      const keywordMap = {
        mail: ['mail', 'อีเมล', 'จดหมาย'],
        calendar: ['calendar', 'ปฏิทิน'],
        people: ['people', 'contacts', 'ผู้ติดต่อ'],
      };
      const btn = findNativeNavButton(keywordMap[section] || [section]);
      if (btn) {
        btn.click();
        showToast(`Switched to ${section[0].toUpperCase()}${section.slice(1)}`);
        return;
      }
      if (section === 'mail') {
        location.href = `${location.origin}/mail/`;
        return;
      }
      if (section === 'calendar') {
        location.href = `${location.origin}/calendar/`;
        return;
      }
    } else {
      const keywordMap = {
        chat: ['chat', 'แชท'],
        activity: ['activity', 'กิจกรรม'],
        calendar: ['calendar', 'ปฏิทิน'],
        teams: ['teams', 'ทีม'],
      };
      const btn = findNativeNavButton(keywordMap[section] || [section]);
      if (btn) {
        btn.click();
        showToast(`Switched to ${section[0].toUpperCase()}${section.slice(1)}`);
        return;
      }
    }

    showToast(`Toggle Full Mode to access ${section}`);
  }

  function showToast(message) {
    if (!pillShadow) return;
    const toast = pillShadow.getElementById('m365-toast');
    if (!toast) return;
    toast.textContent = message;
    toast.classList.add('visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      toast.classList.remove('visible');
    }, 1700);
  }

  function renderPillState() {
    if (!pillHost || !pillShadow) return;

    pillHost.style.display = settings.showFloatingPill ? 'block' : 'none';

    const badge = pillShadow.getElementById('m365-pill-btn');
    const dot = pillShadow.getElementById('m365-status-dot');
    const label = pillShadow.getElementById('m365-pill-label');
    const menu = pillShadow.getElementById('m365-menu');

    if (badge && dot && label) {
      badge.classList.toggle('is-active', Boolean(settings.enabled));
      dot.classList.toggle('on', Boolean(settings.enabled));
      label.textContent = settings.enabled ? 'Lite' : 'Full';
    }

    if (menu) {
      menu.classList.toggle('open', menuOpen);
    }

    const isLiteOn = Boolean(settings.enabled);
    const subOpts = pillShadow.getElementById('m365-sub-opts');
    const pausedNote = pillShadow.getElementById('m365-paused-note');
    if (subOpts) subOpts.classList.toggle('paused', !isLiteOn);
    if (pausedNote) pausedNote.classList.toggle('visible', !isLiteOn);

    const toggleMap = {
      enabled: 'm365-opt-enabled',
      hideAppBar: 'm365-opt-appbar',
      hideTopBar: 'm365-opt-topbar',
      hideRibbon: 'm365-opt-ribbon',
      hideSidebar: 'm365-opt-sidebar',
      compactMode: 'm365-opt-compact',
      hideClutter: 'm365-opt-clutter',
      privacyBlur: 'm365-opt-blur',
    };

    Object.entries(toggleMap).forEach(([key, id]) => {
      const btn = pillShadow.getElementById(id);
      if (!btn) return;
      const isSub = LITE_SUB_KEYS.includes(key);
      const effectiveOn = isSub ? isLiteOn && Boolean(settings[key]) : Boolean(settings[key]);
      const remembered = isSub && !isLiteOn && Boolean(settings[key]);
      btn.classList.toggle('on', effectiveOn);
      btn.classList.toggle('remembered', remembered);
      btn.setAttribute('aria-pressed', String(effectiveOn));
      if (remembered) {
        btn.title = 'Remembered — restores when Lite Mode is ON (click to turn on now)';
      } else if (isSub && !isLiteOn) {
        btn.title = 'Click to turn on Lite Mode with this option';
      } else {
        btn.removeAttribute('title');
      }
    });
  }

  function mountFloatingPill() {
    if (pillHost || !document.body) return;

    const navButtons =
      APP_TYPE === 'outlook'
        ? `
          <button class="nav-btn" data-nav="mail" type="button">Mail</button>
          <button class="nav-btn" data-nav="calendar" type="button">Calendar</button>
          <button class="nav-btn" data-nav="search" type="button">Search</button>
        `
        : `
          <button class="nav-btn" data-nav="chat" type="button">Chat</button>
          <button class="nav-btn" data-nav="calendar" type="button">Calendar</button>
          <button class="nav-btn" data-nav="search" type="button">Search</button>
        `;

    const ribbonToggleHtml =
      APP_TYPE === 'outlook'
        ? `
          <button id="m365-opt-ribbon" class="opt" data-toggle="hideRibbon" type="button">
            <span>Hide Ribbon <span class="hint">⌥⇧R</span></span>
            <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
          </button>
        `
        : '';

    const sidebarLabel = APP_TYPE === 'outlook' ? 'Hide Folders' : 'Focus Mode';

    pillHost = document.createElement('div');
    pillHost.id = 'm365-lite-pill-host';
    pillHost.style.cssText =
      'position:fixed;left:12px;bottom:12px;z-index:2147483640;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;';

    pillShadow = pillHost.attachShadow({ mode: 'open' });
    pillShadow.innerHTML = `
      <style>
        * { box-sizing: border-box; }
        .wrap { position: relative; display: flex; flex-direction: column; align-items: flex-start; gap: 8px; }
        .pill {
          display: inline-flex;
          align-items: center;
          gap: 6px;
          height: 30px;
          padding: 0 11px;
          border-radius: 999px;
          border: 1px solid rgba(244, 240, 232, 0.14);
          background: rgba(27, 27, 25, 0.92);
          color: #f2efe9;
          font-size: 12px;
          font-weight: 600;
          letter-spacing: -0.01em;
          cursor: pointer;
          box-shadow: 0 4px 14px rgba(0, 0, 0, 0.34);
          opacity: 0.58;
          transition: opacity 140ms ease, transform 120ms ease, border-color 140ms ease;
          user-select: none;
        }
        .pill:hover, .pill.menu-open { opacity: 1; border-color: rgba(226, 131, 98, 0.55); }
        .pill:active { transform: scale(0.97); }
        .dot {
          width: 6px;
          height: 6px;
          border-radius: 50%;
          background: #858077;
          transition: background 140ms ease;
        }
        .dot.on { background: #4ba87a; }
        .menu {
          display: none;
          width: 236px;
          padding: 10px;
          border-radius: 10px;
          border: 1px solid rgba(244, 240, 232, 0.12);
          background: #1b1b19;
          color: #f2efe9;
          box-shadow: 0 12px 30px rgba(0, 0, 0, 0.48);
        }
        .menu.open { display: block; }
        .sec-title {
          font-size: 10px;
          font-weight: 600;
          text-transform: uppercase;
          letter-spacing: 0.05em;
          color: #969187;
          margin: 2px 4px 6px;
        }
        .nav-row {
          display: grid;
          grid-template-columns: repeat(3, minmax(0, 1fr));
          gap: 5px;
          margin-bottom: 8px;
        }
        .nav-btn {
          border: 1px solid rgba(244, 240, 232, 0.1);
          background: #232220;
          color: #f2efe9;
          border-radius: 7px;
          padding: 6px 4px;
          font-size: 11px;
          font-weight: 500;
          cursor: pointer;
          transition: background 120ms ease, border-color 120ms ease;
        }
        .nav-btn:hover { background: #2a2926; border-color: rgba(244, 240, 232, 0.18); }
        .nav-btn.primary {
          width: 100%;
          margin-bottom: 8px;
          background: #b84b29;
          border-color: transparent;
          color: #ffffff;
          font-weight: 600;
          padding: 7px 8px;
        }
        .nav-btn.primary:hover { background: #a34021; }
        .divider { height: 1px; background: rgba(244, 240, 232, 0.09); margin: 8px 0; }
        .opt {
          width: 100%;
          display: flex;
          align-items: center;
          justify-content: space-between;
          border: none;
          background: transparent;
          color: #f2efe9;
          padding: 6px 6px;
          border-radius: 7px;
          font-size: 12px;
          cursor: pointer;
          text-align: left;
        }
        .opt:hover { background: rgba(244, 240, 232, 0.06); }
        .opt .hint { font-size: 10px; color: #969187; margin-left: 6px; }
        .switch {
          width: 28px;
          height: 16px;
          border-radius: 999px;
          background: #343330;
          position: relative;
          flex-shrink: 0;
          transition: background 140ms ease;
        }
        .switch::after {
          content: "";
          position: absolute;
          top: 2px;
          left: 2px;
          width: 12px;
          height: 12px;
          border-radius: 50%;
          background: #f2efe9;
          transition: transform 140ms ease;
        }
        .opt.on .switch { background: #b84b29; }
        .opt.on .switch::after { transform: translateX(12px); }
        .opt.master {
          background: rgba(244, 240, 232, 0.05);
          border: 1px solid rgba(244, 240, 232, 0.09);
          font-weight: 600;
          padding: 7px 8px;
          margin-bottom: 6px;
        }
        .opt.master:hover { background: rgba(244, 240, 232, 0.09); }
        .opt.master.on { border-color: rgba(184, 75, 41, 0.45); }
        .sub-opts {
          margin-left: 5px;
          padding-left: 8px;
          border-left: 2px solid rgba(184, 75, 41, 0.45);
          transition: border-color 140ms ease;
        }
        .sub-opts.paused {
          border-left-color: rgba(244, 240, 232, 0.14);
        }
        .sub-opts.paused .opt {
          opacity: 0.56;
        }
        .sub-opts.paused .opt:hover {
          opacity: 0.96;
        }
        .opt-right {
          display: inline-flex;
          align-items: center;
          gap: 6px;
          flex-shrink: 0;
        }
        .saved-dot {
          display: none;
          width: 5px;
          height: 5px;
          border-radius: 50%;
          background: #e28362;
          opacity: 0.85;
        }
        .opt.remembered .saved-dot {
          display: inline-block;
        }
        .paused-note {
          display: none;
          font-size: 10px;
          color: #969187;
          padding: 0 6px 4px;
          line-height: 1.3;
        }
        .paused-note.visible { display: block; }
        .toast {
          position: fixed;
          left: 12px;
          bottom: 50px;
          padding: 6px 11px;
          border-radius: 7px;
          background: #262523;
          border: 1px solid rgba(244, 240, 232, 0.14);
          color: #f2efe9;
          font-size: 11px;
          font-weight: 500;
          box-shadow: 0 6px 18px rgba(0, 0, 0, 0.4);
          opacity: 0;
          pointer-events: none;
          transform: translateY(4px);
          transition: opacity 140ms ease, transform 140ms ease;
        }
        .toast.visible { opacity: 1; transform: translateY(0); }
      </style>
      <div class="wrap">
        <div id="m365-menu" class="menu" role="dialog" aria-label="M365 Lite Quick Controls">
          <div class="sec-title">${APP_TYPE === 'outlook' ? 'Outlook' : 'Teams'} · Jump to</div>
          <div class="nav-row">${navButtons}</div>
          <button class="nav-btn primary" data-nav="inbox" type="button">Proactive Inbox (⌥⇧I)</button>
          <div class="divider"></div>
          <div class="sec-title">View</div>
          <button id="m365-opt-enabled" class="opt master" data-toggle="enabled" type="button">
            <span>Lite Mode <span class="hint">⌥⇧M</span></span>
            <span class="switch"></span>
          </button>
          <div id="m365-sub-opts" class="sub-opts">
            <div id="m365-paused-note" class="paused-note">Paused · click any option to turn on</div>
            <button id="m365-opt-appbar" class="opt" data-toggle="hideAppBar" type="button">
              <span>Hide App Rail</span>
              <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
            </button>
            <button id="m365-opt-topbar" class="opt" data-toggle="hideTopBar" type="button">
              <span>Hide Top Bar <span class="hint">⌥⇧T</span></span>
              <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
            </button>
            ${ribbonToggleHtml}
            <button id="m365-opt-sidebar" class="opt" data-toggle="hideSidebar" type="button">
              <span>${sidebarLabel} <span class="hint">⌥⇧S</span></span>
              <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
            </button>
            <button id="m365-opt-compact" class="opt" data-toggle="compactMode" type="button">
              <span>Compact UI</span>
              <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
            </button>
            <button id="m365-opt-clutter" class="opt" data-toggle="hideClutter" type="button">
              <span>Hide Clutter</span>
              <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
            </button>
            <button id="m365-opt-blur" class="opt" data-toggle="privacyBlur" type="button">
              <span>Privacy Blur <span class="hint">⌥⇧B</span></span>
              <span class="opt-right"><span class="saved-dot"></span><span class="switch"></span></span>
            </button>
          </div>
        </div>
        <button id="m365-pill-btn" class="pill" type="button" title="M365 Lite Controls (Alt+Shift+M to toggle)">
          <span id="m365-status-dot" class="dot"></span>
          <span id="m365-pill-label">Lite</span>
        </button>
        <div id="m365-toast" class="toast" aria-live="polite"></div>
      </div>
    `;

    const pillBtn = pillShadow.getElementById('m365-pill-btn');
    pillBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      menuOpen = !menuOpen;
      pillBtn.classList.toggle('menu-open', menuOpen);
      renderPillState();
    });

    pillShadow.querySelectorAll('[data-toggle]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const key = btn.getAttribute('data-toggle');
        const wasEnabled = Boolean(settings.enabled);
        const next = applyLiteToggle(settings, key, { appType: APP_TYPE });
        persistSettings(next);
        if (key === 'enabled') {
          showToast(next.enabled ? 'Lite Mode: ON' : 'Full UI Mode');
        } else if (!wasEnabled && next.enabled) {
          showToast('Lite Mode resumed');
        } else if (wasEnabled && !next.enabled) {
          showToast('All options off · Full UI Mode');
        }
      });
    });

    pillShadow.querySelectorAll('[data-nav]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const target = btn.getAttribute('data-nav');
        menuOpen = false;
        pillBtn.classList.remove('menu-open');
        renderPillState();
        navigateSection(target);
      });
    });

    document.addEventListener('click', (e) => {
      if (!menuOpen) return;
      if (e.target !== pillHost) {
        menuOpen = false;
        pillBtn.classList.remove('menu-open');
        renderPillState();
      }
    });

    document.body.appendChild(pillHost);
    renderPillState();
  }

  function applySettings() {
    applyRootClasses();
    renderPillState();
    scheduleLayoutSync();
  }

  function handleKeydown(e) {
    if (!e.altKey || !e.shiftKey || e.ctrlKey || e.metaKey) return;
    const code = e.code;

    const toggleShortcut = (key, onMsg, offMsg) => {
      const wasEnabled = Boolean(settings.enabled);
      const next = applyLiteToggle(settings, key, { appType: APP_TYPE });
      persistSettings(next);
      if (key === 'enabled') {
        showToast(next.enabled ? onMsg : offMsg);
        return;
      }
      const label = next[key] ? onMsg : offMsg;
      if (!wasEnabled && next.enabled) {
        showToast(`Lite Mode ON · ${label}`);
      } else if (wasEnabled && !next.enabled) {
        showToast(`${label} · Full UI Mode`);
      } else {
        showToast(label);
      }
    };

    if (code === 'KeyM') {
      e.preventDefault();
      toggleShortcut('enabled', 'M365 Lite: ON', 'Full UI Mode');
    } else if (code === 'KeyS') {
      e.preventDefault();
      toggleShortcut('hideSidebar', 'Sidebar hidden', 'Sidebar shown');
    } else if (code === 'KeyT') {
      e.preventDefault();
      toggleShortcut('hideTopBar', 'Top bar hidden', 'Top bar shown');
    } else if (code === 'KeyR' && APP_TYPE === 'outlook') {
      e.preventDefault();
      toggleShortcut('hideRibbon', 'Ribbon hidden', 'Ribbon shown');
    } else if (code === 'KeyB') {
      e.preventDefault();
      toggleShortcut('privacyBlur', 'Privacy Blur: ON', 'Privacy Blur: OFF');
    } else if (code === 'KeyI') {
      e.preventDefault();
      chrome.runtime.sendMessage({ type: 'M365_OPEN_SIDEPANEL' }).catch(() => {});
    } else if (code === 'KeyK') {
      e.preventDefault();
      navigateSection('search');
    }
  }

  function collectDiagnostics() {
    const areas = findLayoutAreas();
    const describe = (el) => {
      if (!el) return null;
      const rect = el.getBoundingClientRect();
      const parent = el.parentElement;
      const parentStyle = parent ? getComputedStyle(parent) : null;
      return {
        tag: el.tagName.toLowerCase(),
        id: el.id || null,
        dataTid: el.getAttribute('data-tid'),
        dataAppSection: el.getAttribute('data-app-section'),
        rect: {
          x: Math.round(rect.x),
          y: Math.round(rect.y),
          w: Math.round(rect.width),
          h: Math.round(rect.height),
        },
        parentDisplay: parentStyle ? parentStyle.display : null,
      };
    };

    return {
      appType: APP_TYPE,
      url: location.href,
      settings,
      detectedTids: Array.from(document.querySelectorAll('[data-tid^="app-layout-area--"]')).map((el) =>
        el.getAttribute('data-tid')
      ),
      detectedAppSections: Array.from(document.querySelectorAll('[data-app-section]')).map((el) =>
        el.getAttribute('data-app-section')
      ),
      areas: {
        nav: describe(areas.nav),
        titleBar: describe(areas.titleBar),
        ribbon: describe(areas.ribbon),
        midNav: describe(areas.midNav),
        main: describe(areas.main),
      },
    };
  }

  applyRootClasses();

  try {
    chrome.storage.sync.get([STORAGE_KEY], (result) => {
      if (chrome.runtime.lastError) return;
      settings = normalizeSettings(result[STORAGE_KEY]);
      saveLocalMirror(settings);
      applySettings();
    });

    chrome.storage.onChanged.addListener((changes, areaName) => {
      if (areaName !== 'sync' || !changes[STORAGE_KEY]) return;
      settings = normalizeSettings(changes[STORAGE_KEY].newValue);
      saveLocalMirror(settings);
      applySettings();
    });

    chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
      if (!msg || typeof msg !== 'object') return;
      if (msg.type === 'M365_GET_DIAGNOSTICS') {
        sendResponse(collectDiagnostics());
      } else if (msg.type === 'M365_NAVIGATE') {
        navigateSection(msg.section);
        sendResponse({ ok: true });
      }
    });
  } catch {
    // Graceful fallback
  }

  function initDomHooks() {
    mountFloatingPill();
    applySettings();

    const observer = new MutationObserver(() => {
      scheduleLayoutSync();
    });
    observer.observe(document.documentElement, {
      childList: true,
      subtree: true,
    });

    window.addEventListener('resize', scheduleLayoutSync, { passive: true });
    window.addEventListener('keydown', handleKeydown, true);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initDomHooks, { once: true });
  } else {
    initDomHooks();
  }
})();
