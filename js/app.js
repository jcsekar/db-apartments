/* DB Apartments — Main Application Controller */
(function () {
  'use strict';

  const {
    FLAT_NOS, PAYMENT_MODES, hashPin, verifyPin, uid, todayISO, currentMonthISO,
    addMonthsToDate, formatINR, formatDate, formatMonth, createEmptyDatabase, createSampleDatabase
  } = window.DBAData;
  const Storage = window.DBAStorage;
  const Calc = window.DBACalc;
  const Sync = window.DBASync;
  const Excel = window.DBAExcel;
  const Charts = window.DBACharts;
  const { esc, ICONS, toast, openModal, closeModal, confirmModal, openLightbox, formatKB } = window.DBAUI;

  const HEAD_COLORS = ['#2f4fd0', '#0284c7', '#4f46e5', '#7c3aed', '#10b981', '#f59e0b', '#ea580c', '#dc2626', '#06b6d4', '#64748b', '#db2777', '#4338ca'];

  const NAV_ITEMS = [
    { id: 'home', label: 'Home', title: 'Home Dashboard', icon: ICONS.home, mobile: true },
    { id: 'collections', label: 'Collections', title: 'Collections Ledger', icon: ICONS.wallet, mobile: true },
    { id: 'expenses', label: 'Expenses', title: 'Expenses & Bills', icon: ICONS.receipt, mobile: true },
    { id: 'capex', label: 'CapEx', title: 'CapEx', icon: ICONS.capex, mobile: true },
    { id: 'pending', label: 'Pending', title: 'Pending Dues', icon: ICONS.alert, mobile: true },
    { id: 'reports', label: 'Reports', title: 'Reports', icon: ICONS.chart, mobile: false },
    { id: 'flats', label: 'Flats', title: 'Flats & Owners', icon: ICONS.building, mobile: false },
    { id: 'settings', label: 'Settings', title: 'Admin, Heads & Sync', icon: ICONS.settings, mobile: false }
  ];

  const state = {
    db: null,
    meta: { dirty: false, lastPublishedAt: null, lastSyncedAt: null },
    view: 'home',
    isAdmin: false,
    online: navigator.onLine,
    pendingTab: 'summary',
    reportTab: 'headwise',
    reportPreset: 'this_month',
    reportFrom: Calc.getPresetRange('this_month').from,
    reportTo: Calc.getPresetRange('this_month').to,
    colPreset: 'all',
    colFrom: '',
    colTo: '',
    colFlat: 'ALL',
    colType: 'ALL',
    expPreset: 'all',
    expFrom: '',
    expTo: '',
    expHead: 'ALL',
    expType: 'ALL',
    expSearch: ''
  };

  /* -------------------- Persistence & Sync -------------------- */

  let autoSaveTimer = null;
  let isPublishing = false;

  async function saveState(markDirty) {
    state.db.updatedAt = new Date().toISOString();
    if (markDirty !== false) state.meta.dirty = true;
    await Storage.saveLocalData(state.db);
    await Storage.saveMeta(state.meta);
    updateTopIndicators();
    if (markDirty !== false) {
      scheduleAutoSaveToSheet();
    }
  }

  function scheduleAutoSaveToSheet() {
    const cfg = Sync.getConfig(state.db);
    if (!cfg.appsScriptUrl || !navigator.onLine) return;
    if (autoSaveTimer) clearTimeout(autoSaveTimer);
    autoSaveTimer = setTimeout(() => {
      autoSaveToSheet(true);
    }, 1500);
  }

  async function autoSaveToSheet(silent) {
    if (isPublishing || !navigator.onLine) return;
    const cfg = Sync.getConfig(state.db);
    if (!cfg.appsScriptUrl) return;
    isPublishing = true;
    try {
      const res = await Sync.publishToSheets(state.db);
      state.db = res.updatedData;
      state.meta.dirty = false;
      state.meta.lastPublishedAt = new Date().toISOString();
      state.meta.lastSyncedAt = state.meta.lastPublishedAt;
      await Storage.saveLocalData(state.db);
      await Storage.saveMeta(state.meta);
      updateTopIndicators();
      toast(silent ? 'Data stored in server ✓' : 'Data stored in server!', 'success', silent ? 2200 : 3500);
    } catch (err) {
      if (!silent) toast(err.message || 'Sync to server failed.', 'error', 4800);
      else toast('Auto-sync pending — will retry when online.', 'warn', 2600);
    } finally {
      isPublishing = false;
    }
  }

  async function refreshOnlineData(silent) {
    if (!navigator.onLine || isPublishing) {
      if (!silent && !navigator.onLine) toast('You are offline — showing saved local data.', 'warn');
      return;
    }
    try {
      const { data: remoteDb, source } = await Sync.fetchRemoteData(state.db);
      const localTs = state.db?.updatedAt || '';
      const remoteTs = remoteDb?.updatedAt || '';

      const sourceLabel = (source === 'gsheets-webapp' || source === 'gsheets-tabs' || source === 'gsheets-public')
        ? 'server'
        : 'app data';

      const isSheetSource = source === 'gsheets-webapp' || source === 'gsheets-tabs' || source === 'gsheets-public';
      if (isSheetSource || (!state.meta.dirty && remoteTs && remoteTs > localTs)) {
        state.db = remoteDb;
        state.meta.dirty = false;
        state.meta.lastSyncedAt = new Date().toISOString();
        await Storage.saveLocalData(state.db);
        await Storage.saveMeta(state.meta);
        render();
        if (!silent) toast(`Synced latest data from ${sourceLabel}.`, 'success');
      } else if (state.meta.dirty && !silent) {
        toast('You have unsynced local changes. Click "Sync Now" to save them.', 'warn');
      } else if (!silent) {
        state.meta.lastSyncedAt = new Date().toISOString();
        await Storage.saveMeta(state.meta);
        toast(`Up to date (${sourceLabel}).`, 'success');
      }
      updateTopIndicators();
    } catch (err) {
      if (!silent) toast('Could not fetch online updates: ' + err.message, 'warn');
    }
  }

  async function publishOnline() {
    const cfg = Sync.getConfig(state.db);
    if (!cfg.appsScriptUrl) {
      toast('Server sync is not configured.', 'warn');
      return;
    }
    toast('Storing data in server…', 'info', 2000);
    await autoSaveToSheet(false);
    render();
  }

  /* -------------------- Navigation & Shell -------------------- */

  // Entrance motion plays when a page is opened, not on every data refresh
  let enterTimer = null;
  function playEntrance() {
    const el = document.getElementById('viewContainer');
    clearTimeout(enterTimer);
    el.classList.add('view-enter');
    enterTimer = setTimeout(() => el.classList.remove('view-enter'), 1300);
  }

  function navigate(viewId) {
    if (viewId !== state.view) playEntrance();
    state.view = viewId;
    render();
    window.scrollTo({ top: 0, behavior: 'instant' });
  }

  function openFlatDues(flatNo) {
    state.pendingTab = 'summary';
    navigate('pending');
    const row = document.querySelector(`[data-pending-flat="${flatNo}"]`);
    if (!row) return;
    row.classList.add('row-focus');
    row.scrollIntoView({ block: 'center', behavior: 'instant' });
  }

  function updateTopIndicators() {
    const netPill = document.getElementById('netStatusPill');
    const netText = document.getElementById('netStatusText');
    const pubPill = document.getElementById('syncPublishPill');
    const admBtn = document.getElementById('adminToggleBtn');
    const admText = document.getElementById('adminToggleText');
    const aptName = state.db?.settings?.apartmentName || 'DB Apartments';

    document.getElementById('sidebarAptName').textContent = aptName;
    if (state.online) {
      netPill.className = 'pill online';
      netText.textContent = 'Online';
    } else {
      netPill.className = 'pill offline';
      netText.textContent = 'Offline';
    }

    if (state.isAdmin && state.meta.dirty) {
      pubPill.className = 'pill dirty';
      pubPill.innerHTML = `<span class="pill-dot"></span><span>Save</span>`;
    } else {
      pubPill.className = 'pill hidden';
    }

    if (state.isAdmin) {
      admBtn.className = 'pill admin-on';
      admBtn.innerHTML = `${ICONS.unlock}<span>Admin On</span>`;
      if (admText) admText.textContent = 'Admin On';
    } else {
      admBtn.className = 'pill admin-off';
      admBtn.innerHTML = `${ICONS.lock}<span>Admin</span>`;
      if (admText) admText.textContent = 'Admin';
    }

    const navInfo = NAV_ITEMS.find((n) => n.id === state.view) || NAV_ITEMS[0];
    document.getElementById('pageTitle').textContent = navInfo.title;
    document.getElementById('pageSubtitle').textContent = `${aptName} • ${state.isAdmin ? 'Admin Edit Mode' : 'Resident View'}`;

    const admin = state.db?.settings?.admin || {};
    const chip = document.getElementById('sidebarAdminChip');
    if (chip) {
      chip.innerHTML = `
        <strong>Trustee: ${esc(admin.name || '—')} (${esc(admin.flatNo || '—')})</strong>
        <div>Rate: ${formatINR(Calc.getCurrentRate(state.db))}/mo</div>
        <div>Next Rotation: ${formatDate(admin.nextRotationDate)}</div>
      `;
    }
  }

  function renderNav() {
    const summary = Calc.computeTrusteeSummary(state.db);
    const pendingFlatsCount = summary.pendingSummary.flats.filter((f) => f.totalPending > 0.01).length;
    const reimbPendingCount = summary.capexList.filter((c) => c.reimbursementPending > 0.01).length;

    const sidebarNav = document.getElementById('sidebarNav');
    sidebarNav.innerHTML = NAV_ITEMS.map((item) => {
      let badge = '';
      if (item.id === 'pending' && pendingFlatsCount > 0) badge = `<span class="nav-badge">${pendingFlatsCount}</span>`;
      if (item.id === 'capex' && reimbPendingCount > 0) badge = `<span class="nav-badge nav-badge-capex">${reimbPendingCount}</span>`;
      return `<button type="button" class="nav-item ${state.view === item.id ? 'active' : ''}" data-nav="${item.id}" ${state.view === item.id ? 'aria-current="page"' : ''}>${item.icon}<span>${item.label}</span>${badge}</button>`;
    }).join('');

    const bottomNav = document.getElementById('bottomNav');
    const mobileItems = [
      { id: 'home', label: 'Home', icon: ICONS.home },
      { id: 'collections', label: 'Collect', icon: ICONS.wallet },
      { id: 'expenses', label: 'Expenses', icon: ICONS.receipt },
      { id: 'reports', label: 'Reports', icon: ICONS.chart },
      { id: 'more', label: 'More', icon: ICONS.more }
    ];
    const isMoreActive = ['capex', 'pending', 'flats', 'settings'].includes(state.view);
    bottomNav.innerHTML = mobileItems.map((item) => {
      const act = item.id === 'more' ? isMoreActive : state.view === item.id;
      return `<button type="button" class="bnav-item ${act ? 'active' : ''}" data-bnav="${item.id}" ${act ? 'aria-current="page"' : ''}>${item.icon}<span>${item.label}</span>${item.id === 'more' && pendingFlatsCount > 0 ? `<span class="bnav-badge" aria-label="${pendingFlatsCount} flats with pending dues">${pendingFlatsCount}</span>` : ''}</button>`;
    }).join('');

    sidebarNav.querySelectorAll('[data-nav]').forEach((btn) => {
      btn.onclick = () => navigate(btn.dataset.nav);
    });
    bottomNav.querySelectorAll('[data-bnav]').forEach((btn) => {
      btn.onclick = () => {
        if (btn.dataset.bnav === 'more') openMobileMoreMenu();
        else navigate(btn.dataset.bnav);
      };
    });
  }

  function openMobileMoreMenu() {
    const items = [
      { id: 'capex', title: 'CapEx & Reimbursements', sub: 'Owners-only capital expenses & owner payouts', icon: ICONS.capex },
      { id: 'pending', title: 'Pending Dues & Matrix', sub: 'Unpaid maintenance & CapEx shares per flat', icon: ICONS.alert },
      { id: 'flats', title: 'Flats, Owners & Tenants', sub: 'Directory of all 8 flats (F1–T2)', icon: ICONS.building },
      { id: 'settings', title: 'Admin, Heads & Sync', sub: '6-month rotation, rate changes, Excel & server sync', icon: ICONS.settings }
    ];
    openModal({
      title: 'More Sections',
      bodyHTML: `
        <div style="display:flex;flex-direction:column;gap:8px;">
          ${items.map((it) => `
            <button type="button" class="card" data-more="${it.id}" style="margin:0;display:flex;align-items:center;gap:12px;text-align:left;cursor:pointer;">
              <span style="color:var(--primary);display:flex;">${it.icon}</span>
              <span style="flex:1;"><strong style="display:block;">${esc(it.title)}</strong><span class="xs muted">${esc(it.sub)}</span></span>
            </button>
          `).join('')}
          <button type="button" class="btn btn-primary btn-block mt-1" id="moreExcelBtn">${ICONS.download}<span>Download Excel (.xlsx)</span></button>
        </div>
      `,
      onMount: (root) => {
        root.querySelectorAll('[data-more]').forEach((b) => {
          b.onclick = () => { closeModal(); navigate(b.dataset.more); };
        });
        document.getElementById('moreExcelBtn').onclick = () => { closeModal(); doExcelExport(); };
      }
    });
  }

  /* -------------------- Admin Auth -------------------- */

  function handleAdminToggle() {
    if (state.isAdmin) {
      state.isAdmin = false;
      updateTopIndicators();
      render();
      toast('Switched back to Read-Only Resident View.', 'info');
      return;
    }
    const admin = state.db.settings.admin || {};
    openModal({
      title: 'Unlock Admin Edit Mode',
      bodyHTML: `
        <p class="small muted mt-0">Everyone can view the ledger online. Only the current Admin / Trustee (<strong>${esc(admin.name || 'Trustee')} • ${esc(admin.flatNo || '—')}</strong>) can add, edit, or delete entries.</p>
        <form id="adminPinForm">
          <div class="field">
            <label for="adminPinInput">Enter Admin PIN</label>
            <input type="password" inputmode="numeric" id="adminPinInput" class="input" placeholder="••••" autocomplete="off" required autofocus />
          </div>
          <div id="adminPinErr" class="xs text-danger mt-1 hidden"></div>
        </form>
      `,
      footerHTML: `
        <button type="button" class="btn" id="pinCancel">Cancel</button>
        <button type="submit" form="adminPinForm" class="btn btn-primary">${ICONS.unlock}<span>Unlock Admin</span></button>
      `,
      onMount: () => {
        document.getElementById('pinCancel').onclick = closeModal;
        const input = document.getElementById('adminPinInput');
        setTimeout(() => input && input.focus(), 60);
        document.getElementById('adminPinForm').onsubmit = async (e) => {
          e.preventDefault();
          const ok = await verifyPin(input.value.trim(), admin.pinHash);
          if (!ok) {
            const err = document.getElementById('adminPinErr');
            err.textContent = 'Incorrect Admin PIN. Please try again.';
            err.classList.remove('hidden');
            input.select();
            return;
          }
          state.isAdmin = true;
          closeModal();
          updateTopIndicators();
          render();
          toast('Admin Mode unlocked. Remember to publish changes online!', 'success');
        };
      }
    });
  }

  /* -------------------- Excel Export -------------------- */

  function doExcelExport(fromDate, toDate, label) {
    try {
      const f = fromDate !== undefined ? fromDate : state.reportFrom;
      const t = toDate !== undefined ? toDate : state.reportTo;
      const lbl = label || (f || t ? `${formatDate(f)} to ${formatDate(t)}` : 'All Time');
      const file = Excel.exportWorkbook(state.db, { fromDate: f, toDate: t, periodLabel: lbl });
      toast(`Downloaded ${file}`, 'success');
    } catch (err) {
      toast('Excel export failed: ' + err.message, 'error');
    }
  }

  /* -------------------- Shared Helpers -------------------- */

  function requireAdmin() {
    if (!state.isAdmin) {
      handleAdminToggle();
      return false;
    }
    return true;
  }

  function renderBillBadge(images, caption) {
    const list = (images || []).filter((i) => i && i.dataUrl);
    if (!list.length) return `<span class="xs muted">No bill</span>`;
    return `<button type="button" class="bill-thumb-btn" data-view-bill="${esc(caption)}" data-bill-json="${esc(JSON.stringify(list))}">
      <img src="${list[0].dataUrl}" alt="Bill" />
      <span>${list.length > 1 ? list.length + ' Bills' : 'View Bill'}</span>
    </button>`;
  }

  function bindBillViewers(container) {
    container.querySelectorAll('[data-bill-json]').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        try {
          const imgs = JSON.parse(btn.dataset.billJson);
          openLightbox(imgs, 0, btn.dataset.viewBill);
        } catch (_) {}
      };
    });
  }

  function renderPresetButtons(current, prefix) {
    const list = [
      { id: 'this_month', label: 'This Month' },
      { id: 'last_month', label: 'Last Month' },
      { id: 'last_3', label: 'Last 3M' },
      { id: 'last_6', label: 'Last 6M' },
      { id: 'this_year', label: 'This Year' },
      { id: 'all', label: 'All Time' }
    ];
    return `<div class="preset-row">${list.map((p) =>
      `<button type="button" class="preset-btn ${current === p.id ? 'active' : ''}" data-${prefix}-preset="${p.id}">${p.label}</button>`
    ).join('')}</div>`;
  }

  function copyText(text, okMsg) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => toast(okMsg || 'Copied!', 'success')).catch(() => fallbackCopy(text, okMsg));
    } else {
      fallbackCopy(text, okMsg);
    }
  }
  function fallbackCopy(text, okMsg) {
    const ta = document.createElement('textarea');
    ta.value = text;
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); toast(okMsg || 'Copied!', 'success'); } catch (_) {}
    ta.remove();
  }

  // Wide tables become readable cards on phones: each cell carries its column label.
  const KEY_COLUMNS = ['Amount', 'Total Pending', 'Total (₹)'];
  const WIDE_COLUMNS = ['Description / Vendor', 'Description', 'Action', 'Actions'];

  function enhanceTables(root) {
    root.querySelectorAll('.table-wrap > table:not(.matrix-table)').forEach((table) => {
      const heads = Array.from(table.querySelectorAll('thead th')).map((th) => th.textContent.trim());
      if (heads.length < 5) return;
      table.classList.add('stack-table');
      table.querySelectorAll('tbody tr, tfoot tr').forEach((tr) => {
        let col = 0;
        Array.from(tr.cells).forEach((td) => {
          const span = td.colSpan || 1;
          const label = span === 1 ? (heads[col] || '') : '';
          const text = td.textContent.trim();
          const val = document.createElement('div');
          val.className = 'cell-val';
          while (td.firstChild) val.appendChild(td.firstChild);
          td.appendChild(val);
          td.dataset.label = label;
          if (KEY_COLUMNS.includes(label)) td.classList.add('cell-key');
          if (WIDE_COLUMNS.includes(label)) td.classList.add('cell-wide');
          if (!val.querySelector('button, img, input, select') && (!text || text === '—' || text === 'No bill')) td.classList.add('cell-blank');
          col += span;
        });
      });
    });
  }

  function enhanceKeyboard(root) {
    root.querySelectorAll('[role="button"][tabindex]').forEach((node) => {
      node.onkeydown = (e) => {
        if (e.target === node && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); node.click(); }
      };
    });
  }

  /* -------------------- Master Render -------------------- */

  function render() {
    updateTopIndicators();
    renderNav();
    const el = document.getElementById('viewContainer');
    switch (state.view) {
      case 'home': renderHome(el); break;
      case 'collections': renderCollections(el); break;
      case 'expenses': renderExpenses(el); break;
      case 'capex': renderCapex(el); break;
      case 'pending': renderPending(el); break;
      case 'reports': renderReports(el); break;
      case 'flats': renderFlats(el); break;
      case 'settings': renderSettings(el); break;
      default: renderHome(el);
    }
    bindBillViewers(el);
    enhanceTables(el);
    enhanceKeyboard(el);
    const activePreset = el.querySelector('.preset-btn.active');
    if (activePreset) activePreset.parentElement.scrollLeft = activePreset.offsetLeft - activePreset.parentElement.offsetLeft - 16;
  }

  /* ==================== 1. HOME DASHBOARD ==================== */

  // The building itself: one window per flat, lit when that flat has no dues
  function renderBuilding(flats) {
    const spots = {
      T1: [62, 34], T2: [122, 34],
      S1: [47, 70], S2: [92, 70], S3: [137, 70],
      F1: [47, 106], F2: [92, 106], F3: [137, 106]
    };
    const clear = flats.filter((f) => f.totalPending <= 0.01).length;
    const windows = flats.filter((f) => spots[f.flatNo]).map((f) => {
      const [x, y] = spots[f.flatNo];
      const lit = f.totalPending <= 0.01;
      return `<g class="win ${lit ? 'lit' : ''}" data-flat-go="${f.flatNo}"><title>${f.flatNo}: ${lit ? 'all clear' : 'due ' + formatINR(f.totalPending, 0)}</title><rect x="${x}" y="${y}" width="32" height="24" rx="3"/><text x="${x + 16}" y="${y + 16}">${f.flatNo}</text></g>`;
    }).join('');
    return `
      <div class="hero-building">
        <div class="hero-caption"><strong>${clear} of ${flats.length}</strong> flats all clear</div>
        <svg viewBox="0 0 216 166" role="img" aria-label="${clear} of ${flats.length} flats have no dues; their windows are lit">
          <rect x="128" y="8" width="26" height="16" rx="3" fill="#4657a8"/>
          <path d="M50 24h116v36H50z" fill="#5668bd"/>
          <path d="M36 60h144v106H36z" fill="#4c5db0"/>
          <path d="M46 22h124v5H46zM32 60h152v5H32z" fill="#7284d8"/>
          ${windows}
          <path d="M94 142a3 3 0 0 1 3-3h22a3 3 0 0 1 3 3v24H94z" fill="#1b2450"/>
          <circle cx="116" cy="154" r="1.6" fill="#ffb340"/>
          <path d="M0 166c2-16 10-24 18-24s15 8 17 24zM182 166c1-12 7-18 14-18s13 6 15 18z" fill="#3a4a98"/>
        </svg>
      </div>`;
  }

  // Count the balance up once, on the first open only
  let balanceShown = false;
  function countUpBalance(node, value) {
    if (balanceShown || !node || !(value > 0)) return;
    balanceShown = true;
    if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    const final = node.textContent;
    const start = performance.now();
    const length = 700;
    const tick = (now) => {
      const t = Math.min(1, (now - start) / length);
      if (t >= 1) { node.textContent = final; return; }
      node.textContent = formatINR(Math.round(value * (1 - Math.pow(1 - t, 3))), 0);
      requestAnimationFrame(tick);
    };
    requestAnimationFrame(tick);
    setTimeout(() => { node.textContent = final; }, length + 100); // also covers background tabs
  }

  function renderHome(el) {
    const s = Calc.computeTrusteeSummary(state.db);
    const admin = state.db.settings.admin || {};
    const cm = currentMonthISO();
    const cmRange = Calc.getPresetRange('this_month');
    const cmHeadwise = Calc.computeHeadwiseExpenses(state.db, cmRange.from, cmRange.to, 'ALL');
    const lmRange = Calc.getPresetRange('last_month');
    const showLastMonth = !cmHeadwise.rows.length;
    const homeHeadwise = showLastMonth ? Calc.computeHeadwiseExpenses(state.db, lmRange.from, lmRange.to, 'ALL') : cmHeadwise;
    const homeHeadMonth = formatMonth(showLastMonth ? lmRange.from.slice(0, 7) : cm);
    const headMap = Calc.getHeadMap(state.db);
    const flatMap = Calc.getFlatMap(state.db);

    const recentCols = (state.db.collections || []).slice().sort((a, b) => (b.receiptDate || '').localeCompare(a.receiptDate || '')).slice(0, 5);
    const recentExps = (state.db.expenses || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || '')).slice(0, 5);

    const sampleBanner = state.db.isSampleData ? `
      <div class="banner banner-info">
        <div class="banner-body"><strong>Sample Data Loaded:</strong> Viewing example records for DB Apartments (8 flats, 3 tenants, ₹2,500/mo &amp; 1 owner-paid CapEx). ${state.isAdmin ? 'Clear sample data anytime to enter your real figures.' : 'Admin can unlock and clear sample data in Settings.'}</div>
        ${state.isAdmin ? `<div class="banner-actions"><button class="btn btn-sm" id="homeStartFreshBtn">Start Fresh</button></div>` : ''}
      </div>` : '';

    const defaultPinBanner = (state.isAdmin && admin.pinIsDefault) ? `
      <div class="banner banner-warn">
        <div class="banner-body"><strong>Security Tip:</strong> You are still using the default Admin PIN. Change it to your own PIN before publishing online.</div>
        <div class="banner-actions"><button class="btn btn-sm btn-primary" id="homeChangePinBtn">Change PIN</button></div>
      </div>` : '';

    const rotationBanner = (s.daysToRotation !== null && s.daysToRotation <= 30) ? `
      <div class="banner ${s.daysToRotation < 0 ? 'banner-danger' : 'banner-warn'}">
        <div class="banner-body"><strong>6-Month Admin Rotation ${s.daysToRotation < 0 ? 'Overdue' : 'Due Soon'}:</strong> Current Trustee <strong>${esc(admin.name)} (${esc(admin.flatNo)})</strong> term ends <strong>${formatDate(admin.nextRotationDate)}</strong> (${s.daysToRotation < 0 ? Math.abs(s.daysToRotation) + ' days overdue' : s.daysToRotation + ' days left'}).</div>
        ${state.isAdmin ? `<div class="banner-actions"><button class="btn btn-sm" id="homeRotateBtn">Handover Admin</button></div>` : ''}
      </div>` : '';

    el.innerHTML = `
      ${sampleBanner}
      ${defaultPinBanner}
      ${rotationBanner}

      <!-- HERO: Available Balance with Trustee -->
      <section class="hero-card">
        <div class="hero-top">
          <div class="hero-text">
            <h2 class="hero-label">Available Balance with Trustee</h2>
            <div class="hero-amount">${formatINR(s.trusteeBalance)}</div>
            <div class="hero-sub">
              <span>Trustee: <strong>${esc(admin.name || '—')}</strong> (${esc(admin.flatNo || '—')})</span>
              <span>Fixed Rate: <strong>${formatINR(s.currentRate)}/month</strong></span>
              <span>${s.pendingSummary.ownerCount} Owners (${s.pendingSummary.tenantCount} Tenants)</span>
            </div>
          </div>
          ${renderBuilding(s.pendingSummary.flats)}
        </div>
      </section>

      <!-- KPI Cards -->
      <section class="kpi-grid">
        <div class="kpi-card accent-danger" role="button" tabindex="0" data-go="pending">
          <span class="kpi-icon" aria-hidden="true">${ICONS.alert}</span>
          <div class="kpi-label">Maint. Pending</div>
          <div class="kpi-value text-danger">${formatINR(s.pendingSummary.totalMaintPending)}</div>
          <div class="kpi-note">${s.pendingSummary.flats.filter((f) => f.maintPending > 0.01).length} of 8 flats pending</div>
        </div>
        <div class="kpi-card accent-capex" role="button" tabindex="0" data-go="capex">
          <span class="kpi-icon" aria-hidden="true">${ICONS.capex}</span>
          <div class="kpi-label">CapEx Pending</div>
          <div class="kpi-value text-capex">${formatINR(s.pendingSummary.totalCapexPending)}</div>
          <div class="kpi-note">Owners only • Not tenants</div>
        </div>
        <div class="kpi-card accent-success" role="button" tabindex="0" data-go="collections">
          <span class="kpi-icon" aria-hidden="true">${ICONS.wallet}</span>
          <div class="kpi-label">${formatMonth(cm)} Collected</div>
          <div class="kpi-value text-success">${formatINR(s.cmCollections)}</div>
          <div class="kpi-note">By date of receipt</div>
        </div>
        <div class="kpi-card accent-warn" role="button" tabindex="0" data-go="reports">
          <span class="kpi-icon" aria-hidden="true">${ICONS.receipt}</span>
          <div class="kpi-label">${formatMonth(cm)} Expenses</div>
          <div class="kpi-value">${formatINR(s.cmExpenses)}</div>
          <div class="kpi-note">${cmHeadwise.count} bills this month</div>
        </div>
      </section>

      <!-- Quick Actions -->
      <section class="quick-actions">
        ${state.isAdmin ? `
          <button type="button" class="btn btn-primary" id="qaAddCol">${ICONS.plus}<span>Record Collection</span></button>
          <button type="button" class="btn btn-capex" id="qaAddExp">${ICONS.plus}<span>Book Expense / CapEx</span></button>
          <button type="button" class="btn" id="qaExcel">${ICONS.download}<span>Download Excel</span></button>
          <button type="button" class="btn" id="qaPublish">${ICONS.upload}<span>Publish Online</span></button>
        ` : `
          <button type="button" class="btn btn-primary" data-go="pending">${ICONS.alert}<span>Pending Dues</span></button>
          <button type="button" class="btn" data-go="reports">${ICONS.chart}<span>Head-wise Report</span></button>
          <button type="button" class="btn" data-go="capex">${ICONS.capex}<span>CapEx &amp; Reimb.</span></button>
          <button type="button" class="btn" id="qaExcel">${ICONS.download}<span>Download Excel</span></button>
        `}
      </section>

      <!-- 8 Flats Status Strip -->
      <section class="card">
        <div class="card-header">
          <div>
            <h2 class="card-title">${ICONS.building} Flats Status (F1–T2)</h2>
            <div class="card-subtitle">${s.pendingSummary.ownerCount - s.pendingSummary.tenantCount} Owner-occupied • ${s.pendingSummary.tenantCount} Tenant-occupied</div>
          </div>
          <button type="button" class="btn btn-sm" data-go="flats">${state.isAdmin ? 'Manage Flats' : 'View Flats'}</button>
        </div>
        <div class="flat-strip">
          ${s.pendingSummary.flats.map((f) => {
            const cls = f.totalPending <= 0.01 ? 'paid' : (f.totalPending <= s.currentRate * 1.5 ? 'partial' : 'pending');
            return `
              <button type="button" class="flat-tile ${cls}" data-flat-go="${f.flatNo}">
                <div class="flat-tile-top">
                  <span class="flat-no-badge">${f.flatNo}</span>
                  <span class="flat-occ">${f.occupiedBy === 'Tenant' ? 'Tenant' : 'Owner'}</span>
                </div>
                <div class="flat-owner-mini" title="${esc(f.ownerName)}">${esc(f.ownerName)}</div>
                <div class="flat-status-amt">
                  ${f.totalPending <= 0.01 ? 'Clear ✓' : 'Due ' + formatINR(f.totalPending, 0)}
                </div>
              </button>
            `;
          }).join('')}
        </div>
      </section>

      <!-- Charts Row -->
      <div class="grid-2">
        <section class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">${ICONS.chart} Monthly Cashflow</h2>
              <div class="card-subtitle">Collections vs Expenses (by date)</div>
            </div>
            <div class="xs" style="display:flex;gap:10px;align-items:center;">
              <span style="display:inline-flex;align-items:center;gap:4px;"><span class="color-dot dot-collected"></span>Collected</span>
              <span style="display:inline-flex;align-items:center;gap:4px;"><span class="color-dot dot-spent"></span>Spent</span>
            </div>
          </div>
          ${Charts.renderMonthlyBarSVG(state.db, s.pendingSummary.months)}
        </section>

        <section class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">${ICONS.receipt} Head-wise • ${homeHeadMonth}</h2>
              <div class="card-subtitle">${showLastMonth ? `Nothing booked in ${formatMonth(cm)} yet, so showing last month` : 'Open the full report for any other period'}</div>
            </div>
            <button type="button" class="btn btn-sm" data-go="reports">Full Report</button>
          </div>
          <div class="donut-wrap">
            ${homeHeadwise.rows.length ? Charts.renderDonutSVG(homeHeadwise.rows, homeHeadwise.grandTotal, homeHeadMonth.split(' ')[0]) : ''}
            <div class="head-legend">
              ${homeHeadwise.rows.length ? homeHeadwise.rows.slice(0, 5).map((r) => `
                <div class="head-bar-row" role="button" tabindex="0" data-go="reports">
                  <div class="head-bar-top">
                    <span style="display:inline-flex;align-items:center;gap:7px;font-weight:600;min-width:0;">
                      <span class="color-dot" style="background:${Charts.headTone(r.color)};"></span>
                      <span style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(r.name)}</span>
                    </span>
                    <strong class="money">${formatINR(r.total, 0)}</strong>
                  </div>
                  <div class="progress-track"><div class="progress-fill" style="width:${r.pct}%;background:${Charts.headTone(r.color)};"></div></div>
                </div>
              `).join('') : '<div class="empty-inline">No expenses booked this month or last month.</div>'}
            </div>
          </div>
        </section>
      </div>

      <!-- Recent Activity -->
      <div class="grid-2">
        <section class="card">
          <div class="card-header">
            <h2 class="card-title">Recent Collections</h2>
            <button type="button" class="btn btn-sm" data-go="collections">View All</button>
          </div>
          ${recentCols.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Date</th><th>Flat</th><th>Type</th><th class="text-right">Amount</th></tr></thead>
                <tbody>
                  ${recentCols.map((c) => `
                    <tr>
                      <td class="xs muted">${formatDate(c.receiptDate)}</td>
                      <td><span class="cell-main">${c.flatNo}</span><div class="cell-sub">${esc(flatMap[c.flatNo]?.ownerName || '')}</div></td>
                      <td><span class="badge ${c.type === 'capex' ? 'badge-capex' : 'badge-teal'}">${c.type === 'capex' ? 'CapEx' : formatMonth(c.month)}</span></td>
                      <td class="text-right fw-700 money">${formatINR(c.amount)}</td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          ` : '<div class="empty-inline">No collections recorded yet.</div>'}
        </section>

        <section class="card">
          <div class="card-header">
            <h2 class="card-title">Recent Expenses &amp; Bills</h2>
            <button type="button" class="btn btn-sm" data-go="expenses">View All</button>
          </div>
          ${recentExps.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Date</th><th>Details</th><th>Bill</th><th class="text-right">Amount</th></tr></thead>
                <tbody>
                  ${recentExps.map((e) => `
                    <tr>
                      <td class="xs muted">${formatDate(e.date)}</td>
                      <td><span class="cell-main">${esc(e.description)}</span><div class="cell-sub">${esc(headMap[e.headId]?.name || '')}${e.paidByType === 'Owner' ? ' • Paid by ' + e.paidByFlat : ''}</div></td>
                      <td>${renderBillBadge(e.billImages, e.description)}</td>
                      <td class="text-right fw-700 money">${formatINR(e.amount)}</td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          ` : '<div class="empty-inline">No expenses recorded yet.</div>'}
        </section>
      </div>
    `;

    el.querySelectorAll('[data-go]').forEach((node) => node.onclick = () => navigate(node.dataset.go));
    countUpBalance(el.querySelector('.hero-amount'), s.trusteeBalance);
    el.querySelectorAll('[data-flat-go]').forEach((node) => node.onclick = () => openFlatDues(node.dataset.flatGo));
    const qaCol = document.getElementById('qaAddCol'); if (qaCol) qaCol.onclick = () => openCollectionModal();
    const qaExp = document.getElementById('qaAddExp'); if (qaExp) qaExp.onclick = () => openExpenseModal();
    const qaExcel = document.getElementById('qaExcel'); if (qaExcel) qaExcel.onclick = () => doExcelExport();
    const qaPub = document.getElementById('qaPublish'); if (qaPub) qaPub.onclick = publishOnline;
    const hPin = document.getElementById('homeChangePinBtn'); if (hPin) hPin.onclick = openChangePinModal;
    const hRot = document.getElementById('homeRotateBtn'); if (hRot) hRot.onclick = openRotateAdminModal;
    const hFresh = document.getElementById('homeStartFreshBtn'); if (hFresh) hFresh.onclick = startFreshConfirm;
  }

  /* ==================== 2. COLLECTIONS ==================== */

  function renderCollections(el) {
    const res = Calc.computePeriodCollections(state.db, state.colFrom, state.colTo, state.colFlat, state.colType);
    const modeEntries = Object.entries(res.modeTotals);

    el.innerHTML = `
      <div class="toolbar">
        <div>
          ${renderPresetButtons(state.colPreset, 'col')}
        </div>
        <div class="filter-group">
          ${state.isAdmin ? `<button class="btn btn-primary btn-sm" id="addColBtn">${ICONS.plus}<span>Record Collection</span></button>` : ''}
          <button class="btn btn-sm" id="colExcelBtn">${ICONS.download}<span>Export Period Excel</span></button>
        </div>
      </div>

      <div class="card">
        <div class="filter-group filter-fields">
          <div class="field"><label>From Date (Receipt)</label><input type="date" class="input input-inline" id="colFromInput" value="${state.colFrom}" /></div>
          <div class="field"><label>To Date (Receipt)</label><input type="date" class="input input-inline" id="colToInput" value="${state.colTo}" /></div>
          <div class="field"><label>Flat</label>
            <select class="select input-inline" id="colFlatSel">
              <option value="ALL">All Flats (F1–T2)</option>
              ${FLAT_NOS.map((f) => `<option value="${f}" ${state.colFlat === f ? 'selected' : ''}>${f}</option>`).join('')}
            </select>
          </div>
          <div class="field"><label>Type</label>
            <select class="select input-inline" id="colTypeSel">
              <option value="ALL" ${state.colType === 'ALL' ? 'selected' : ''}>All Types</option>
              <option value="maintenance" ${state.colType === 'maintenance' ? 'selected' : ''}>Monthly Maintenance</option>
              <option value="capex" ${state.colType === 'capex' ? 'selected' : ''}>CapEx Share (Owners)</option>
            </select>
          </div>
        </div>
      </div>

      <section class="kpi-grid">
        <div class="kpi-card accent-success"><div class="kpi-label">Total Collected</div><div class="kpi-value text-success">${formatINR(res.total)}</div><div class="kpi-note">${res.count} receipts</div></div>
        <div class="kpi-card"><div class="kpi-label">Monthly Maintenance</div><div class="kpi-value">${formatINR(res.maintTotal)}</div><div class="kpi-note">Rate: ${formatINR(Calc.getCurrentRate(state.db))}/mo</div></div>
        <div class="kpi-card accent-capex"><div class="kpi-label">CapEx Shares</div><div class="kpi-value text-capex">${formatINR(res.capexTotal)}</div><div class="kpi-note">Owners only</div></div>
        <div class="kpi-card"><div class="kpi-label">Payment Mode Split</div><div class="xs mt-1">${modeEntries.length ? modeEntries.map(([m, v]) => `<div style="display:flex;justify-content:space-between;"><span>${esc(m)}</span><strong class="money">${formatINR(v, 0)}</strong></div>`).join('') : '<span class="muted">No receipts</span>'}</div></div>
      </section>

      <section class="card">
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Date of Receipt</th>
                <th>Flat</th>
                <th>Owner</th>
                <th>Tenant</th>
                <th>Type / Period</th>
                <th>Paid By</th>
                <th>Mode &amp; Ref</th>
                <th class="text-right">Amount</th>
                ${state.isAdmin ? '<th class="text-right">Actions</th>' : ''}
              </tr>
            </thead>
            <tbody>
              ${res.items.length ? res.items.map((c) => {
                const cap = c.type === 'capex' ? (state.db.expenses || []).find((e) => e.id === c.capexId) : null;
                return `
                  <tr>
                    <td class="fw-600">${formatDate(c.receiptDate)}</td>
                    <td><span class="badge badge-neutral">${c.flatNo}</span></td>
                    <td class="cell-main">${esc(c.ownerName)}</td>
                    <td class="small muted">${c.tenantName ? esc(c.tenantName) : '—'}</td>
                    <td>
                      <span class="badge ${c.type === 'capex' ? 'badge-capex' : 'badge-teal'}">${c.type === 'capex' ? 'CapEx Share' : formatMonth(c.month)}</span>
                      ${cap ? `<div class="cell-sub">${esc(cap.description)}</div>` : ''}
                    </td>
                    <td class="small">${esc(c.paidBy || 'Owner')}${c.paidToFlat ? `<div class="cell-sub" style="color:var(--capex);font-weight:600;">→ To Owner ${esc(c.paidToFlat)}</div>` : ''}</td>
                    <td><div class="small fw-600">${esc(c.mode || '—')}</div>${c.reference ? `<div class="cell-sub">${esc(c.reference)}</div>` : ''}</td>
                    <td class="text-right fw-800 money">${formatINR(c.amount)}</td>
                    ${state.isAdmin ? `
                      <td class="text-right">
                        <div class="row-actions">
                          <button type="button" class="btn btn-sm btn-icon" data-edit-col="${c.id}" title="Edit">${ICONS.edit}</button>
                          <button type="button" class="btn btn-sm btn-icon btn-danger-outline" data-del-col="${c.id}" title="Delete">${ICONS.trash}</button>
                        </div>
                      </td>` : ''}
                  </tr>
                `;
              }).join('') : `<tr><td colspan="${state.isAdmin ? 9 : 8}" class="empty-inline">No collections match this period/filter.</td></tr>`}
            </tbody>
            ${res.items.length ? `<tfoot><tr><td colspan="7">Total (${res.count} receipts)</td><td class="text-right money">${formatINR(res.total)}</td>${state.isAdmin ? '<td></td>' : ''}</tr></tfoot>` : ''}
          </table>
        </div>
      </section>
    `;

    el.querySelectorAll('[data-col-preset]').forEach((b) => {
      b.onclick = () => {
        const r = Calc.getPresetRange(b.dataset.colPreset);
        state.colPreset = b.dataset.colPreset;
        state.colFrom = r.from;
        state.colTo = r.to;
        render();
      };
    });
    document.getElementById('colFromInput').onchange = (e) => { state.colFrom = e.target.value; state.colPreset = 'custom'; render(); };
    document.getElementById('colToInput').onchange = (e) => { state.colTo = e.target.value; state.colPreset = 'custom'; render(); };
    document.getElementById('colFlatSel').onchange = (e) => { state.colFlat = e.target.value; render(); };
    document.getElementById('colTypeSel').onchange = (e) => { state.colType = e.target.value; render(); };
    document.getElementById('colExcelBtn').onclick = () => doExcelExport(state.colFrom, state.colTo);
    const addBtn = document.getElementById('addColBtn'); if (addBtn) addBtn.onclick = () => openCollectionModal();

    el.querySelectorAll('[data-edit-col]').forEach((b) => {
      b.onclick = () => {
        const item = state.db.collections.find((x) => x.id === b.dataset.editCol);
        if (item) openCollectionModal(item);
      };
    });
    el.querySelectorAll('[data-del-col]').forEach((b) => {
      b.onclick = async () => {
        if (!requireAdmin()) return;
        const ok = await confirmModal('Delete Collection Receipt?', 'This will remove the receipt and adjust the Trustee Balance and pending dues.', 'Delete', true);
        if (!ok) return;
        state.db.collections = state.db.collections.filter((x) => x.id !== b.dataset.delCol);
        await saveState(true);
        render();
        toast('Collection receipt deleted.', 'success');
      };
    });
  }

  function openCollectionModal(existing, prefill) {
    if (!requireAdmin()) return;
    const isEdit = !!existing;
    const pf = prefill || {};
    const c = existing || {
      type: pf.type || 'maintenance',
      flatNo: pf.flatNo || 'F1',
      month: pf.month || currentMonthISO(),
      capexId: pf.capexId || '',
      amount: pf.amount != null ? pf.amount : Calc.getRateForMonth(state.db, pf.month || currentMonthISO()),
      receiptDate: todayISO(),
      paidBy: '',
      mode: 'UPI / GPay',
      reference: '',
      remarks: ''
    };
    const capexExps = (state.db.expenses || []).filter((e) => e.isCapital);
    const flatMap = Calc.getFlatMap(state.db);
    const defaultPaidBy = c.paidBy || (c.type === 'capex' ? 'Owner' : (flatMap[c.flatNo]?.occupiedBy || 'Owner'));

    openModal({
      title: isEdit ? 'Edit Collection Receipt' : 'Record Collection Receipt',
      bodyHTML: `
        <form id="colForm" class="form-grid">
          <div class="form-row-2">
            <div class="field">
              <label>Collection Type</label>
              <select id="cfType" class="select">
                <option value="maintenance" ${c.type !== 'capex' ? 'selected' : ''}>Monthly Maintenance</option>
                <option value="capex" ${c.type === 'capex' ? 'selected' : ''} ${!capexExps.length ? 'disabled' : ''}>CapEx Share (Owners Only)</option>
              </select>
            </div>
            <div class="field">
              <label>Flat No</label>
              <select id="cfFlat" class="select">
                ${(state.db.flats || []).map((f) => `<option value="${f.flatNo}" ${c.flatNo === f.flatNo ? 'selected' : ''}>${f.flatNo} — ${esc(f.ownerName)}${f.tenantName ? ' (T: ' + esc(f.tenantName) + ')' : ''}</option>`).join('')}
              </select>
            </div>
          </div>

          <div class="form-row-2">
            <div class="field" id="cfMonthWrap">
              <label>For Month</label>
              <input type="month" id="cfMonth" class="input" value="${esc(c.month || currentMonthISO())}" />
            </div>
            <div class="field hidden" id="cfCapexWrap">
              <label>CapEx Item</label>
              <select id="cfCapexId" class="select">
                ${capexExps.map((e) => `<option value="${e.id}" ${c.capexId === e.id ? 'selected' : ''}>${esc(e.description)} (${formatINR(e.amount, 0)})</option>`).join('')}
              </select>
            </div>
            <div class="field">
              <label>Date of Receipt *</label>
              <input type="date" id="cfReceiptDate" class="input" value="${esc(c.receiptDate || todayISO())}" required />
            </div>
          </div>

          <div class="form-row-2">
            <div class="field">
              <label>Amount Received (₹) *</label>
              <input type="number" step="0.01" min="1" id="cfAmount" class="input" value="${c.amount}" required />
              <div class="field-hint" id="cfRateHint"></div>
            </div>
            <div class="field">
              <label>Paid By</label>
              <select id="cfPaidBy" class="select">
                <option value="Owner" ${defaultPaidBy === 'Owner' ? 'selected' : ''}>Owner</option>
                <option value="Tenant" ${defaultPaidBy === 'Tenant' ? 'selected' : ''}>Tenant</option>
              </select>
              <div class="field-hint" id="cfPaidByHint"></div>
            </div>
          </div>

          <div class="field hidden" id="cfPaidToWrap">
            <label>Paid To (Recipient — Trustee or Paying Owner)</label>
            <select id="cfPaidTo" class="select"></select>
            <div class="field-hint" id="cfPaidToHint"></div>
          </div>

          <div class="form-row-2">
            <div class="field">
              <label>Payment Mode</label>
              <select id="cfMode" class="select">
                ${PAYMENT_MODES.map((m) => `<option value="${m}" ${c.mode === m ? 'selected' : ''}>${m}</option>`).join('')}
              </select>
            </div>
            <div class="field">
              <label>Reference / UTR / Receipt No</label>
              <input type="text" id="cfRef" class="input" value="${esc(c.reference || '')}" placeholder="e.g., UPI Ref / Cash Receipt #" />
            </div>
          </div>

          <div class="field">
            <label>Remarks</label>
            <input type="text" id="cfRemarks" class="input" value="${esc(c.remarks || '')}" placeholder="Optional notes" />
          </div>
        </form>
      `,
      footerHTML: `
        <button type="button" class="btn" id="cfCancel">Cancel</button>
        <button type="submit" form="colForm" class="btn btn-primary">${isEdit ? 'Save Changes' : 'Save Receipt'}</button>
      `,
      onMount: () => {
        const typeEl = document.getElementById('cfType');
        const flatEl = document.getElementById('cfFlat');
        const monthEl = document.getElementById('cfMonth');
        const capWrap = document.getElementById('cfCapexWrap');
        const monWrap = document.getElementById('cfMonthWrap');
        const capSel = document.getElementById('cfCapexId');
        const amtEl = document.getElementById('cfAmount');
        const paidEl = document.getElementById('cfPaidBy');
        const hintEl = document.getElementById('cfRateHint');
        const paidHint = document.getElementById('cfPaidByHint');
        const paidToWrap = document.getElementById('cfPaidToWrap');
        const paidToSel = document.getElementById('cfPaidTo');
        const paidToHint = document.getElementById('cfPaidToHint');

        function populatePaidTo(selectedVal) {
          const exp = capexExps.find((e) => e.id === capSel.value);
          const ownerPayments = exp ? Calc.getOwnerPayments(exp) : [];
          const opts = [`<option value="">Trustee / Apartment Fund</option>`];
          ownerPayments.forEach((p) => {
            const oName = flatMap[p.flatNo]?.ownerName || p.flatNo;
            opts.push(`<option value="${p.flatNo}">Owner ${p.flatNo} — ${esc(oName)} (Paid ${formatINR(p.amount, 0)})</option>`);
          });
          paidToSel.innerHTML = opts.join('');
          paidToSel.value = selectedVal || '';
          updatePaidToHint();
        }

        function updatePaidToHint() {
          if (paidToSel.value) {
            paidToHint.textContent = `Paid directly to Owner ${paidToSel.value} — reduces their pending reimbursement and does not add to Trustee Balance.`;
          } else {
            paidToHint.textContent = 'Received by Trustee / Apartment Fund (increases Trustee Balance).';
          }
        }

        function syncUI(updateAmt) {
          const isCap = typeEl.value === 'capex';
          capWrap.classList.toggle('hidden', !isCap);
          monWrap.classList.toggle('hidden', isCap);
          paidToWrap.classList.toggle('hidden', !isCap);
          if (isCap) {
            paidEl.value = 'Owner';
            paidEl.disabled = true;
            paidHint.textContent = 'CapEx is strictly borne by Owners only.';
            const exp = capexExps.find((e) => e.id === capSel.value);
            if (exp) {
              const det = Calc.computeCapexDetail(state.db, exp);
              const sh = det.shares.find((s) => s.flatNo === flatEl.value);
              hintEl.textContent = sh ? `Owner share: ${formatINR(sh.due)} • Pending: ${formatINR(sh.pending)}` : 'Flat not selected in this CapEx.';
              if (updateAmt && sh && !isEdit) amtEl.value = sh.pending > 0 ? sh.pending : sh.due;
            }
            populatePaidTo(updateAmt ? '' : (c.paidToFlat || ''));
          } else {
            paidEl.disabled = false;
            paidHint.textContent = '';
            paidToSel.value = '';
            const r = Calc.getRateForMonth(state.db, monthEl.value);
            hintEl.textContent = `Fixed rate for ${formatMonth(monthEl.value)}: ${formatINR(r)}`;
            if (updateAmt && !isEdit) amtEl.value = r;
          }
        }

        paidToSel.onchange = updatePaidToHint;

        typeEl.onchange = () => syncUI(true);
        monthEl.onchange = () => syncUI(true);
        capSel.onchange = () => syncUI(true);
        flatEl.onchange = () => {
          if (typeEl.value !== 'capex' && !isEdit) {
            paidEl.value = flatMap[flatEl.value]?.occupiedBy || 'Owner';
          }
          syncUI(typeEl.value === 'capex');
        };
        syncUI(false);

        document.getElementById('cfCancel').onclick = closeModal;
        document.getElementById('colForm').onsubmit = async (e) => {
          e.preventDefault();
          const amt = Number(amtEl.value);
          if (!(amt > 0)) { toast('Enter a valid amount.', 'error'); return; }
          const rec = {
            id: isEdit ? existing.id : uid('col'),
            type: typeEl.value,
            flatNo: flatEl.value,
            month: typeEl.value === 'capex' ? (document.getElementById('cfReceiptDate').value.slice(0, 7)) : monthEl.value,
            capexId: typeEl.value === 'capex' ? capSel.value : null,
            paidToFlat: typeEl.value === 'capex' ? (paidToSel.value || null) : null,
            amount: Calc.round2(amt),
            receiptDate: document.getElementById('cfReceiptDate').value,
            paidBy: typeEl.value === 'capex' ? 'Owner' : paidEl.value,
            mode: document.getElementById('cfMode').value,
            reference: document.getElementById('cfRef').value.trim(),
            remarks: document.getElementById('cfRemarks').value.trim(),
            createdAt: isEdit ? existing.createdAt : new Date().toISOString()
          };
          if (isEdit) {
            const idx = state.db.collections.findIndex((x) => x.id === existing.id);
            if (idx >= 0) state.db.collections[idx] = rec;
          } else {
            state.db.collections.push(rec);
          }
          await saveState(true);
          closeModal();
          render();
          toast(isEdit ? 'Collection updated.' : `Receipt saved for ${rec.flatNo} (${formatINR(rec.amount)})`, 'success');
        };
      }
    });
  }

  /* ==================== 3. EXPENSES & BILLS ==================== */

  function renderExpenses(el) {
    const headMap = Calc.getHeadMap(state.db);
    const hw = Calc.computeHeadwiseExpenses(state.db, state.expFrom, state.expTo, state.expType === 'ALL' ? null : state.expType);
    const search = state.expSearch.trim().toLowerCase();
    const list = hw.expenses.filter((e) => {
      if (state.expHead !== 'ALL' && e.headId !== state.expHead) return false;
      if (search) {
        const hay = `${e.description} ${e.vendor} ${e.reference} ${headMap[e.headId]?.name || ''}`.toLowerCase();
        if (!hay.includes(search)) return false;
      }
      return true;
    });
    const listTotal = Calc.round2(list.reduce((s, e) => s + (Number(e.amount) || 0), 0));

    el.innerHTML = `
      <div class="toolbar">
        <div>${renderPresetButtons(state.expPreset, 'exp')}</div>
        <div class="filter-group">
          ${state.isAdmin ? `<button class="btn btn-sm" id="manageHeadsBtn">${ICONS.edit}<span>Edit Heads</span></button>` : ''}
          ${state.isAdmin ? `<button class="btn btn-primary btn-sm" id="addExpBtn">${ICONS.plus}<span>Book Expense</span></button>` : ''}
        </div>
      </div>

      <div class="card">
        <div class="filter-group filter-fields">
          <div class="field"><label>From Date</label><input type="date" class="input input-inline" id="expFromInput" value="${state.expFrom}" /></div>
          <div class="field"><label>To Date</label><input type="date" class="input input-inline" id="expToInput" value="${state.expTo}" /></div>
          <div class="field"><label>Head</label>
            <select class="select input-inline" id="expHeadSel">
              <option value="ALL">All Expense Heads</option>
              ${(state.db.expenseHeads || []).map((h) => `<option value="${h.id}" ${state.expHead === h.id ? 'selected' : ''}>${esc(h.name)}</option>`).join('')}
            </select>
          </div>
          <div class="field"><label>Type</label>
            <select class="select input-inline" id="expTypeSel">
              <option value="ALL" ${state.expType === 'ALL' ? 'selected' : ''}>All Types</option>
              <option value="Maintenance" ${state.expType === 'Maintenance' ? 'selected' : ''}>Maintenance</option>
              <option value="Capital" ${state.expType === 'Capital' ? 'selected' : ''}>Capital (Owners Only)</option>
            </select>
          </div>
          <div class="field field-grow"><label>Search</label><input type="search" class="input" id="expSearchInput" placeholder="Vendor, description, ref…" value="${esc(state.expSearch)}" /></div>
        </div>
      </div>

      <section class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">Filtered Total</div><div class="kpi-value">${formatINR(listTotal)}</div><div class="kpi-note">${list.length} bills shown</div></div>
        <div class="kpi-card"><div class="kpi-label">Maintenance Spent</div><div class="kpi-value">${formatINR(hw.maintenanceTotal)}</div><div class="kpi-note">Regular running expenses</div></div>
        <div class="kpi-card accent-capex"><div class="kpi-label">Capital Exp (CapEx)</div><div class="kpi-value text-capex">${formatINR(hw.capitalTotal)}</div><div class="kpi-note">Shared by Owners only</div></div>
        <div class="kpi-card accent-warn"><div class="kpi-label">Bills With Photos</div><div class="kpi-value">${list.filter((e) => e.billImages && e.billImages.length).length} / ${list.length}</div><div class="kpi-note">Click thumbnail to view</div></div>
      </section>

      <section class="card">
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Date</th>
                <th>Head</th>
                <th>Description / Vendor</th>
                <th>Type</th>
                <th>Paid By</th>
                <th>Bill Photo</th>
                <th class="text-right">Amount</th>
                ${state.isAdmin ? '<th class="text-right">Actions</th>' : ''}
              </tr>
            </thead>
            <tbody>
              ${list.length ? list.map((e) => {
                const h = headMap[e.headId] || { name: 'Uncategorized', color: '#64748b' };
                return `
                  <tr>
                    <td class="fw-600" style="white-space:nowrap;">${formatDate(e.date)}</td>
                    <td><span style="display:inline-flex;align-items:center;gap:6px;font-weight:600;"><span class="color-dot" style="background:${Charts.headTone(h.color)};"></span>${esc(h.name)}</span></td>
                    <td>
                      <div class="cell-main">${esc(e.description)}</div>
                      <div class="cell-sub">${[e.vendor ? esc(e.vendor) : '', e.reference ? 'Ref: ' + esc(e.reference) : ''].filter(Boolean).join(' • ')}</div>
                    </td>
                    <td><span class="badge ${e.isCapital ? 'badge-capex' : 'badge-neutral'}">${e.isCapital ? 'Capital (Owners)' : 'Maintenance'}</span></td>
                    <td class="small">
                      ${e.paidByType === 'Owner'
                        ? `<span class="badge badge-warn">Owner ${esc(e.paidByFlat)}</span><div class="cell-sub">Reimbursable</div>`
                        : `<div class="fw-600">Trustee Fund</div><div class="cell-sub">${esc(e.mode || '')}</div>`}
                    </td>
                    <td>${renderBillBadge(e.billImages, `${e.description} (${formatDate(e.date)})`)}</td>
                    <td class="text-right fw-800 money">${formatINR(e.amount)}</td>
                    ${state.isAdmin ? `
                      <td class="text-right">
                        <div class="row-actions">
                          <button type="button" class="btn btn-sm btn-icon" data-edit-exp="${e.id}" title="Edit">${ICONS.edit}</button>
                          <button type="button" class="btn btn-sm btn-icon btn-danger-outline" data-del-exp="${e.id}" title="Delete">${ICONS.trash}</button>
                        </div>
                      </td>` : ''}
                  </tr>
                `;
              }).join('') : `<tr><td colspan="${state.isAdmin ? 8 : 7}" class="empty-inline">No expenses match this filter.</td></tr>`}
            </tbody>
            ${list.length ? `<tfoot><tr><td colspan="6">Total (${list.length} entries)</td><td class="text-right money">${formatINR(listTotal)}</td>${state.isAdmin ? '<td></td>' : ''}</tr></tfoot>` : ''}
          </table>
        </div>
      </section>
    `;

    el.querySelectorAll('[data-exp-preset]').forEach((b) => {
      b.onclick = () => {
        const r = Calc.getPresetRange(b.dataset.expPreset);
        state.expPreset = b.dataset.expPreset;
        state.expFrom = r.from;
        state.expTo = r.to;
        render();
      };
    });
    document.getElementById('expFromInput').onchange = (e) => { state.expFrom = e.target.value; state.expPreset = 'custom'; render(); };
    document.getElementById('expToInput').onchange = (e) => { state.expTo = e.target.value; state.expPreset = 'custom'; render(); };
    document.getElementById('expHeadSel').onchange = (e) => { state.expHead = e.target.value; render(); };
    document.getElementById('expTypeSel').onchange = (e) => { state.expType = e.target.value; render(); };
    document.getElementById('expSearchInput').oninput = (e) => { state.expSearch = e.target.value; };
    document.getElementById('expSearchInput').onchange = (e) => { state.expSearch = e.target.value; render(); };
    document.getElementById('expSearchInput').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); state.expSearch = e.target.value; render(); } };

    const addBtn = document.getElementById('addExpBtn'); if (addBtn) addBtn.onclick = () => openExpenseModal();
    const mhBtn = document.getElementById('manageHeadsBtn'); if (mhBtn) mhBtn.onclick = openHeadsModal;

    el.querySelectorAll('[data-edit-exp]').forEach((b) => {
      b.onclick = () => {
        const exp = state.db.expenses.find((x) => x.id === b.dataset.editExp);
        if (exp) openExpenseModal(exp);
      };
    });
    el.querySelectorAll('[data-del-exp]').forEach((b) => {
      b.onclick = async () => {
        if (!requireAdmin()) return;
        const id = b.dataset.delExp;
        const linkedReimb = (state.db.reimbursements || []).filter((r) => r.expenseId === id).length;
        const linkedCapCol = (state.db.collections || []).filter((c) => c.capexId === id).length;
        const extra = (linkedReimb || linkedCapCol) ? ` Also deletes ${linkedCapCol} linked CapEx collection(s) and ${linkedReimb} reimbursement payout(s).` : '';
        const ok = await confirmModal('Delete Expense Entry?', 'This will remove the expense and recalculate balances.' + extra, 'Delete', true);
        if (!ok) return;
        state.db.expenses = state.db.expenses.filter((x) => x.id !== id);
        state.db.reimbursements = (state.db.reimbursements || []).filter((r) => r.expenseId !== id);
        state.db.collections = (state.db.collections || []).filter((c) => c.capexId !== id);
        await saveState(true);
        render();
        toast('Expense deleted.', 'success');
      };
    });
  }

  function openExpenseModal(existing, forceCapex) {
    if (!requireAdmin()) return;
    const isEdit = !!existing;
    const heads = (state.db.expenseHeads || []).filter((h) => h.active !== false || (existing && h.id === existing.headId));
    const defaultHead = existing?.headId || (forceCapex ? (heads.find((h) => h.type === 'Capital')?.id || heads[0]?.id) : (heads[0]?.id || ''));
    const e = existing || {
      date: todayISO(),
      headId: defaultHead,
      description: '',
      vendor: '',
      amount: '',
      isCapital: !!forceCapex,
      ownerFlats: FLAT_NOS.slice(),
      paidByType: 'Trustee',
      paidByFlat: 'F1',
      offsetPayerShare: true,
      mode: 'UPI / GPay',
      reference: '',
      billImages: [],
      remarks: ''
    };
    let workingImages = (e.billImages || []).slice();

    openModal({
      title: isEdit ? 'Edit Expense / Bill' : (forceCapex ? 'Book Capital Expenditure (Owners Only)' : 'Book Expense / Bill'),
      large: true,
      bodyHTML: `
        <form id="expForm" class="form-grid">
          <div class="form-row-2">
            <div class="field">
              <label>Expense Date *</label>
              <input type="date" id="efDate" class="input" value="${esc(e.date)}" required />
            </div>
            <div class="field">
              <label>Expense Head *</label>
              <select id="efHead" class="select" required>
                ${heads.map((h) => `<option value="${h.id}" data-htype="${h.type}" ${e.headId === h.id ? 'selected' : ''}>${esc(h.name)} (${h.type})</option>`).join('')}
              </select>
            </div>
          </div>

          <div class="form-row-2">
            <div class="field">
              <label>Description *</label>
              <input type="text" id="efDesc" class="input" value="${esc(e.description)}" placeholder="e.g., Common EB bill / Borewell Motor" required />
            </div>
            <div class="field">
              <label>Amount (₹) *</label>
              <input type="number" step="0.01" min="1" id="efAmount" class="input" value="${e.amount}" required />
            </div>
          </div>

          <div class="form-row-2">
            <div class="field">
              <label>Vendor / Paid To</label>
              <input type="text" id="efVendor" class="input" value="${esc(e.vendor || '')}" placeholder="e.g., TANGEDCO, Apex Elevators" />
            </div>
            <div class="field">
              <label>Bill / Invoice / UTR Ref</label>
              <input type="text" id="efRef" class="input" value="${esc(e.reference || '')}" placeholder="Optional bill number" />
            </div>
          </div>

          <!-- Capital Expenditure Toggle -->
          <div style="padding:12px;border-radius:12px;background:var(--capex-soft);border:1px solid var(--capex-border);">
            <label class="checkbox-row" style="color:var(--capex-hover);">
              <input type="checkbox" id="efIsCapital" ${e.isCapital ? 'checked' : ''} />
              <span>Capital Expenditure — Share equally by OWNERS only (NOT Tenants)</span>
            </label>
            <div id="efCapexOptions" class="mt-2 ${e.isCapital ? '' : 'hidden'}">
              <div class="xs fw-700 mb-1" style="color:var(--capex-hover);">Participating Owner Flats:</div>
              <div class="flat-check-grid" id="efOwnerGrid">
                ${FLAT_NOS.map((f) => {
                  const chk = (e.ownerFlats || FLAT_NOS).includes(f);
                  return `<label class="flat-check ${chk ? 'checked' : ''}"><input type="checkbox" value="${f}" ${chk ? 'checked' : ''} />${f}</label>`;
                }).join('')}
              </div>
              <div class="xs mt-1 fw-700" id="efSharePreview" style="color:var(--capex);"></div>
            </div>
          </div>

          <!-- Paid By / Reimbursement Option -->
          <div class="form-row-2">
            <div class="field">
              <label>Paid From</label>
              <select id="efPaidByType" class="select">
                <option value="Trustee" ${e.paidByType !== 'Owner' ? 'selected' : ''}>Trustee / Apartment Fund</option>
                <option value="Owner" ${e.paidByType === 'Owner' ? 'selected' : ''}>Owner Out-of-Pocket (Reimbursable)</option>
              </select>
            </div>
            <div class="field" id="efModeWrap">
              <label>Payment Mode</label>
              <select id="efMode" class="select">
                ${PAYMENT_MODES.map((m) => `<option value="${m}" ${e.mode === m ? 'selected' : ''}>${m}</option>`).join('')}
              </select>
            </div>
          </div>

          <div id="efOwnerPayBox" class="${e.paidByType === 'Owner' ? '' : 'hidden'}" style="padding:12px;border-radius:12px;background:var(--warn-soft);border:1px solid var(--warn-border);">
            <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;margin-bottom:8px;">
              <label style="margin:0;font-weight:700;font-size:13px;">Paying Owner(s) &amp; Amount Paid</label>
              <button type="button" class="btn btn-sm" id="efAddOwnerPayBtn" style="padding:3px 9px;font-size:12px;">+ Add Another Owner</button>
            </div>
            <div id="efOwnerPayRows" style="display:flex;flex-direction:column;gap:8px;"></div>
            <label class="checkbox-row mt-2">
              <input type="checkbox" id="efOffsetShare" ${e.offsetPayerShare !== false ? 'checked' : ''} />
              <span>Auto-offset each paying owner's own CapEx share</span>
            </label>
            <div class="xs mt-1" id="efReimbPreview" style="color:var(--warn);font-weight:600;"></div>
          </div>

          <!-- Bill Photo Upload -->
          <div class="field">
            <label>Upload Bill / Receipt Photo(s) — Visible to ALL Residents</label>
            <label class="upload-dropzone" for="efBillInput" style="display:block;">
              <div style="display:inline-flex;align-items:center;gap:8px;color:var(--primary);font-weight:700;">
                ${ICONS.camera}<span>Tap to Take Photo or Upload Bill Image(s)</span>
              </div>
              <div class="xs muted mt-1">Auto-compressed for fast offline storage &amp; online sync (JPG/PNG/WebP)</div>
              <input type="file" id="efBillInput" accept="image/*" multiple class="hidden" />
            </label>
            <div class="bill-preview-grid" id="efBillPreviews"></div>
          </div>

          <div class="field">
            <label>Remarks</label>
            <input type="text" id="efRemarks" class="input" value="${esc(e.remarks || '')}" placeholder="Optional notes" />
          </div>
        </form>
      `,
      footerHTML: `
        <button type="button" class="btn" id="efCancel">Cancel</button>
        <button type="submit" form="expForm" class="btn btn-primary">${isEdit ? 'Save Changes' : 'Save Expense'}</button>
      `,
      onMount: () => {
        const headEl = document.getElementById('efHead');
        const capChk = document.getElementById('efIsCapital');
        const capBox = document.getElementById('efCapexOptions');
        const amtEl = document.getElementById('efAmount');
        const paidTypeEl = document.getElementById('efPaidByType');
        const ownerBox = document.getElementById('efOwnerPayBox');
        const offsetChk = document.getElementById('efOffsetShare');
        const sharePrev = document.getElementById('efSharePreview');
        const reimbPrev = document.getElementById('efReimbPreview');
        const prevGrid = document.getElementById('efBillPreviews');

        const ownerPayRowsEl = document.getElementById('efOwnerPayRows');
        const addOwnerPayBtn = document.getElementById('efAddOwnerPayBtn');
        const flatOptionsHTML = (selectedFlat) => (state.db.flats || [])
          .map((f) => `<option value="${f.flatNo}" ${selectedFlat === f.flatNo ? 'selected' : ''}>${f.flatNo} — ${esc(f.ownerName)}</option>`)
          .join('');

        let ownerPayList = Calc.getOwnerPayments(e);
        if (!ownerPayList.length) {
          ownerPayList = [{ flatNo: e.paidByFlat || 'F1', amount: Number(e.amount) || 0 }];
        } else {
          ownerPayList = ownerPayList.map((p) => ({ flatNo: p.flatNo, amount: p.amount }));
        }

        function renderOwnerPayRows() {
          ownerPayRowsEl.innerHTML = ownerPayList.map((p, idx) => `
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;" data-op-row="${idx}">
              <select class="select" style="flex:1;min-width:150px;" data-op-flat="${idx}">
                ${flatOptionsHTML(p.flatNo)}
              </select>
              <input type="number" step="0.01" min="0" class="input" style="width:140px;" data-op-amt="${idx}" value="${p.amount || ''}" placeholder="Amount paid (₹)" />
              ${ownerPayList.length > 1 ? `<button type="button" class="btn btn-sm btn-icon btn-danger-outline" data-op-rm="${idx}" title="Remove owner">&times;</button>` : ''}
            </div>
          `).join('');
          ownerPayRowsEl.querySelectorAll('[data-op-flat]').forEach((sel) => {
            sel.onchange = () => {
              ownerPayList[Number(sel.dataset.opFlat)].flatNo = sel.value;
              updatePreviews();
            };
          });
          ownerPayRowsEl.querySelectorAll('[data-op-amt]').forEach((inp) => {
            inp.oninput = () => {
              ownerPayList[Number(inp.dataset.opAmt)].amount = Number(inp.value) || 0;
              updatePreviews();
            };
          });
          ownerPayRowsEl.querySelectorAll('[data-op-rm]').forEach((btn) => {
            btn.onclick = () => {
              ownerPayList.splice(Number(btn.dataset.opRm), 1);
              renderOwnerPayRows();
              updatePreviews();
            };
          });
        }

        addOwnerPayBtn.onclick = () => {
          const used = new Set(ownerPayList.map((p) => p.flatNo));
          const nextFlat = (state.db.flats || []).find((f) => !used.has(f.flatNo))?.flatNo || 'F1';
          const currentSum = ownerPayList.reduce((s, p) => s + (Number(p.amount) || 0), 0);
          const rem = Math.max(0, Calc.round2((Number(amtEl.value) || 0) - currentSum));
          ownerPayList.push({ flatNo: nextFlat, amount: rem });
          renderOwnerPayRows();
          updatePreviews();
        };

        function selectedOwners() {
          return Array.from(document.querySelectorAll('#efOwnerGrid input:checked')).map((i) => i.value);
        }

        function updatePreviews() {
          const isCap = capChk.checked;
          capBox.classList.toggle('hidden', !isCap);
          const owners = selectedOwners();
          const amt = Number(amtEl.value) || 0;
          const perOwner = (isCap && owners.length) ? amt / owners.length : 0;
          sharePrev.textContent = owners.length ? `${owners.length} owners sharing → ${formatINR(perOwner)} per owner` : 'Select at least 1 owner flat';

          const isOwnerPaid = paidTypeEl.value === 'Owner';
          ownerBox.classList.toggle('hidden', !isOwnerPaid);
          if (isOwnerPaid) {
            if (ownerPayList.length === 1 && (!isEdit || ownerPayList[0].amount === 0)) {
              ownerPayList[0].amount = amt;
              const inp0 = ownerPayRowsEl.querySelector('[data-op-amt="0"]');
              if (inp0 && document.activeElement !== inp0) inp0.value = amt || '';
            }
            const totalOwnerPaid = Calc.round2(ownerPayList.reduce((s, p) => s + (Number(p.amount) || 0), 0));
            const lines = ownerPayList
              .filter((p) => Number(p.amount) > 0)
              .map((p) => {
                const offsetAmt = (isCap && offsetChk.checked && owners.includes(p.flatNo)) ? Math.min(perOwner, Number(p.amount)) : 0;
                const netReimb = Math.max(0, Number(p.amount) - offsetAmt);
                return offsetAmt > 0
                  ? `${p.flatNo}: Paid ${formatINR(p.amount)} − Share ${formatINR(offsetAmt)} = Reimb. ${formatINR(netReimb)}`
                  : `${p.flatNo}: Reimb. ${formatINR(p.amount)}`;
              });
            const diff = Calc.round2(amt - totalOwnerPaid);
            const matchNote = Math.abs(diff) > 0.01
              ? ` • ⚠️ Owner total (${formatINR(totalOwnerPaid)}) ≠ Expense (${formatINR(amt)})`
              : '';
            reimbPrev.innerHTML = lines.join('<br/>') + esc(matchNote);
          }
        }

        function renderBillPreviews() {
          prevGrid.innerHTML = workingImages.map((img, i) => `
            <div class="bill-preview-item" title="${esc(img.name)} (${formatKB(img.size)})">
              <img src="${img.dataUrl}" data-prev-idx="${i}" alt="Bill preview" />
              <button type="button" class="bill-preview-remove" data-rm-idx="${i}" aria-label="Remove">&times;</button>
            </div>
          `).join('');
          prevGrid.querySelectorAll('[data-rm-idx]').forEach((b) => {
            b.onclick = () => { workingImages.splice(Number(b.dataset.rmIdx), 1); renderBillPreviews(); };
          });
          prevGrid.querySelectorAll('[data-prev-idx]').forEach((im) => {
            im.onclick = () => openLightbox(workingImages, Number(im.dataset.prevIdx), 'Bill Preview');
          });
        }

        headEl.onchange = () => {
          const opt = headEl.options[headEl.selectedIndex];
          if (opt && opt.dataset.htype === 'Capital' && !capChk.checked) capChk.checked = true;
          updatePreviews();
        };
        capChk.onchange = updatePreviews;
        paidTypeEl.onchange = updatePreviews;
        offsetChk.onchange = updatePreviews;
        amtEl.oninput = updatePreviews;
        renderOwnerPayRows();
        document.querySelectorAll('#efOwnerGrid input').forEach((chk) => {
          chk.onchange = () => {
            chk.parentElement.classList.toggle('checked', chk.checked);
            updatePreviews();
          };
        });

        document.getElementById('efBillInput').onchange = async (ev) => {
          const files = Array.from(ev.target.files || []);
          for (const file of files) {
            try {
              const compressed = await Storage.compressImageFile(file, 1200, 0.72);
              workingImages.push(compressed);
            } catch (err) {
              toast(err.message, 'error');
            }
          }
          renderBillPreviews();
          ev.target.value = '';
        };

        renderBillPreviews();
        updatePreviews();

        document.getElementById('efCancel').onclick = closeModal;
        document.getElementById('expForm').onsubmit = async (ev) => {
          ev.preventDefault();
          const amt = Number(amtEl.value);
          if (!(amt > 0)) { toast('Enter a valid amount.', 'error'); return; }
          const owners = selectedOwners();
          if (capChk.checked && !owners.length) { toast('Select at least one owner flat for CapEx.', 'error'); return; }
          let finalOwnerPayments = [];
          if (paidTypeEl.value === 'Owner') {
            finalOwnerPayments = ownerPayList
              .map((p) => ({ flatNo: p.flatNo, amount: Calc.round2(p.amount) }))
              .filter((p) => p.flatNo && p.amount > 0);
            if (!finalOwnerPayments.length) {
              toast('Enter at least one paying owner and amount.', 'error');
              return;
            }
            const paidSum = Calc.round2(finalOwnerPayments.reduce((s, p) => s + p.amount, 0));
            if (Math.abs(paidSum - Calc.round2(amt)) > 0.01) {
              toast(`Owner payments total (${formatINR(paidSum)}) must match Expense amount (${formatINR(amt)}).`, 'error');
              return;
            }
          }
          const rec = {
            id: isEdit ? existing.id : uid('exp'),
            date: document.getElementById('efDate').value,
            headId: headEl.value,
            description: document.getElementById('efDesc').value.trim(),
            vendor: document.getElementById('efVendor').value.trim(),
            amount: Calc.round2(amt),
            isCapital: capChk.checked,
            ownerFlats: capChk.checked ? owners : [],
            paidByType: paidTypeEl.value,
            paidByFlat: finalOwnerPayments.length ? finalOwnerPayments[0].flatNo : null,
            ownerPayments: finalOwnerPayments,
            offsetPayerShare: offsetChk.checked,
            mode: document.getElementById('efMode').value,
            reference: document.getElementById('efRef').value.trim(),
            billImages: workingImages,
            remarks: document.getElementById('efRemarks').value.trim(),
            createdAt: isEdit ? existing.createdAt : new Date().toISOString()
          };
          if (isEdit) {
            const idx = state.db.expenses.findIndex((x) => x.id === existing.id);
            if (idx >= 0) state.db.expenses[idx] = rec;
          } else {
            state.db.expenses.push(rec);
          }
          await saveState(true);
          closeModal();
          render();
          toast(isEdit ? 'Expense updated.' : (rec.isCapital ? 'CapEx booked & split across owners!' : 'Expense saved!'), 'success');
        };
      }
    });
  }

  /* ==================== 4. CAPEX & REIMBURSEMENTS ==================== */

  function renderCapex(el) {
    const capexList = Calc.computeAllCapex(state.db);
    const headMap = Calc.getHeadMap(state.db);
    const totalCapex = Calc.round2(capexList.reduce((s, c) => s + (Number(c.expense.amount) || 0), 0));
    const totalOwnerPending = Calc.round2(capexList.reduce((s, c) => s + c.totalPendingFromOwners, 0));
    const totalOwnerPaidOut = Calc.round2(capexList.filter((c) => c.isOwnerPaid).reduce((s, c) => s + (Number(c.expense.amount) || 0), 0));
    const totalReimbPending = Calc.round2(capexList.reduce((s, c) => s + c.reimbursementPending, 0));

    el.innerHTML = `
      <div class="banner banner-capex">
        <div class="banner-body"><strong>Rule:</strong> Capital Expenditures are shared equally by <strong>Owners only (never Tenants)</strong>. If an owner pays out-of-pocket, the reimbursement payout status is tracked below for full transparency.</div>
        ${state.isAdmin ? `<div class="banner-actions"><button class="btn btn-capex btn-sm" id="addCapexBtn">${ICONS.plus}<span>Add Capital Exp</span></button></div>` : ''}
      </div>

      <section class="kpi-grid">
        <div class="kpi-card accent-capex"><div class="kpi-label">Total CapEx Booked</div><div class="kpi-value text-capex">${formatINR(totalCapex)}</div><div class="kpi-note">${capexList.length} capital item(s)</div></div>
        <div class="kpi-card accent-danger"><div class="kpi-label">Owner Shares Pending</div><div class="kpi-value text-danger">${formatINR(totalOwnerPending)}</div><div class="kpi-note">Collectible from owners</div></div>
        <div class="kpi-card"><div class="kpi-label">Paid by Owners</div><div class="kpi-value">${formatINR(totalOwnerPaidOut)}</div><div class="kpi-note">Out-of-pocket CapEx</div></div>
        <div class="kpi-card accent-warn"><div class="kpi-label">Pending Reimbursement</div><div class="kpi-value text-warn">${formatINR(totalReimbPending)}</div><div class="kpi-note">To be repaid to owners</div></div>
      </section>

      ${capexList.length ? capexList.map((cd) => {
        const exp = cd.expense;
        const h = headMap[exp.headId];
        return `
          <article class="capex-card">
            <div class="capex-head">
              <div>
                <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                  <span class="badge badge-capex">${esc(h?.name || 'CapEx')}</span>
                  <span class="xs muted fw-600">${formatDate(exp.date)}</span>
                  <span class="badge ${cd.reimbursementStatus === 'Reimbursed' || cd.reimbursementStatus === 'Trustee Paid' ? 'badge-success' : (cd.reimbursementStatus === 'Partial' ? 'badge-warn' : 'badge-danger')}">${esc(cd.reimbursementStatus)}</span>
                </div>
                <h3 style="margin:6px 0 3px;font-size:16px;">${esc(exp.description)}</h3>
                <div class="xs muted">
                  Paid by: <strong>${esc(cd.payerSummaryLabel)}</strong>
                  ${exp.vendor ? ` • Vendor: ${esc(exp.vendor)}` : ''}
                  ${exp.reference ? ` • Ref: ${esc(exp.reference)}` : ''}
                </div>
              </div>
              <div class="text-right">
                <div style="font-size:21px;font-weight:800;color:var(--capex);" class="money">${formatINR(exp.amount)}</div>
                <div class="xs muted fw-600">${formatINR(cd.sharePerOwner)} / owner (${cd.participants.length} owners)</div>
                <div style="display:flex;gap:6px;justify-content:flex-end;margin-top:6px;flex-wrap:wrap;">
                  ${renderBillBadge(exp.billImages, exp.description)}
                  ${state.isAdmin ? `<button class="btn btn-sm btn-icon" data-edit-capex="${exp.id}" title="Edit">${ICONS.edit}</button>` : ''}
                </div>
              </div>
            </div>

            <div class="capex-body">
              <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;">
                <span class="xs fw-700" style="text-transform:uppercase;letter-spacing:0.05em;color:var(--muted);">Owner Share Breakdown (Owners Only)</span>
                <span class="xs fw-600">Collected: <strong class="text-success">${formatINR(cd.totalCollectedFromOwners)}</strong> • Pending: <strong class="text-danger">${formatINR(cd.totalPendingFromOwners)}</strong></span>
              </div>
              <div class="share-grid">
                ${cd.shares.map((sh) => {
                  const cls = sh.status === 'Paid' ? 'paid' : sh.status === 'Offset' ? 'offset' : sh.status === 'Partial' ? 'partial' : 'pending';
                  return `
                    <div class="share-pill ${cls}">
                      <div style="min-width:0;">
                        <div class="fw-800">${sh.flatNo} <span class="xs muted fw-600">${sh.occupiedBy === 'Tenant' ? '(Tenant flat → Owner pays)' : ''}</span></div>
                        <div class="xs" style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(sh.ownerName)}</div>
                      </div>
                      <div class="text-right">
                        <div class="fw-700 money">${sh.status === 'Offset' ? 'Offset' : sh.status === 'Paid' ? 'Paid ✓' : formatINR(sh.pending, 0) + ' due'}</div>
                        ${state.isAdmin && sh.pending > 0.01 ? `<button type="button" class="btn btn-sm" style="padding:2px 7px;font-size:11px;margin-top:3px;" data-collect-capex="${exp.id}" data-collect-flat="${sh.flatNo}" data-collect-amt="${sh.pending}">Collect</button>` : ''}
                      </div>
                    </div>
                  `;
                }).join('')}
              </div>

              ${cd.isOwnerPaid ? (cd.ownerReimbursements || []).map((or) => `
                <div class="reimb-box ${or.reimbursementPending <= 0.01 ? 'settled' : ''}" style="margin-top:10px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
                    <div>
                      <div class="fw-700">Owner Reimbursement — ${or.flatNo} (${esc(or.ownerName)}) <span class="badge ${or.status === 'Reimbursed' || or.status === 'Offset Only' ? 'badge-success' : (or.status === 'Partial' ? 'badge-warn' : 'badge-danger')}" style="margin-left:6px;">${esc(or.status)}</span></div>
                      <div class="xs muted mt-1">
                        Gross Paid: <strong>${formatINR(or.grossPaid)}</strong>
                        ${or.offsetAmount > 0 ? ` − Own Share Offset: <strong>${formatINR(or.offsetAmount)}</strong>` : ''}
                        = Net Reimbursable: <strong>${formatINR(or.reimbursableAmount)}</strong>
                        • Reimbursed: <strong class="text-success">${formatINR(or.reimbursedTotal)}</strong>
                        ${or.directReceivedTotal > 0 ? ` • Direct from Owners: <strong class="text-success">${formatINR(or.directReceivedTotal)}</strong>` : ''}
                        • Balance Payable: <strong class="${or.reimbursementPending > 0.01 ? 'text-danger' : 'text-success'}">${formatINR(or.reimbursementPending)}</strong>
                      </div>
                    </div>
                    ${state.isAdmin && or.reimbursementPending > 0.01 ? `
                      <button type="button" class="btn btn-sm btn-primary" data-pay-reimb="${exp.id}" data-pay-flat="${or.flatNo}">${ICONS.plus}<span>Pay ${or.flatNo}</span></button>
                    ` : ''}
                  </div>

                  ${(or.payouts.length || (or.directCollections && or.directCollections.length)) ? `
                    <div class="table-wrap mt-2">
                      <table>
                        <thead><tr><th>Date</th><th>Source / Mode</th><th>Reference</th><th>Receipt</th><th class="text-right">Amount</th>${state.isAdmin ? '<th></th>' : ''}</tr></thead>
                        <tbody>
                          ${or.payouts.map((p) => `
                            <tr>
                              <td class="fw-600">${formatDate(p.date)}</td>
                              <td class="small">Trustee • ${esc(p.mode)}</td>
                              <td class="small">${esc(p.reference || '—')}${p.remarks ? `<div class="cell-sub">${esc(p.remarks)}</div>` : ''}</td>
                              <td>${renderBillBadge(p.billImages, `Reimbursement ${or.flatNo}`)}</td>
                              <td class="text-right fw-700 money">${formatINR(p.amount)}</td>
                              ${state.isAdmin ? `<td class="text-right"><button class="btn btn-sm btn-icon btn-danger-outline" data-del-reimb="${p.id}" title="Delete payout">${ICONS.trash}</button></td>` : ''}
                            </tr>
                          `).join('')}
                          ${(or.directCollections || []).map((dc) => `
                            <tr>
                              <td class="fw-600">${formatDate(dc.receiptDate)}</td>
                              <td class="small"><span class="badge badge-teal">Direct from ${esc(dc.flatNo)}</span> • ${esc(dc.mode)}</td>
                              <td class="small">${esc(dc.reference || '—')}${dc.remarks ? `<div class="cell-sub">${esc(dc.remarks)}</div>` : ''}</td>
                              <td class="xs muted">Direct transfer</td>
                              <td class="text-right fw-700 money">${formatINR(dc.amount)}</td>
                              ${state.isAdmin ? '<td></td>' : ''}
                            </tr>
                          `).join('')}
                        </tbody>
                      </table>
                    </div>
                  ` : (or.reimbursableAmount > 0 ? `<div class="xs muted mt-2">No reimbursement payouts recorded yet for ${or.flatNo}.</div>` : '')}
                </div>
              `).join('') : ''}
            </div>
          </article>
        `;
      }).join('') : `
        <div class="card empty-state">
          ${ICONS.capex}
          <h3>No Capital Expenditures Recorded</h3>
          <p class="small">Major owner-shared works (painting, motor, CCTV, lift upgrade) appear here with automatic per-owner splits and reimbursement tracking.</p>
          ${state.isAdmin ? `<button class="btn btn-capex mt-1" id="emptyCapexBtn">${ICONS.plus}<span>Add First Capital Expenditure</span></button>` : ''}
        </div>
      `}
    `;

    const addBtn = document.getElementById('addCapexBtn') || document.getElementById('emptyCapexBtn');
    if (addBtn) addBtn.onclick = () => openExpenseModal(null, true);
    el.querySelectorAll('[data-edit-capex]').forEach((b) => {
      b.onclick = () => {
        const exp = state.db.expenses.find((x) => x.id === b.dataset.editCapex);
        if (exp) openExpenseModal(exp);
      };
    });
    el.querySelectorAll('[data-collect-capex]').forEach((b) => {
      b.onclick = () => openCollectionModal(null, {
        type: 'capex',
        capexId: b.dataset.collectCapex,
        flatNo: b.dataset.collectFlat,
        amount: Number(b.dataset.collectAmt)
      });
    });
    el.querySelectorAll('[data-pay-reimb]').forEach((b) => {
      b.onclick = () => openReimbursementModal(b.dataset.payReimb, b.dataset.payFlat);
    });
    el.querySelectorAll('[data-del-reimb]').forEach((b) => {
      b.onclick = async () => {
        if (!requireAdmin()) return;
        const ok = await confirmModal('Delete Reimbursement Payout?', 'Trustee balance and pending owner reimbursement will be recalculated.', 'Delete', true);
        if (!ok) return;
        state.db.reimbursements = state.db.reimbursements.filter((r) => r.id !== b.dataset.delReimb);
        await saveState(true);
        render();
        toast('Reimbursement payout removed.', 'success');
      };
    });
  }

  function openReimbursementModal(expenseId, targetFlat) {
    if (!requireAdmin()) return;
    const exp = state.db.expenses.find((e) => e.id === expenseId);
    if (!exp) return;
    const cd = Calc.computeCapexDetail(state.db, exp);
    const or = (cd.ownerReimbursements || []).find((x) => x.flatNo === targetFlat) || cd.ownerReimbursements?.[0];
    if (!or) return;
    let workingImgs = [];

    openModal({
      title: `Reimburse Owner ${or.flatNo} (${or.ownerName})`,
      bodyHTML: `
        <div class="banner banner-warn mb-2">
          <div class="banner-body">For: <strong>${esc(exp.description)}</strong><br/>Gross Paid: <strong>${formatINR(or.grossPaid)}</strong>${or.offsetAmount > 0 ? ` − Share Offset: <strong>${formatINR(or.offsetAmount)}</strong>` : ''} • Net Reimbursable: <strong>${formatINR(or.reimbursableAmount)}</strong> • Already Paid: <strong>${formatINR(or.reimbursedTotal)}</strong> • Remaining: <strong>${formatINR(or.reimbursementPending)}</strong></div>
        </div>
        <form id="reimbForm" class="form-grid">
          <div class="form-row-2">
            <div class="field"><label>Payout Date *</label><input type="date" id="rfDate" class="input" value="${todayISO()}" required /></div>
            <div class="field"><label>Amount to Reimburse (₹) *</label><input type="number" step="0.01" min="1" max="${or.reimbursementPending}" id="rfAmt" class="input" value="${or.reimbursementPending}" required /></div>
          </div>
          <div class="form-row-2">
            <div class="field"><label>Payment Mode</label><select id="rfMode" class="select">${PAYMENT_MODES.map((m) => `<option value="${m}">${m}</option>`).join('')}</select></div>
            <div class="field"><label>Reference / UTR</label><input type="text" id="rfRef" class="input" placeholder="e.g., Bank transfer ref" /></div>
          </div>
          <div class="field">
            <label>Upload Payout Proof (Optional)</label>
            <input type="file" id="rfImg" accept="image/*" class="input" />
            <div class="bill-preview-grid" id="rfPreview"></div>
          </div>
          <div class="field"><label>Remarks</label><input type="text" id="rfRem" class="input" placeholder="e.g., Part 1 / Final settlement" /></div>
        </form>
      `,
      footerHTML: `
        <button type="button" class="btn" id="rfCancel">Cancel</button>
        <button type="submit" form="reimbForm" class="btn btn-primary">Record Payout</button>
      `,
      onMount: () => {
        document.getElementById('rfCancel').onclick = closeModal;
        document.getElementById('rfImg').onchange = async (ev) => {
          workingImgs = [];
          const file = ev.target.files?.[0];
          if (file) {
            try {
              const comp = await Storage.compressImageFile(file, 1100, 0.72);
              workingImgs.push(comp);
              document.getElementById('rfPreview').innerHTML = `<div class="bill-preview-item"><img src="${comp.dataUrl}" alt="Proof" /></div>`;
            } catch (err) { toast(err.message, 'error'); }
          }
        };
        document.getElementById('reimbForm').onsubmit = async (ev) => {
          ev.preventDefault();
          const amt = Number(document.getElementById('rfAmt').value);
          if (!(amt > 0)) { toast('Enter a valid amount.', 'error'); return; }
          state.db.reimbursements.push({
            id: uid('reimb'),
            expenseId: exp.id,
            toFlat: or.flatNo,
            amount: Calc.round2(amt),
            date: document.getElementById('rfDate').value,
            mode: document.getElementById('rfMode').value,
            reference: document.getElementById('rfRef').value.trim(),
            billImages: workingImgs,
            remarks: document.getElementById('rfRem').value.trim(),
            createdAt: new Date().toISOString()
          });
          await saveState(true);
          closeModal();
          render();
          toast(`Recorded ${formatINR(amt)} reimbursement to ${cd.payerFlat}.`, 'success');
        };
      }
    });
  }

  /* ==================== 5. PENDING DUES ==================== */

  function renderPending(el) {
    const p = Calc.computePendingSummary(state.db);
    const flatsPendingCount = p.flats.filter((f) => f.totalPending > 0.01).length;

    el.innerHTML = `
      <section class="kpi-grid">
        <div class="kpi-card accent-danger"><div class="kpi-label">Total Pending</div><div class="kpi-value text-danger">${formatINR(p.totalPending)}</div><div class="kpi-note">${flatsPendingCount} of 8 flats have dues</div></div>
        <div class="kpi-card accent-warn"><div class="kpi-label">Maintenance Pending</div><div class="kpi-value text-warn">${formatINR(p.totalMaintPending)}</div><div class="kpi-note">From ${formatMonth(state.db.settings.startMonth)}</div></div>
        <div class="kpi-card accent-capex"><div class="kpi-label">CapEx Share Pending</div><div class="kpi-value text-capex">${formatINR(p.totalCapexPending)}</div><div class="kpi-note">Owners only • Not tenants</div></div>
        <div class="kpi-card accent-success"><div class="kpi-label">Monthly Rate</div><div class="kpi-value">${formatINR(Calc.getCurrentRate(state.db))}</div><div class="kpi-note">${p.ownerCount} Owners • ${p.tenantCount} Tenants</div></div>
      </section>

      <div class="toolbar">
        <div class="subtabs mb-0">
          <button type="button" class="subtab ${state.pendingTab === 'summary' ? 'active' : ''}" data-ptab="summary">Flat Summary</button>
          <button type="button" class="subtab ${state.pendingTab === 'matrix' ? 'active' : ''}" data-ptab="matrix">Month-by-Month Matrix</button>
        </div>
        <button type="button" class="btn btn-sm" id="pendingCopyAllBtn">${ICONS.copy}<span>Copy Pending Summary</span></button>
      </div>

      ${state.pendingTab === 'summary' ? `
        <section class="card">
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Flat</th>
                  <th>Owner</th>
                  <th>Tenant</th>
                  <th class="text-right">Maint. Pending</th>
                  <th class="text-right">CapEx Pending</th>
                  <th class="text-right">Total Pending</th>
                  <th class="text-right">Reimb. Due</th>
                  <th class="text-right">Action</th>
                </tr>
              </thead>
              <tbody>
                ${p.flats.map((f) => `
                  <tr data-pending-flat="${f.flatNo}">
                    <td><span class="badge ${f.totalPending <= 0.01 ? 'badge-success' : 'badge-danger'}">${f.flatNo}</span></td>
                    <td><div class="cell-main">${esc(f.ownerName)}</div>${f.ownerPhone ? `<div class="cell-sub">${esc(f.ownerPhone)}</div>` : ''}</td>
                    <td>${f.tenantName ? `<div class="small fw-600">${esc(f.tenantName)}</div>${f.tenantPhone ? `<div class="cell-sub">${esc(f.tenantPhone)}</div>` : ''}` : (f.occupiedBy === 'Tenant' ? '<span class="xs muted">Tenant (name not added)</span>' : '<span class="xs muted">Owner staying</span>')}</td>
                    <td class="text-right">
                      <div class="fw-700 money ${f.maintPending > 0.01 ? 'text-danger' : 'text-success'}">${formatINR(f.maintPending)}</div>
                      ${f.unpaidMonths.length ? `<div class="cell-sub">${f.unpaidMonths.map((m) => formatMonth(m.month).split(' ')[0]).join(', ')}</div>` : ''}
                    </td>
                    <td class="text-right fw-700 money ${f.capexPending > 0.01 ? 'text-capex' : 'muted'}">${formatINR(f.capexPending)}</td>
                    <td class="text-right fw-800 money ${f.totalPending > 0.01 ? 'text-danger' : 'text-success'}">${f.totalPending <= 0.01 ? 'Clear ✓' : formatINR(f.totalPending)}</td>
                    <td class="text-right fw-700 money ${f.reimbReceivable > 0.01 ? 'text-warn' : 'muted'}">${f.reimbReceivable > 0.01 ? formatINR(f.reimbReceivable) : '—'}</td>
                    <td class="text-right">
                      <div class="row-actions">
                        ${f.totalPending > 0.01 ? `<button type="button" class="btn btn-sm btn-icon" data-remind-flat="${f.flatNo}" title="Copy WhatsApp reminder" aria-label="Copy WhatsApp reminder for ${f.flatNo}">${ICONS.copy}<span class="show-sm">Copy reminder</span></button>` : ''}
                        ${state.isAdmin && f.maintPending > 0.01 ? `<button type="button" class="btn btn-sm btn-primary" data-quick-pay="${f.flatNo}" data-pay-month="${f.unpaidMonths[0]?.month || currentMonthISO()}" data-pay-amt="${f.unpaidMonths[0]?.pending || Calc.getCurrentRate(state.db)}">Pay</button>` : ''}
                      </div>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
              <tfoot>
                <tr>
                  <td colspan="3">Grand Total Pending</td>
                  <td class="text-right money text-danger">${formatINR(p.totalMaintPending)}</td>
                  <td class="text-right money text-capex">${formatINR(p.totalCapexPending)}</td>
                  <td class="text-right money text-danger">${formatINR(p.totalPending)}</td>
                  <td colspan="2"></td>
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      ` : `
        <section class="card">
          <div class="table-wrap">
            <table class="matrix-table">
              <thead>
                <tr>
                  <th>Flat</th>
                  <th>Owner / Tenant</th>
                  ${p.months.map((m) => `<th class="text-center">${formatMonth(m)}</th>`).join('')}
                  <th class="text-right">Total Due</th>
                </tr>
              </thead>
              <tbody>
                ${p.flats.map((f) => `
                  <tr>
                    <td class="fw-800">${f.flatNo}</td>
                    <td><div class="cell-main">${esc(f.ownerName)}</div><div class="cell-sub">${f.tenantName ? 'Tenant: ' + esc(f.tenantName) : (f.occupiedBy === 'Tenant' ? 'Tenant (name not added)' : 'Owner occupied')}</div></td>
                    ${f.monthRows.map((mr) => `
                      <td><div class="mx-cell ${mr.status === 'Paid' ? 'mx-paid' : mr.status === 'Partial' ? 'mx-partial' : 'mx-pending'}">${mr.status === 'Paid' ? 'Paid <span class="tick">✓</span>' : 'Due ' + formatINR(mr.pending, 0)}</div></td>
                    `).join('')}
                    <td class="text-right fw-800 money ${f.maintPending > 0.01 ? 'text-danger' : 'text-success'}">${formatINR(f.maintPending)}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </section>
      `}
      <p class="small muted">A month or CapEx share with less than ${formatINR(Calc.SMALL_DUE_LIMIT)} left to pay counts as paid.</p>
    `;

    el.querySelectorAll('[data-ptab]').forEach((b) => { b.onclick = () => { state.pendingTab = b.dataset.ptab; render(); }; });
    el.querySelectorAll('[data-quick-pay]').forEach((b) => {
      b.onclick = () => openCollectionModal(null, {
        type: 'maintenance',
        flatNo: b.dataset.quickPay,
        month: b.dataset.payMonth,
        amount: Number(b.dataset.payAmt)
      });
    });
    el.querySelectorAll('[data-remind-flat]').forEach((b) => {
      b.onclick = () => {
        const f = p.flats.find((x) => x.flatNo === b.dataset.remindFlat);
        if (!f) return;
        const lines = [`*DB Apartments — Pending Dues Reminder (${f.flatNo})*`, `Dear ${f.ownerName}${f.tenantName ? ' / ' + f.tenantName : ''},`];
        if (f.maintPending > 0.01) lines.push(`• Maintenance Due: ${formatINR(f.maintPending)} (${f.unpaidMonths.map((m) => formatMonth(m.month)).join(', ')})`);
        if (f.capexPending > 0.01) lines.push(`• CapEx Share (Owner Only): ${formatINR(f.capexPending)}`);
        lines.push(`*Total Payable: ${formatINR(f.totalPending)}*`, `Kindly pay to Trustee (${state.db.settings.admin?.name || 'Admin'}). Thank you!`);
        copyText(lines.join('\n'), `WhatsApp reminder copied for ${f.flatNo}!`);
      };
    });
    document.getElementById('pendingCopyAllBtn').onclick = () => {
      const dueFlats = p.flats.filter((f) => f.totalPending > 0.01);
      const lines = [`*DB Apartments — Pending Dues Summary (${formatDate(todayISO())})*`];
      if (!dueFlats.length) lines.push('All 8 flats are clear! Zero pending dues.');
      else dueFlats.forEach((f) => lines.push(`${f.flatNo} (${f.ownerName}): ${formatINR(f.totalPending)} [Maint: ${formatINR(f.maintPending, 0)}, CapEx: ${formatINR(f.capexPending, 0)}]`));
      lines.push(`*Total Pending: ${formatINR(p.totalPending)}*`);
      copyText(lines.join('\n'), 'Pending dues summary copied for WhatsApp!');
    };
  }

  /* ==================== 6. REPORTS (Head-wise & Collections Period) ==================== */

  function renderReports(el) {
    const cmRange = Calc.getPresetRange('this_month');
    const cmHW = Calc.computeHeadwiseExpenses(state.db, cmRange.from, cmRange.to, 'ALL');
    const pHW = Calc.computeHeadwiseExpenses(state.db, state.reportFrom, state.reportTo, 'ALL');
    const pCol = Calc.computePeriodCollections(state.db, state.reportFrom, state.reportTo, 'ALL', 'ALL');
    const periodLabel = (state.reportFrom || state.reportTo) ? `${formatDate(state.reportFrom)} – ${formatDate(state.reportTo)}` : 'All Time';

    el.innerHTML = `
      <div class="toolbar">
        <div>${renderPresetButtons(state.reportPreset, 'rep')}</div>
        <div class="filter-group">
          <button class="btn btn-sm" id="repPrintBtn">Print</button>
          <button class="btn btn-primary btn-sm" id="repExcelBtn">${ICONS.download}<span>Export Period Excel</span></button>
        </div>
      </div>

      <div class="card">
        <div class="filter-group filter-fields">
          <div class="field"><label>From Date</label><input type="date" class="input input-inline" id="repFromInput" value="${state.reportFrom}" /></div>
          <div class="field"><label>To Date</label><input type="date" class="input input-inline" id="repToInput" value="${state.reportTo}" /></div>
          <div class="small muted filter-note">Showing: <strong style="color:var(--ink);">${periodLabel}</strong></div>
        </div>
      </div>

      <section class="kpi-grid">
        <div class="kpi-card accent-success"><div class="kpi-label">Collections (Period)</div><div class="kpi-value text-success">${formatINR(pCol.total)}</div><div class="kpi-note">${pCol.count} receipts</div></div>
        <div class="kpi-card accent-warn"><div class="kpi-label">Expenses (Period)</div><div class="kpi-value">${formatINR(pHW.grandTotal)}</div><div class="kpi-note">${pHW.count} bills across ${pHW.rows.length} heads</div></div>
        <div class="kpi-card"><div class="kpi-label">Maintenance Exp</div><div class="kpi-value">${formatINR(pHW.maintenanceTotal)}</div><div class="kpi-note">Regular running cost</div></div>
        <div class="kpi-card accent-capex"><div class="kpi-label">Capital Exp (Period)</div><div class="kpi-value text-capex">${formatINR(pHW.capitalTotal)}</div><div class="kpi-note">Owners only</div></div>
      </section>

      <div class="subtabs">
        <button type="button" class="subtab ${state.reportTab === 'headwise' ? 'active' : ''}" data-rtab="headwise">Head-wise Expenses</button>
        <button type="button" class="subtab ${state.reportTab === 'collections' ? 'active' : ''}" data-rtab="collections">Period Collection Details</button>
      </div>

      ${state.reportTab === 'headwise' ? `
        <div class="grid-2">
          <!-- Selected Period Full Head-wise -->
          <section class="card">
            <div class="card-header">
              <div>
                <h2 class="card-title">${ICONS.chart} Head-wise • ${periodLabel}</h2>
                <div class="card-subtitle">Click any head row to inspect bills &amp; photos</div>
              </div>
              <strong class="money">${formatINR(pHW.grandTotal)}</strong>
            </div>
            <div class="donut-wrap mb-2">
              ${Charts.renderDonutSVG(pHW.rows, pHW.grandTotal, 'Period Total')}
              <div class="head-legend">
                ${pHW.rows.length ? pHW.rows.map((r) => `
                  <div class="head-bar-row" role="button" tabindex="0" data-drill-head="${r.headId}">
                    <div class="head-bar-top">
                      <span style="display:inline-flex;align-items:center;gap:7px;font-weight:600;"><span class="color-dot" style="background:${Charts.headTone(r.color)};"></span>${esc(r.name)}</span>
                      <span class="money"><strong>${formatINR(r.total)}</strong> <span class="xs muted">(${r.pct}%)</span></span>
                    </div>
                    <div class="progress-track"><div class="progress-fill" style="width:${r.pct}%;background:${Charts.headTone(r.color)};"></div></div>
                  </div>
                `).join('') : '<div class="empty-inline">No expenses in this period.</div>'}
              </div>
            </div>
          </section>

          <!-- Current Month Quick Head-wise -->
          <section class="card">
            <div class="card-header">
              <div>
                <h2 class="card-title">${ICONS.receipt} This Month • ${cmRange.label}</h2>
                <div class="card-subtitle">Always shows current calendar month</div>
              </div>
              <strong class="money">${formatINR(cmHW.grandTotal)}</strong>
            </div>
            <div class="table-wrap">
              <table>
                <thead><tr><th>Head</th><th>Bills</th><th class="text-right">Total</th><th class="text-right">%</th></tr></thead>
                <tbody>
                  ${cmHW.rows.length ? cmHW.rows.map((r) => `
                    <tr>
                      <td><span style="display:inline-flex;align-items:center;gap:6px;font-weight:600;"><span class="color-dot" style="background:${Charts.headTone(r.color)};"></span>${esc(r.name)}</span></td>
                      <td class="small muted">${r.count}</td>
                      <td class="text-right fw-700 money">${formatINR(r.total)}</td>
                      <td class="text-right small muted">${r.pct}%</td>
                    </tr>
                  `).join('') : '<tr><td colspan="4" class="empty-inline">No expenses booked this month.</td></tr>'}
                </tbody>
                ${cmHW.rows.length ? `<tfoot><tr><td>Total</td><td>${cmHW.count}</td><td class="text-right money">${formatINR(cmHW.grandTotal)}</td><td class="text-right">100%</td></tr></tfoot>` : ''}
              </table>
            </div>
          </section>
        </div>

        <section class="card">
          <div class="card-header"><h2 class="card-title">Detailed Head-wise Table (${periodLabel})</h2></div>
          <div class="table-wrap">
            <table>
              <thead><tr><th>Expense Head</th><th>Type</th><th>Bills</th><th class="text-right">Trustee Paid</th><th class="text-right">Owner Paid</th><th class="text-right">Total (₹)</th><th class="text-right">%</th></tr></thead>
              <tbody>
                ${pHW.rows.length ? pHW.rows.map((r) => `
                  <tr style="cursor:pointer;" data-drill-head="${r.headId}">
                    <td><span style="display:inline-flex;align-items:center;gap:7px;font-weight:700;"><span class="color-dot" style="background:${Charts.headTone(r.color)};"></span>${esc(r.name)}</span></td>
                    <td><span class="badge ${r.type === 'Capital' ? 'badge-capex' : 'badge-neutral'}">${r.type}</span></td>
                    <td>${r.count}</td>
                    <td class="text-right money">${formatINR(r.trusteePaid)}</td>
                    <td class="text-right money">${formatINR(r.ownerPaid)}</td>
                    <td class="text-right fw-800 money">${formatINR(r.total)}</td>
                    <td class="text-right small muted">${r.pct}%</td>
                  </tr>
                `).join('') : '<tr><td colspan="7" class="empty-inline">No expenses for selected period.</td></tr>'}
              </tbody>
              ${pHW.rows.length ? `<tfoot><tr><td colspan="2">Grand Total</td><td>${pHW.count}</td><td class="text-right money">${formatINR(pHW.rows.reduce((s, r) => s + r.trusteePaid, 0))}</td><td class="text-right money">${formatINR(pHW.rows.reduce((s, r) => s + r.ownerPaid, 0))}</td><td class="text-right money">${formatINR(pHW.grandTotal)}</td><td class="text-right">100%</td></tr></tfoot>` : ''}
            </table>
          </div>
        </section>
      ` : `
        <section class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">Collection Details • ${periodLabel}</h2>
              <div class="card-subtitle">Maintenance: ${formatINR(pCol.maintTotal)} • CapEx Shares: ${formatINR(pCol.capexTotal)}</div>
            </div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              ${Object.entries(pCol.modeTotals).map(([m, v]) => `<span class="badge badge-teal">${esc(m)}: ${formatINR(v, 0)}</span>`).join('')}
            </div>
          </div>
          <div class="table-wrap">
            <table>
              <thead><tr><th>Date of Receipt</th><th>Flat</th><th>Owner</th><th>Tenant</th><th>Type / Month</th><th>Paid By</th><th>Mode / Ref</th><th class="text-right">Amount</th></tr></thead>
              <tbody>
                ${pCol.items.length ? pCol.items.map((c) => `
                  <tr>
                    <td class="fw-600">${formatDate(c.receiptDate)}</td>
                    <td><span class="badge badge-neutral">${c.flatNo}</span></td>
                    <td class="cell-main">${esc(c.ownerName)}</td>
                    <td class="small muted">${c.tenantName ? esc(c.tenantName) : '—'}</td>
                    <td><span class="badge ${c.type === 'capex' ? 'badge-capex' : 'badge-teal'}">${c.type === 'capex' ? 'CapEx Share' : formatMonth(c.month)}</span></td>
                    <td class="small">${esc(c.paidBy)}</td>
                    <td class="small">${esc(c.mode)} ${c.reference ? `• <span class="muted">${esc(c.reference)}</span>` : ''}</td>
                    <td class="text-right fw-800 money">${formatINR(c.amount)}</td>
                  </tr>
                `).join('') : '<tr><td colspan="8" class="empty-inline">No collections in this period.</td></tr>'}
              </tbody>
              ${pCol.items.length ? `<tfoot><tr><td colspan="7">Total Collected (${pCol.count} receipts)</td><td class="text-right money">${formatINR(pCol.total)}</td></tr></tfoot>` : ''}
            </table>
          </div>
        </section>
      `}
    `;

    el.querySelectorAll('[data-rep-preset]').forEach((b) => {
      b.onclick = () => {
        const r = Calc.getPresetRange(b.dataset.repPreset);
        state.reportPreset = b.dataset.repPreset;
        state.reportFrom = r.from;
        state.reportTo = r.to;
        render();
      };
    });
    document.getElementById('repFromInput').onchange = (e) => { state.reportFrom = e.target.value; state.reportPreset = 'custom'; render(); };
    document.getElementById('repToInput').onchange = (e) => { state.reportTo = e.target.value; state.reportPreset = 'custom'; render(); };
    el.querySelectorAll('[data-rtab]').forEach((b) => { b.onclick = () => { state.reportTab = b.dataset.rtab; render(); }; });
    document.getElementById('repPrintBtn').onclick = () => window.print();
    document.getElementById('repExcelBtn').onclick = () => doExcelExport(state.reportFrom, state.reportTo, periodLabel);

    el.querySelectorAll('[data-drill-head]').forEach((node) => {
      node.onclick = () => {
        const hid = node.dataset.drillHead;
        const row = pHW.rows.find((r) => r.headId === hid);
        if (!row) return;
        openModal({
          title: `${row.name} (${periodLabel})`,
          large: true,
          bodyHTML: `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Date</th><th>Description</th><th>Vendor</th><th>Paid By</th><th>Bill</th><th class="text-right">Amount</th></tr></thead>
                <tbody>
                  ${row.items.map((e) => `
                    <tr>
                      <td>${formatDate(e.date)}</td>
                      <td class="fw-600">${esc(e.description)}</td>
                      <td class="small muted">${esc(e.vendor || '—')}</td>
                      <td class="small">${e.paidByType === 'Owner' ? 'Owner ' + e.paidByFlat : 'Trustee'}</td>
                      <td>${renderBillBadge(e.billImages, e.description)}</td>
                      <td class="text-right fw-700 money">${formatINR(e.amount)}</td>
                    </tr>
                  `).join('')}
                </tbody>
                <tfoot><tr><td colspan="5">Head Total</td><td class="text-right money">${formatINR(row.total)}</td></tr></tfoot>
              </table>
            </div>
          `,
          onMount: (root) => { bindBillViewers(root); enhanceTables(root); }
        });
      };
    });
  }

  /* ==================== 7. FLATS, OWNERS & TENANTS ==================== */

  function renderFlats(el) {
    const p = Calc.computePendingSummary(state.db);
    el.innerHTML = `
      ${!state.isAdmin ? `
        <div class="banner banner-info">
          <div class="banner-body"><strong>Read-Only View:</strong> Unlock <strong>Admin Mode</strong> to edit Owner names, Tenant names, phone numbers, and occupancy status.</div>
          <div class="banner-actions"><button type="button" class="btn btn-sm btn-primary" id="flatsUnlockBtn">${ICONS.unlock}<span>Unlock Admin to Edit</span></button></div>
        </div>` : `
        <div class="banner banner-info">
          <div class="banner-body"><strong>Admin Edit Mode Active:</strong> Click any flat row or its <strong>Edit</strong> button to update the Owner name, Tenant name, phone numbers, or occupancy.</div>
          <div class="banner-actions"><button type="button" class="btn btn-sm btn-primary" id="flatsBulkEditBtn">${ICONS.edit}<span>Edit All 8 Flats</span></button></div>
        </div>`}
      <div class="card">
        <div class="card-header">
          <div>
            <h2 class="card-title">${ICONS.building} ${esc(state.db.settings.apartmentName)} — Flat Directory</h2>
            <div class="card-subtitle">${p.ownerCount} Flats • ${p.ownerCount} Owners • ${p.ownerCount - p.tenantCount} Owner-Occupied • ${p.tenantCount} Tenant-Occupied</div>
          </div>
          <span class="badge badge-teal">Rate: ${formatINR(Calc.getCurrentRate(state.db))}/mo</span>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Flat</th>
                <th>Owner Name</th>
                <th>Tenant Name</th>
                <th>Status</th>
                <th class="text-right">Maint. Due</th>
                <th class="text-right">CapEx Due</th>
                <th class="text-right">Reimb.</th>
                <th class="text-right">Action</th>
              </tr>
            </thead>
            <tbody>
              ${p.flats.map((f) => `
                <tr data-row-flat="${f.flatNo}" style="cursor:pointer;" title="Click to edit ${f.flatNo}">
                  <td><span class="badge badge-neutral" style="font-size:13px;padding:4px 10px;">${f.flatNo}</span></td>
                  <td><div class="cell-main">${esc(f.ownerName)}</div>${f.ownerPhone ? `<div class="cell-sub">${esc(f.ownerPhone)}</div>` : ''}</td>
                  <td>${f.tenantName ? `<div class="cell-main">${esc(f.tenantName)}</div>${f.tenantPhone ? `<div class="cell-sub">${esc(f.tenantPhone)}</div>` : ''}` : (f.occupiedBy === 'Tenant' ? '<span class="xs muted">Name not added</span>' : '<span class="muted small">—</span>')}</td>
                  <td><span class="badge ${f.occupiedBy === 'Tenant' ? 'badge-teal' : 'badge-neutral'}">${f.occupiedBy === 'Tenant' ? 'Tenant' : 'Owner'}</span></td>
                  <td class="text-right fw-700 money ${f.maintPending > 0.01 ? 'text-danger' : 'text-success'}">${formatINR(f.maintPending)}</td>
                  <td class="text-right fw-700 money ${f.capexPending > 0.01 ? 'text-capex' : 'muted'}">${formatINR(f.capexPending)}</td>
                  <td class="text-right fw-700 money ${f.reimbReceivable > 0.01 ? 'text-warn' : 'muted'}">${f.reimbReceivable > 0.01 ? formatINR(f.reimbReceivable) : '—'}</td>
                  <td class="text-right">
                    <button type="button" class="btn btn-sm ${state.isAdmin ? 'btn-primary' : ''}" data-edit-flat="${f.flatNo}">${state.isAdmin ? ICONS.edit : ICONS.lock}<span>${state.isAdmin ? 'Edit' : 'Unlock'}</span></button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    const unlockBtn = document.getElementById('flatsUnlockBtn');
    if (unlockBtn) unlockBtn.onclick = handleAdminToggle;
    const bulkBtn = document.getElementById('flatsBulkEditBtn');
    if (bulkBtn) bulkBtn.onclick = openBulkFlatsModal;

    el.querySelectorAll('[data-edit-flat]').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        openFlatModal(b.dataset.editFlat);
      };
    });
    el.querySelectorAll('[data-row-flat]').forEach((tr) => {
      tr.onclick = () => openFlatModal(tr.dataset.rowFlat);
    });
  }

  function openFlatModal(flatNo) {
    if (!requireAdmin()) return;
    const f = state.db.flats.find((x) => x.flatNo === flatNo);
    if (!f) return;
    openModal({
      title: `Edit Flat ${f.flatNo}`,
      bodyHTML: `
        <form id="flatForm" class="form-grid">
          <div class="form-row-2">
            <div class="field"><label for="flOwner">Owner Name *</label><input type="text" id="flOwner" class="input" value="${esc(f.ownerName)}" required /></div>
            <div class="field"><label for="flOwnerPh">Owner Phone</label><input type="tel" id="flOwnerPh" class="input" value="${esc(f.ownerPhone || '')}" /></div>
          </div>
          <div class="field">
            <label for="flOcc">Occupancy Status</label>
            <select id="flOcc" class="select">
              <option value="Owner" ${f.occupiedBy !== 'Tenant' ? 'selected' : ''}>Owner Occupied</option>
              <option value="Tenant" ${f.occupiedBy === 'Tenant' ? 'selected' : ''}>Tenant Occupied</option>
            </select>
          </div>
          <div class="form-row-2">
            <div class="field"><label for="flTenant">Tenant Name</label><input type="text" id="flTenant" class="input" value="${esc(f.tenantName || '')}" placeholder="Leave blank if owner staying" /></div>
            <div class="field"><label for="flTenantPh">Tenant Phone</label><input type="tel" id="flTenantPh" class="input" value="${esc(f.tenantPhone || '')}" /></div>
          </div>
        </form>
      `,
      footerHTML: `<button type="button" class="btn" id="flCancel">Cancel</button><button type="submit" form="flatForm" class="btn btn-primary">Save Flat</button>`,
      onMount: () => {
        const occEl = document.getElementById('flOcc');
        const tenantEl = document.getElementById('flTenant');
        const tenantPhEl = document.getElementById('flTenantPh');
        // Auto-set occupancy to Tenant when typing a tenant name
        tenantEl.oninput = () => {
          if (tenantEl.value.trim() && occEl.value !== 'Tenant') occEl.value = 'Tenant';
        };
        document.getElementById('flCancel').onclick = closeModal;
        document.getElementById('flatForm').onsubmit = async (e) => {
          e.preventDefault();
          const tName = tenantEl.value.trim();
          const occ = occEl.value;
          f.ownerName = document.getElementById('flOwner').value.trim() || f.flatNo;
          f.ownerPhone = document.getElementById('flOwnerPh').value.trim();
          f.occupiedBy = occ;
          f.tenantName = occ === 'Owner' ? '' : tName;
          f.tenantPhone = occ === 'Owner' ? '' : tenantPhEl.value.trim();
          await saveState(true);
          closeModal();
          render();
          toast(`Flat ${f.flatNo} updated.`, 'success');
        };
      }
    });
  }

  function openBulkFlatsModal() {
    if (!requireAdmin()) return;
    openModal({
      title: 'Edit All 8 Flats — Owners & Tenants',
      large: true,
      bodyHTML: `
        <form id="bulkFlatsForm">
          <div class="table-wrap">
            <table>
              <thead>
                <tr><th>Flat</th><th>Owner Name</th><th>Owner Phone</th><th>Occupancy</th><th>Tenant Name</th><th>Tenant Phone</th></tr>
              </thead>
              <tbody>
                ${(state.db.flats || []).map((f) => `
                  <tr>
                    <td class="fw-800">${f.flatNo}</td>
                    <td><input type="text" class="input" style="min-width:125px;padding:6px 8px;" data-bf-owner="${f.flatNo}" value="${esc(f.ownerName)}" required /></td>
                    <td><input type="tel" class="input" style="min-width:105px;padding:6px 8px;" data-bf-oph="${f.flatNo}" value="${esc(f.ownerPhone || '')}" /></td>
                    <td>
                      <select class="select" style="min-width:92px;padding:6px 8px;" data-bf-occ="${f.flatNo}">
                        <option value="Owner" ${f.occupiedBy !== 'Tenant' ? 'selected' : ''}>Owner</option>
                        <option value="Tenant" ${f.occupiedBy === 'Tenant' ? 'selected' : ''}>Tenant</option>
                      </select>
                    </td>
                    <td><input type="text" class="input" style="min-width:125px;padding:6px 8px;" data-bf-tenant="${f.flatNo}" value="${esc(f.tenantName || '')}" placeholder="If tenant" /></td>
                    <td><input type="tel" class="input" style="min-width:105px;padding:6px 8px;" data-bf-tph="${f.flatNo}" value="${esc(f.tenantPhone || '')}" /></td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </form>
      `,
      footerHTML: `<button type="button" class="btn" id="bfCancel">Cancel</button><button type="submit" form="bulkFlatsForm" class="btn btn-primary">Save All 8 Flats</button>`,
      onMount: (root) => {
        enhanceTables(root);
        // Typing a tenant name auto-switches occupancy dropdown to Tenant
        root.querySelectorAll('[data-bf-tenant]').forEach((inp) => {
          inp.oninput = () => {
            const occSel = root.querySelector(`[data-bf-occ="${inp.dataset.bfTenant}"]`);
            if (inp.value.trim() && occSel) occSel.value = 'Tenant';
          };
        });
        document.getElementById('bfCancel').onclick = closeModal;
        document.getElementById('bulkFlatsForm').onsubmit = async (e) => {
          e.preventDefault();
          (state.db.flats || []).forEach((f) => {
            const o = root.querySelector(`[data-bf-owner="${f.flatNo}"]`).value.trim();
            const op = root.querySelector(`[data-bf-oph="${f.flatNo}"]`).value.trim();
            const occ = root.querySelector(`[data-bf-occ="${f.flatNo}"]`).value;
            const t = root.querySelector(`[data-bf-tenant="${f.flatNo}"]`).value.trim();
            const tp = root.querySelector(`[data-bf-tph="${f.flatNo}"]`).value.trim();
            f.ownerName = o || f.flatNo;
            f.ownerPhone = op;
            f.occupiedBy = occ;
            f.tenantName = occ === 'Owner' ? '' : t;
            f.tenantPhone = occ === 'Owner' ? '' : tp;
          });
          await saveState(true);
          closeModal();
          render();
          toast('All 8 flats updated!', 'success');
        };
      }
    });
  }

  /* ==================== 8. SETTINGS, ADMIN ROTATION, HEADS & SYNC ==================== */

  function renderSettings(el) {
    const st = state.db.settings;
    const adm = st.admin || {};
    const curRate = Calc.getCurrentRate(state.db);
    const syncCfg = Sync.getConfig(state.db);
    const rateHistory = (state.db.rateHistory || []).slice().sort((a, b) => b.effectiveFrom.localeCompare(a.effectiveFrom));
    const history = (state.db.adminHistory || []).slice().sort((a, b) => (b.termEndDate || '').localeCompare(a.termEndDate || ''));

    el.innerHTML = `
      ${!state.isAdmin ? `
        <div class="banner banner-info">
          <div class="banner-body">You are in <strong>Read-Only Resident View</strong>. Unlock Admin Mode to edit rates, rotate trustee, modify expense heads, or publish updates online.</div>
          <div class="banner-actions"><button class="btn btn-sm btn-primary" id="setUnlockBtn">${ICONS.unlock}<span>Unlock Admin</span></button></div>
        </div>` : ''}

      <div class="grid-2">
        <!-- Admin / Trustee Rotation (6 Months) -->
        <section class="card">
          <div class="card-header">
            <h2 class="card-title">${ICONS.shield} Admin / Trustee (6-Month Rotation)</h2>
            <span class="badge badge-teal">Active</span>
          </div>
          <div class="trustee-box">
            <div class="fw-800" style="font-size:16px;">${esc(adm.name || '—')} <span class="badge badge-neutral">${esc(adm.flatNo || '—')}</span></div>
            <div class="small muted mt-1">${adm.phone ? esc(adm.phone) + ' • ' : ''}Term Start: <strong>${formatDate(adm.termStartDate)}</strong></div>
            <div class="small mt-1">Next Rotation: <strong>${formatDate(adm.nextRotationDate)}</strong> (Every ${adm.rotationMonths || 6} months)</div>
          </div>
          ${state.isAdmin ? `
            <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px;">
              <button class="btn btn-primary btn-sm" id="rotateAdminBtn">${ICONS.sync}<span>Change / Handover Admin</span></button>
              <button class="btn btn-sm" id="changePinBtn">${ICONS.lock}<span>Change Admin PIN</span></button>
            </div>
          ` : ''}
          <div class="xs fw-700 muted mb-1" style="text-transform:uppercase;">Past Admin History</div>
          ${history.length ? `
            <div class="table-wrap">
              <table>
                <thead><tr><th>Name</th><th>Flat</th><th>Tenure</th></tr></thead>
                <tbody>
                  ${history.map((h) => `<tr><td class="fw-600">${esc(h.name)}</td><td>${esc(h.flatNo)}</td><td class="xs muted">${formatDate(h.termStartDate)} → ${formatDate(h.termEndDate)}${h.handoffNote ? `<div>${esc(h.handoffNote)}</div>` : ''}</td></tr>`).join('')}
                </tbody>
              </table>
            </div>
          ` : '<div class="xs muted">No previous rotation history yet.</div>'}
        </section>

        <!-- Monthly Fixed Maintenance Rate -->
        <section class="card">
          <div class="card-header">
            <h2 class="card-title">${ICONS.wallet} Monthly Fixed Collection Rate</h2>
            <strong class="money text-primary" style="font-size:18px;">${formatINR(curRate)}/mo</strong>
          </div>
          <p class="xs muted mt-0">Change the fixed monthly maintenance amount anytime with an effective month. Earlier months keep their original rate automatically.</p>
          ${state.isAdmin ? `<button class="btn btn-primary btn-sm mb-2" id="changeRateBtn">${ICONS.edit}<span>Change Monthly Amount</span></button>` : ''}
          <div class="table-wrap">
            <table>
              <thead><tr><th>Effective From</th><th class="text-right">Amount</th><th>Note</th></tr></thead>
              <tbody>
                ${rateHistory.map((r) => `<tr><td class="fw-600">${formatMonth(r.effectiveFrom)}</td><td class="text-right fw-700 money">${formatINR(r.amount)}</td><td class="xs muted">${esc(r.note || '—')}</td></tr>`).join('')}
              </tbody>
            </table>
          </div>
        </section>
      </div>

      <div class="grid-2">
        <!-- Apartment Profile & Opening Balance -->
        <section class="card">
          <div class="card-header"><h2 class="card-title">${ICONS.building} Apartment &amp; Opening Balance</h2></div>
          <form id="aptProfileForm" class="form-grid">
            <div class="field"><label>Apartment Name</label><input type="text" id="stAptName" class="input" value="${esc(st.apartmentName)}" ${!state.isAdmin ? 'disabled' : ''} /></div>
            <div class="form-row-2">
              <div class="field"><label>Opening Trustee Balance (₹)</label><input type="number" step="0.01" id="stOpening" class="input" value="${st.openingBalance || 0}" ${!state.isAdmin ? 'disabled' : ''} /></div>
              <div class="field"><label>Opening Balance Date</label><input type="date" id="stOpeningDate" class="input" value="${esc(st.openingDate || '2026-10-01')}" ${!state.isAdmin ? 'disabled' : ''} /></div>
            </div>
            <div class="field"><label>Maintenance / Accounting Start Month</label><input type="month" id="stStartMonth" class="input" value="${esc(st.startMonth || '2026-10')}" ${!state.isAdmin ? 'disabled' : ''} /><div class="field-hint">Pending dues &amp; matrix calculate from this month (e.g., Oct 2026 = 01.10.2026).</div></div>
            <div class="field"><label>Address / Notes</label><input type="text" id="stAddr" class="input" value="${esc(st.address || '')}" placeholder="Optional address" ${!state.isAdmin ? 'disabled' : ''} /></div>
            ${state.isAdmin ? `<button type="submit" class="btn btn-primary btn-sm" style="width:fit-content;">Save Apartment Settings</button>` : ''}
          </form>
        </section>

        <!-- Server Sync (backend details hidden from users) -->
        <section class="card">
          <div class="card-header">
            <h2 class="card-title">${ICONS.sync} Server Sync</h2>
            <span class="badge ${state.online && syncCfg.appsScriptUrl ? 'badge-success' : 'badge-neutral'}">${state.online ? 'Connected' : 'Offline'}</span>
          </div>
          <p class="xs muted mt-0">Data syncs automatically with the server when the app loads or refreshes, and updates save in the background.</p>
          <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
            <button class="btn btn-sm" id="syncFetchBtn">${ICONS.sync}<span>Sync Now</span></button>
            ${state.isAdmin ? `<button class="btn btn-primary btn-sm" id="syncPubNowBtn">${ICONS.upload}<span>Save Now</span></button>` : ''}
          </div>
          <div class="xs muted">
            Last sync to server: <strong>${state.meta.lastSyncedAt ? new Date(state.meta.lastSyncedAt).toLocaleString() : 'Never'}</strong>
          </div>
        </section>
      </div>

      <!-- Expense Heads & Backup -->
      <div class="grid-2">
        <section class="card">
          <div class="card-header">
            <h2 class="card-title">${ICONS.receipt} Editable Expense Heads</h2>
            ${state.isAdmin ? `<button class="btn btn-primary btn-sm" id="stHeadsBtn">${ICONS.edit}<span>Manage Heads</span></button>` : ''}
          </div>
          <div style="display:flex;flex-wrap:wrap;gap:6px;">
            ${(state.db.expenseHeads || []).filter((h) => h.active !== false).map((h) => `
              <span class="badge ${h.type === 'Capital' ? 'badge-capex' : 'badge-neutral'}">
                <span class="color-dot" style="background:${Charts.headTone(h.color)};width:8px;height:8px;"></span>${esc(h.name)}
              </span>
            `).join('')}
          </div>
        </section>

        <section class="card">
          <div class="card-header"><h2 class="card-title">${ICONS.download} Excel, Backup &amp; Reset</h2></div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button class="btn btn-primary btn-sm" id="stExcelAllBtn">${ICONS.download}<span>Full Excel (.xlsx)</span></button>
            <button class="btn btn-sm" id="stExportJsonBtn">Export JSON Backup</button>
            ${state.isAdmin ? `
              <label class="btn btn-sm" for="stImportJsonInput" style="cursor:pointer;">Import JSON Backup<input type="file" id="stImportJsonInput" accept=".json,application/json" class="hidden" /></label>
              <button class="btn btn-sm btn-danger-outline" id="stFreshBtn">Start Fresh (Clear Sample)</button>
            ` : ''}
          </div>
        </section>
      </div>
    `;

    const ulBtn = document.getElementById('setUnlockBtn'); if (ulBtn) ulBtn.onclick = handleAdminToggle;
    const rotBtn = document.getElementById('rotateAdminBtn'); if (rotBtn) rotBtn.onclick = openRotateAdminModal;
    const cpBtn = document.getElementById('changePinBtn'); if (cpBtn) cpBtn.onclick = openChangePinModal;
    const crBtn = document.getElementById('changeRateBtn'); if (crBtn) crBtn.onclick = openChangeRateModal;
    const shBtn = document.getElementById('stHeadsBtn'); if (shBtn) shBtn.onclick = openHeadsModal;
    document.getElementById('syncFetchBtn').onclick = () => refreshOnlineData(false);
    const spBtn = document.getElementById('syncPubNowBtn'); if (spBtn) spBtn.onclick = publishOnline;
    document.getElementById('stExcelAllBtn').onclick = () => doExcelExport('', '', 'All Time');
    document.getElementById('stExportJsonBtn').onclick = () => { Sync.downloadJsonBackup(state.db); toast('JSON backup downloaded.', 'success'); };

    const profForm = document.getElementById('aptProfileForm');
    if (profForm) {
      profForm.onsubmit = async (e) => {
        e.preventDefault();
        if (!requireAdmin()) return;
        st.apartmentName = document.getElementById('stAptName').value.trim() || 'DB Apartments';
        st.openingBalance = Calc.round2(Number(document.getElementById('stOpening').value) || 0);
        st.openingDate = document.getElementById('stOpeningDate').value || '2026-10-01';
        st.startMonth = document.getElementById('stStartMonth').value || '2026-10';
        st.startMonthManuallySet = true;
        st.address = document.getElementById('stAddr').value.trim();
        // Ensure rate history covers from the chosen start month
        if (Array.isArray(state.db.rateHistory) && state.db.rateHistory.length) {
          const sorted = state.db.rateHistory.slice().sort((a, b) => a.effectiveFrom.localeCompare(b.effectiveFrom));
          if (st.startMonth < sorted[0].effectiveFrom) {
            sorted[0].effectiveFrom = st.startMonth;
          }
        }
        await saveState(true);
        render();
        toast('Apartment settings saved!', 'success');
      };
    }



    const impIn = document.getElementById('stImportJsonInput');
    if (impIn) {
      impIn.onchange = async (ev) => {
        const file = ev.target.files?.[0];
        if (!file) return;
        try {
          const data = await Sync.parseBackupFile(file);
          const ok = await confirmModal('Restore Backup?', `Replace current ledger with backup "${file.name}"?`, 'Restore', true);
          if (!ok) return;
          state.db = data;
          await saveState(true);
          render();
          toast('Backup restored successfully!', 'success');
        } catch (err) { toast(err.message, 'error'); }
        ev.target.value = '';
      };
    }
    const freshBtn = document.getElementById('stFreshBtn');
    if (freshBtn) freshBtn.onclick = startFreshConfirm;
  }

  async function startFreshConfirm() {
    if (!requireAdmin()) return;
    const ok = await confirmModal(
      'Start Fresh (Clear Sample Data)?',
      'This keeps DB Apartments (8 flats F1–T2, ₹2,500/mo, all expense heads) and your current Admin PIN, but clears all sample transactions so you can enter your real data.',
      'Start Fresh',
      true
    );
    if (!ok) return;
    const pinHash = state.db.settings.admin?.pinHash;
    const pinIsDefault = state.db.settings.admin?.pinIsDefault;
    const adminName = state.db.settings.admin?.name;
    const adminFlat = state.db.settings.admin?.flatNo;
    const fresh = createEmptyDatabase();
    fresh.settings.admin.pinHash = pinHash;
    fresh.settings.admin.pinIsDefault = pinIsDefault;
    fresh.settings.admin.name = adminName || 'Trustee (F1)';
    fresh.settings.admin.flatNo = adminFlat || 'F1';
    fresh.settings.sync = { ...state.db.settings.sync };
    state.db = fresh;
    await saveState(true);
    render();
    toast('Fresh empty ledger ready! Enter your Opening Balance & Flats.', 'success');
  }

  function openHeadsModal() {
    if (!requireAdmin()) return;
    function show() {
      const heads = state.db.expenseHeads || [];
      openModal({
        title: 'Manage Expense Heads',
        large: true,
        bodyHTML: `
          <form id="newHeadForm" style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:16px;padding:12px;border-radius:12px;background:var(--surface-alt);border:1px solid var(--border);">
            <input type="text" id="nhName" class="input" style="flex:1;min-width:160px;" placeholder="New head name (e.g., Garden, Sump Cleaning)" required />
            <select id="nhType" class="select input-inline">
              <option value="Maintenance">Maintenance</option>
              <option value="Capital">Capital (Owners Only)</option>
            </select>
            <input type="color" id="nhColor" value="#2f4fd0" style="width:42px;height:38px;border:1px solid var(--border-strong);border-radius:8px;cursor:pointer;background:#fff;" title="Pick badge color" />
            <button type="submit" class="btn btn-primary btn-sm">${ICONS.plus}<span>Add Head</span></button>
          </form>
          <div class="table-wrap">
            <table class="heads-table">
              <thead><tr><th>Color</th><th>Head Name</th><th>Type</th><th class="text-right">Action</th></tr></thead>
              <tbody>
                ${heads.map((h) => `
                  <tr>
                    <td><input type="color" value="${Charts.headTone(h.color)}" data-hcolor="${h.id}" style="width:32px;height:28px;border:0;background:transparent;cursor:pointer;" /></td>
                    <td><input type="text" class="input" style="padding:5px 8px;" value="${esc(h.name)}" data-hname="${h.id}" /></td>
                    <td>
                      <select class="select" style="padding:5px 8px;" data-htype="${h.id}">
                        <option value="Maintenance" ${h.type !== 'Capital' ? 'selected' : ''}>Maintenance</option>
                        <option value="Capital" ${h.type === 'Capital' ? 'selected' : ''}>Capital</option>
                      </select>
                    </td>
                    <td class="text-right">
                      <button type="button" class="btn btn-sm btn-icon btn-danger-outline" data-hdel="${h.id}" title="Delete head">${ICONS.trash}</button>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        `,
        footerHTML: `<button type="button" class="btn btn-primary" id="headsDoneBtn">Done</button>`,
        onMount: (root) => {
          document.getElementById('headsDoneBtn').onclick = () => { closeModal(); render(); };
          document.getElementById('newHeadForm').onsubmit = async (e) => {
            e.preventDefault();
            const name = document.getElementById('nhName').value.trim();
            if (!name) return;
            state.db.expenseHeads.push({
              id: uid('h'),
              name,
              type: document.getElementById('nhType').value,
              color: document.getElementById('nhColor').value || HEAD_COLORS[Math.floor(Math.random() * HEAD_COLORS.length)],
              active: true
            });
            await saveState(true);
            toast(`Head "${name}" added.`, 'success');
            show();
          };
          root.querySelectorAll('[data-hname]').forEach((inp) => {
            inp.onchange = async () => {
              const h = state.db.expenseHeads.find((x) => x.id === inp.dataset.hname);
              if (h && inp.value.trim()) { h.name = inp.value.trim(); await saveState(true); toast('Head renamed.', 'success'); }
            };
          });
          root.querySelectorAll('[data-htype]').forEach((sel) => {
            sel.onchange = async () => {
              const h = state.db.expenseHeads.find((x) => x.id === sel.dataset.htype);
              if (h) { h.type = sel.value; await saveState(true); toast('Head type updated.', 'success'); }
            };
          });
          root.querySelectorAll('[data-hcolor]').forEach((clr) => {
            clr.onchange = async () => {
              const h = state.db.expenseHeads.find((x) => x.id === clr.dataset.hcolor);
              if (h) { h.color = clr.value; await saveState(true); }
            };
          });
          root.querySelectorAll('[data-hdel]').forEach((btn) => {
            btn.onclick = async () => {
              const id = btn.dataset.hdel;
              const used = (state.db.expenses || []).some((e) => e.headId === id);
              if (used) { toast('Cannot delete — this head has expenses booked under it. You can rename it instead.', 'warn'); return; }
              state.db.expenseHeads = state.db.expenseHeads.filter((x) => x.id !== id);
              await saveState(true);
              show();
            };
          });
        }
      });
    }
    show();
  }

  function openChangeRateModal() {
    if (!requireAdmin()) return;
    openModal({
      title: 'Change Monthly Maintenance Amount',
      bodyHTML: `
        <form id="rateForm" class="form-grid">
          <div class="field"><label>New Fixed Monthly Amount (₹) *</label><input type="number" step="1" min="1" id="rtAmt" class="input" value="${Calc.getCurrentRate(state.db)}" required /></div>
          <div class="field"><label>Effective From Month *</label><input type="month" id="rtFrom" class="input" value="${currentMonthISO()}" required /></div>
          <div class="field"><label>Reason / Note</label><input type="text" id="rtNote" class="input" placeholder="e.g., Revised in association meeting" /></div>
        </form>
      `,
      footerHTML: `<button type="button" class="btn" id="rtCancel">Cancel</button><button type="submit" form="rateForm" class="btn btn-primary">Update Rate</button>`,
      onMount: () => {
        document.getElementById('rtCancel').onclick = closeModal;
        document.getElementById('rateForm').onsubmit = async (e) => {
          e.preventDefault();
          const amt = Number(document.getElementById('rtAmt').value);
          const from = document.getElementById('rtFrom').value;
          if (!(amt > 0) || !from) return;
          const existing = (state.db.rateHistory || []).find((r) => r.effectiveFrom === from);
          if (existing) {
            existing.amount = Calc.round2(amt);
            existing.note = document.getElementById('rtNote').value.trim();
            existing.updatedAt = new Date().toISOString();
          } else {
            state.db.rateHistory.push({
              id: uid('rate'),
              amount: Calc.round2(amt),
              effectiveFrom: from,
              note: document.getElementById('rtNote').value.trim(),
              updatedAt: new Date().toISOString()
            });
          }
          state.db.settings.defaultMonthlyAmount = Calc.round2(amt);
          await saveState(true);
          closeModal();
          render();
          toast(`Monthly rate set to ${formatINR(amt)} from ${formatMonth(from)}.`, 'success');
        };
      }
    });
  }

  function openChangePinModal() {
    if (!requireAdmin()) return;
    openModal({
      title: 'Change Admin PIN',
      bodyHTML: `
        <form id="pinChgForm" class="form-grid">
          <div class="field"><label>New Admin PIN (4–8 digits) *</label><input type="password" inputmode="numeric" id="np1" class="input" minlength="4" required /></div>
          <div class="field"><label>Confirm New PIN *</label><input type="password" inputmode="numeric" id="np2" class="input" minlength="4" required /></div>
        </form>
      `,
      footerHTML: `<button type="button" class="btn" id="npCancel">Cancel</button><button type="submit" form="pinChgForm" class="btn btn-primary">Save New PIN</button>`,
      onMount: () => {
        document.getElementById('npCancel').onclick = closeModal;
        document.getElementById('pinChgForm').onsubmit = async (e) => {
          e.preventDefault();
          const p1 = document.getElementById('np1').value.trim();
          const p2 = document.getElementById('np2').value.trim();
          if (p1.length < 4) { toast('PIN must be at least 4 characters.', 'error'); return; }
          if (p1 !== p2) { toast('PINs do not match.', 'error'); return; }
          state.db.settings.admin.pinHash = await hashPin(p1);
          state.db.settings.admin.pinIsDefault = false;
          await saveState(true);
          closeModal();
          render();
          toast('Admin PIN updated securely!', 'success');
        };
      }
    });
  }

  function openRotateAdminModal() {
    if (!requireAdmin()) return;
    const oldAdm = state.db.settings.admin || {};
    const today = todayISO();
    const s = Calc.computeTrusteeSummary(state.db);
    openModal({
      title: 'Change / Handover Admin (6-Month Rotation)',
      bodyHTML: `
        <div class="banner banner-info mb-2">
          <div class="banner-body">Outgoing Admin: <strong>${esc(oldAdm.name)} (${esc(oldAdm.flatNo)})</strong> • Current Trustee Balance being handed over: <strong>${formatINR(s.trusteeBalance)}</strong></div>
        </div>
        <form id="rotForm" class="form-grid">
          <div class="form-row-2">
            <div class="field">
              <label>Pick New Admin Flat</label>
              <select id="rotFlat" class="select">
                ${(state.db.flats || []).map((f) => `<option value="${f.flatNo}" data-oname="${esc(f.ownerName)}" data-ophone="${esc(f.ownerPhone || '')}">${f.flatNo} — ${esc(f.ownerName)}</option>`).join('')}
              </select>
            </div>
            <div class="field"><label>New Admin Name *</label><input type="text" id="rotName" class="input" required /></div>
          </div>
          <div class="form-row-2">
            <div class="field"><label>New Admin Phone</label><input type="tel" id="rotPhone" class="input" /></div>
            <div class="field"><label>Rotation Cycle (Months)</label><input type="number" id="rotMonths" class="input" min="1" max="24" value="6" /></div>
          </div>
          <div class="form-row-2">
            <div class="field"><label>Term Start Date *</label><input type="date" id="rotStart" class="input" value="${today}" required /></div>
            <div class="field"><label>New Admin PIN (Optional)</label><input type="password" inputmode="numeric" id="rotPin" class="input" placeholder="Leave blank to keep current" /></div>
          </div>
          <div class="field"><label>Handover Note</label><input type="text" id="rotNote" class="input" placeholder="e.g., Handed over ₹${Math.round(s.trusteeBalance)} balance & bills" /></div>
        </form>
      `,
      footerHTML: `<button type="button" class="btn" id="rotCancel">Cancel</button><button type="submit" form="rotForm" class="btn btn-primary">Complete Handover</button>`,
      onMount: () => {
        const flatSel = document.getElementById('rotFlat');
        const nameEl = document.getElementById('rotName');
        const phEl = document.getElementById('rotPhone');
        function fillFromFlat() {
          const opt = flatSel.options[flatSel.selectedIndex];
          nameEl.value = opt.dataset.oname || '';
          phEl.value = opt.dataset.ophone || '';
        }
        flatSel.onchange = fillFromFlat;
        fillFromFlat();
        document.getElementById('rotCancel').onclick = closeModal;
        document.getElementById('rotForm').onsubmit = async (e) => {
          e.preventDefault();
          const start = document.getElementById('rotStart').value || today;
          const months = Math.max(1, Number(document.getElementById('rotMonths').value) || 6);
          state.db.adminHistory.unshift({
            id: uid('adm'),
            name: oldAdm.name || 'Previous Admin',
            flatNo: oldAdm.flatNo || '—',
            phone: oldAdm.phone || '',
            termStartDate: oldAdm.termStartDate || start,
            termEndDate: start,
            handoffNote: document.getElementById('rotNote').value.trim() || `Handed over ${formatINR(s.trusteeBalance)} balance.`
          });
          const newPin = document.getElementById('rotPin').value.trim();
          state.db.settings.admin = {
            name: nameEl.value.trim(),
            flatNo: flatSel.value,
            phone: phEl.value.trim(),
            termStartDate: start,
            nextRotationDate: addMonthsToDate(start, months),
            rotationMonths: months,
            pinHash: newPin.length >= 4 ? await hashPin(newPin) : oldAdm.pinHash,
            pinIsDefault: newPin.length >= 4 ? false : oldAdm.pinIsDefault
          };
          await saveState(true);
          closeModal();
          render();
          toast(`Admin handed over to ${nameEl.value.trim()} (${flatSel.value}).`, 'success', 4200);
        };
      }
    });
  }

  /* -------------------- Bootstrapping -------------------- */

  async function init() {
    state.meta = await Storage.loadMeta();
    const local = await Storage.loadLocalData();

    if (local && Array.isArray(local.flats) && local.settings) {
      state.db = local;
      // Ensure maintenance starts from 01.10.2026 if previously initialized to a later default month (without touching owners/tenants/entries)
      if (!state.db.settings.startMonthManuallySet && (state.db.settings.startMonth || '') > '2026-10') {
        state.db.settings.startMonth = '2026-10';
        state.db.settings.openingDate = '2026-10-01';
        if (Array.isArray(state.db.rateHistory) && state.db.rateHistory.length) {
          const sorted = state.db.rateHistory.slice().sort((a, b) => a.effectiveFrom.localeCompare(b.effectiveFrom));
          if (sorted[0].effectiveFrom > '2026-10') sorted[0].effectiveFrom = '2026-10';
        }
        state.db.settings.startMonthManuallySet = true;
        await Storage.saveLocalData(state.db);
      }
    } else {
      // First load: try fetching published online data/db.json first; fallback to sample dataset
      try {
        const { data: remoteDb } = await Sync.fetchRemoteData(null);
        state.db = remoteDb;
        state.meta.lastSyncedAt = new Date().toISOString();
      } catch (_) {
        state.db = createSampleDatabase();
      }
      await Storage.saveLocalData(state.db);
      await Storage.saveMeta(state.meta);
    }

    // Wire topbar & sidebar static controls
    document.getElementById('adminToggleBtn').onclick = handleAdminToggle;
    document.getElementById('topbarExcelBtn').onclick = () => doExcelExport();
    document.getElementById('sidebarExcelBtn').onclick = () => doExcelExport();
    document.getElementById('syncPublishPill').onclick = publishOnline;

    window.addEventListener('online', () => {
      state.online = true;
      updateTopIndicators();
      toast('Back online!', 'success');
      if (state.meta.dirty) autoSaveToSheet(true);
      else refreshOnlineData(true);
    });
    window.addEventListener('offline', () => { state.online = false; updateTopIndicators(); toast('Offline mode active — changes save locally.', 'warn'); });

    // Register Service Worker for offline PWA
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }

    playEntrance();
    render();

    // Always auto-sync from Google Sheets when refreshed/loaded online
    if (navigator.onLine) {
      await refreshOnlineData(true);
    }

    // Also auto-sync when the user switches back to this tab after editing the Sheet
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible' && navigator.onLine) {
        refreshOnlineData(true);
      }
    });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
