/* DB Apartments - UI Helpers, SVG Icons, Modals, Lightbox & Toasts */
(function (global) {
  'use strict';

  function esc(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  const ICONS = {
    home: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m3 9 9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg>',
    wallet: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M19 7V4a1 1 0 0 0-1-1H5a2 2 0 0 0 0 4h15a1 1 0 0 1 1 1v4h-3a2 2 0 0 0 0 4h3a1 1 0 0 0 1-1v-2a1 1 0 0 0-1-1"/><path d="M3 5v14a2 2 0 0 0 2 2h15a1 1 0 0 0 1-1v-4"/></svg>',
    receipt: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2v20l2-1 2 1 2-1 2 1 2-1 2 1 2-1 2 1V2l-2 1-2-1-2 1-2-1-2 1-2-1-2 1Z"/><path d="M8 7h8"/><path d="M8 11h8"/><path d="M8 15h5"/></svg>',
    capex: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2 2 7l10 5 10-5-10-5Z"/><path d="m2 17 10 5 10-5"/><path d="m2 12 10 5 10-5"/></svg>',
    alert: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>',
    chart: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>',
    building: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="2" width="16" height="20" rx="2"/><path d="M9 22v-4h6v4"/><path d="M8 6h.01M16 6h.01M12 6h.01M12 10h.01M12 14h.01M16 10h.01M16 14h.01M8 10h.01M8 14h.01"/></svg>',
    settings: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9c.26.604.852.997 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>',
    plus: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>',
    edit: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>',
    trash: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>',
    download: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>',
    upload: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>',
    camera: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/></svg>',
    lock: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>',
    unlock: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/></svg>',
    sync: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 4 23 10 17 10"/><polyline points="1 20 1 14 7 14"/><path d="M3.51 9a9 9 0 0 1 14.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0 0 20.49 15"/></svg>',
    copy: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>',
    close: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>',
    more: '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><circle cx="5" cy="12" r="2"/><circle cx="12" cy="12" r="2"/><circle cx="19" cy="12" r="2"/></svg>',
    shield: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/></svg>'
  };

  function toast(message, type, ms) {
    const root = document.getElementById('toastContainer');
    if (!root) return;
    const el = document.createElement('div');
    el.className = 'toast ' + (type || 'info');
    el.textContent = message;
    root.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.25s';
      setTimeout(() => el.remove(), 260);
    }, ms || 3200);
  }

  let activeEscHandler = null;
  let focusBeforeModal = null;

  // While a dialog is open, the page behind it cannot be tabbed into or clicked
  function setPageInert(on) {
    document.querySelectorAll('.app-shell, #bottomNav').forEach((node) => { node.inert = on; });
  }

  function closeModal() {
    const root = document.getElementById('modalRoot');
    if (root) root.innerHTML = '';
    activeEscHandler = null;
    document.body.style.overflow = '';
    setPageInert(false);
    if (focusBeforeModal && focusBeforeModal.isConnected) focusBeforeModal.focus({ preventScroll: true });
    focusBeforeModal = null;
  }

  function closeLightbox() {
    const root = document.getElementById('lightboxRoot');
    if (root) root.innerHTML = '';
  }

  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    const lbRoot = document.getElementById('lightboxRoot');
    if (lbRoot && lbRoot.innerHTML.trim() !== '') {
      closeLightbox();
      e.preventDefault();
      return;
    }
    const modalRoot = document.getElementById('modalRoot');
    if (modalRoot && modalRoot.innerHTML.trim() !== '') {
      if (typeof activeEscHandler === 'function') activeEscHandler();
      else closeModal();
      e.preventDefault();
    }
  });

  function openModal({ title, bodyHTML, footerHTML, large, onMount }) {
    const root = document.getElementById('modalRoot');
    if (!root) return;
    if (!focusBeforeModal) focusBeforeModal = document.activeElement;
    root.innerHTML = `
      <div class="modal-backdrop" id="activeModalBackdrop">
        <div class="modal-dialog ${large ? 'modal-lg' : ''}" role="dialog" aria-modal="true" tabindex="-1" aria-label="${esc(title)}">
          <div class="modal-header">
            <h2 class="modal-title">${esc(title)}</h2>
            <button type="button" class="btn btn-ghost btn-icon" id="modalCloseBtn" aria-label="Close">${ICONS.close}</button>
          </div>
          <div class="modal-body" id="modalBody">${bodyHTML}</div>
          ${footerHTML ? `<div class="modal-footer">${footerHTML}</div>` : ''}
        </div>
      </div>
    `;
    document.body.style.overflow = 'hidden';
    setPageInert(true);
    const closeBtn = document.getElementById('modalCloseBtn');
    const backdrop = document.getElementById('activeModalBackdrop');
    if (closeBtn) closeBtn.addEventListener('click', closeModal);
    if (backdrop) backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) closeModal();
    });
    if (typeof onMount === 'function') onMount(root);
    const dialog = root.querySelector('.modal-dialog');
    if (dialog && !dialog.contains(document.activeElement)) dialog.focus({ preventScroll: true });
  }

  function confirmModal(title, message, confirmLabel, danger) {
    return new Promise((resolve) => {
      let resolved = false;
      const done = (val) => {
        if (resolved) return;
        resolved = true;
        closeModal();
        resolve(val);
      };
      openModal({
        title,
        bodyHTML: `<p style="margin:0;color:var(--ink-2);">${esc(message)}</p>`,
        footerHTML: `
          <button type="button" class="btn" id="cfmCancel">Cancel</button>
          <button type="button" class="btn ${danger ? 'btn-danger' : 'btn-primary'}" id="cfmOk">${esc(confirmLabel || 'Confirm')}</button>
        `,
        onMount: () => {
          activeEscHandler = () => done(false);
          document.getElementById('cfmCancel').onclick = () => done(false);
          document.getElementById('cfmOk').onclick = () => done(true);
          document.getElementById('modalCloseBtn').onclick = () => done(false);
          const backdrop = document.getElementById('activeModalBackdrop');
          if (backdrop) backdrop.addEventListener('click', (e) => {
            if (e.target === backdrop) done(false);
          });
        }
      });
    });
  }

  function openLightbox(images, startIndex, caption) {
    const list = (images || []).filter((x) => x && x.dataUrl);
    if (!list.length) return;
    let idx = Math.max(0, Math.min(startIndex || 0, list.length - 1));
    const root = document.getElementById('lightboxRoot');

    function render() {
      const cur = list[idx];
      root.innerHTML = `
        <div class="lightbox" id="lbBackdrop">
          <div class="lightbox-bar">
            <div style="min-width:0;">
              <div class="fw-700" style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(caption || cur.name || 'Bill Image')}</div>
              <div class="xs" style="color:#cbd5e1;">${idx + 1} of ${list.length} ${cur.size ? '• ' + Math.round(cur.size / 1024) + ' KB' : ''}</div>
            </div>
            <div style="display:flex;gap:8px;align-items:center;">
              ${list.length > 1 ? `<button class="btn btn-sm" type="button" id="lbPrev">← Prev</button><button class="btn btn-sm" type="button" id="lbNext">Next →</button>` : ''}
              <a class="btn btn-sm btn-primary" href="${cur.dataUrl}" download="${esc(cur.name || 'bill.jpg')}">Download</a>
              <button class="btn btn-sm" type="button" id="lbClose">Close</button>
            </div>
          </div>
          <div class="lightbox-stage">
            <img src="${cur.dataUrl}" alt="${esc(cur.name || 'Bill Receipt')}" />
          </div>
        </div>
      `;
      document.getElementById('lbClose').onclick = () => { root.innerHTML = ''; };
      document.getElementById('lbBackdrop').onclick = (e) => {
        if (e.target.id === 'lbBackdrop') root.innerHTML = '';
      };
      if (list.length > 1) {
        document.getElementById('lbPrev').onclick = () => { idx = (idx - 1 + list.length) % list.length; render(); };
        document.getElementById('lbNext').onclick = () => { idx = (idx + 1) % list.length; render(); };
      }
    }
    render();
  }

  function formatKB(bytes) {
    if (!bytes) return '';
    return bytes < 1024 * 1024 ? `${Math.round(bytes / 1024)} KB` : `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }

  global.DBAUI = {
    esc,
    ICONS,
    toast,
    openModal,
    closeModal,
    confirmModal,
    openLightbox,
    formatKB
  };
})(window);
