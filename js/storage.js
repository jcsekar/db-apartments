/* DB Apartments - Offline Storage (IndexedDB with localStorage fallback) */
(function (global) {
  'use strict';

  const DB_NAME = 'db_apartments_store_v1';
  const STORE_NAME = 'kv';
  const STATE_KEY = 'app_data';
  const META_KEY = 'local_meta';

  function openIDB() {
    return new Promise((resolve, reject) => {
      if (!global.indexedDB) {
        reject(new Error('IndexedDB unavailable'));
        return;
      }
      const req = global.indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error('IndexedDB open failed'));
    });
  }

  async function idbGet(key) {
    try {
      const db = await openIDB();
      return await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const req = tx.objectStore(STORE_NAME).get(key);
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    } catch (e) {
      try {
        const raw = localStorage.getItem(DB_NAME + ':' + key);
        return raw ? JSON.parse(raw) : undefined;
      } catch (_) {
        return undefined;
      }
    }
  }

  async function idbSet(key, value) {
    try {
      const db = await openIDB();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        const req = tx.objectStore(STORE_NAME).put(value, key);
        req.onsuccess = () => resolve();
        req.onerror = () => reject(req.error);
      });
      return true;
    } catch (e) {
      try {
        localStorage.setItem(DB_NAME + ':' + key, JSON.stringify(value));
        return true;
      } catch (_) {
        return false;
      }
    }
  }

  async function loadLocalData() {
    return await idbGet(STATE_KEY);
  }

  async function saveLocalData(data) {
    return await idbSet(STATE_KEY, data);
  }

  async function loadMeta() {
    return (await idbGet(META_KEY)) || {
      dirty: false,
      lastPublishedAt: null,
      lastSyncedAt: null,
      remoteSha: null
    };
  }

  async function saveMeta(meta) {
    return await idbSet(META_KEY, meta);
  }

  // Device-local Google Apps Script Web App URL (for unauthenticated read/write to Google Sheet)
  function getSheetsWebAppUrl() {
    try { return localStorage.getItem('dba_gsheets_webapp_url') || ''; } catch (_) { return ''; }
  }

  function setSheetsWebAppUrl(url) {
    try {
      const clean = String(url || '').trim();
      if (clean) localStorage.setItem('dba_gsheets_webapp_url', clean);
      else localStorage.removeItem('dba_gsheets_webapp_url');
    } catch (_) {}
  }

  // Device-local Admin GitHub token (legacy optional fallback; never committed)
  function getSyncToken() {
    try { return localStorage.getItem('dba_gh_token') || ''; } catch (_) { return ''; }
  }

  function setSyncToken(token) {
    try {
      if (token) localStorage.setItem('dba_gh_token', token.trim());
      else localStorage.removeItem('dba_gh_token');
    } catch (_) {}
  }

  // Client-side image compression for offline & GitHub-friendly bill photos
  function compressImageFile(file, maxWidth, quality) {
    maxWidth = maxWidth || 1200;
    quality = quality || 0.72;
    return new Promise((resolve, reject) => {
      if (!file || !file.type.startsWith('image/')) {
        reject(new Error('Please select a valid image file (JPG, PNG, WebP).'));
        return;
      }
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Could not read image file.'));
      reader.onload = (ev) => {
        const img = new Image();
        img.onerror = () => reject(new Error('Invalid image data.'));
        img.onload = () => {
          let w = img.width;
          let h = img.height;
          if (w > maxWidth) {
            h = Math.round((h * maxWidth) / w);
            w = maxWidth;
          }
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', quality);
          const approxBytes = Math.round((dataUrl.length * 3) / 4);
          resolve({
            id: global.DBAData.uid('bill'),
            name: (file.name || 'bill.jpg').replace(/\.[^.]+$/, '') + '.jpg',
            dataUrl,
            size: approxBytes,
            uploadedAt: new Date().toISOString()
          });
        };
        img.src = ev.target.result;
      };
      reader.readAsDataURL(file);
    });
  }

  global.DBAStorage = {
    loadLocalData,
    saveLocalData,
    loadMeta,
    saveMeta,
    getSheetsWebAppUrl,
    setSheetsWebAppUrl,
    getSyncToken,
    setSyncToken,
    compressImageFile
  };
})(window);
