/* DB Apartments - Online Sync (Google Sheets + Local Fallback) & Backup/Restore */
(function (global) {
  'use strict';

  const {
    DEFAULT_REPO,
    DEFAULT_BRANCH,
    DEFAULT_DATA_PATH,
    DEFAULT_SHEET_ID,
    DEFAULT_SHEET_URL,
    DEFAULT_SHEETS_WEBAPP_URL
  } = global.DBAData;

  function extractSheetId(input) {
    const str = String(input || '').trim();
    if (!str) return DEFAULT_SHEET_ID;
    const m = str.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    return m ? m[1] : str;
  }

  function getConfig(db) {
    const s = db?.settings?.sync || {};
    const localWebAppUrl = global.DBAStorage.getSheetsWebAppUrl ? global.DBAStorage.getSheetsWebAppUrl() : '';
    const sheetId = extractSheetId(s.sheetId || s.sheetUrl || DEFAULT_SHEET_ID);
    const sheetUrl = (s.sheetUrl || '').trim() || `https://docs.google.com/spreadsheets/d/${sheetId}/edit?usp=sharing`;
    const appsScriptUrl = (localWebAppUrl || s.appsScriptUrl || DEFAULT_SHEETS_WEBAPP_URL || '').trim();
    return {
      provider: s.provider || 'gsheets',
      sheetId,
      sheetUrl,
      appsScriptUrl,
      repo: (s.repo || DEFAULT_REPO).trim(),
      branch: (s.branch || DEFAULT_BRANCH).trim(),
      dataPath: (s.dataPath || DEFAULT_DATA_PATH).trim().replace(/^\/+/, ''),
      enabled: s.enabled !== false
    };
  }

  function isValidDbObject(json) {
    return !!(json && Array.isArray(json.flats) && json.settings);
  }

  // Direct unauthenticated read from a public Google Sheet's DBA_Store tab using Google Visualization API
  async function fetchFromSheetsGviz(sheetId) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(sheetId)}/gviz/tq?tqx=out:json&sheet=DBA_Store&t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) {
      throw new Error(`Google Sheet read failed (${res.status}).`);
    }
    const text = await res.text();
    const start = text.indexOf('{');
    const end = text.lastIndexOf('}');
    if (start === -1 || end === -1) {
      throw new Error('Unexpected response from Google Sheets.');
    }
    const parsed = JSON.parse(text.slice(start, end + 1));
    if (parsed.status === 'error') {
      const msg = (parsed.errors && parsed.errors[0] && parsed.errors[0].detailed_message) || 'Sheet tab DBA_Store not found yet.';
      throw new Error(msg);
    }
    const rows = parsed?.table?.rows || [];
    if (!rows.length) {
      throw new Error('No ledger data stored in the Google Sheet yet.');
    }
    const chunks = rows
      .map((r) => ({
        idx: Number(r.c?.[0]?.v),
        val: r.c?.[1]?.v != null ? String(r.c[1].v) : ''
      }))
      .filter((c) => Number.isFinite(c.idx) && c.val)
      .sort((a, b) => a.idx - b.idx);

    const raw = chunks.map((c) => c.val).join('');
    if (!raw) {
      throw new Error('DBA_Store tab is empty.');
    }
    const db = JSON.parse(raw);
    if (!isValidDbObject(db)) {
      throw new Error('Data in Google Sheet is not a valid DB Apartments ledger.');
    }
    return db;
  }

  async function fetchFromAppsScript(appsScriptUrl) {
    const sep = appsScriptUrl.includes('?') ? '&' : '?';
    const url = `${appsScriptUrl}${sep}action=get&t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store', redirect: 'follow' });
    if (!res.ok) {
      throw new Error(`Apps Script read failed (${res.status}).`);
    }
    const json = await res.json();
    if (!json || !json.ok) {
      throw new Error((json && json.error) || 'No data returned from Google Sheet.');
    }
    const db = json.data;
    if (!isValidDbObject(db)) {
      throw new Error('Invalid DB Apartments data returned from Apps Script.');
    }
    return db;
  }

  async function pingSheets(appsScriptUrl) {
    const clean = String(appsScriptUrl || '').trim();
    if (!clean) {
      throw new Error('Enter your deployed Google Apps Script Web App URL first.');
    }
    const sep = clean.includes('?') ? '&' : '?';
    const url = `${clean}${sep}action=ping&t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store', redirect: 'follow' });
    if (!res.ok) {
      throw new Error(`Apps Script ping failed (${res.status}). Check deployment access is set to "Anyone".`);
    }
    const json = await res.json();
    if (!json || !json.ok) {
      throw new Error((json && json.error) || 'Apps Script returned an error.');
    }
    return json;
  }

  // Public online fetch priority:
  // 1. Google Apps Script Web App URL (if configured)
  // 2. Direct unauthenticated Google Sheet read via gviz/tq (public sheet)
  // 3. Fallback to bundled ./data/db.json
  async function fetchRemoteData(db) {
    const cfg = getConfig(db);
    let lastErr = null;

    if (cfg.enabled && cfg.appsScriptUrl) {
      try {
        const data = await fetchFromAppsScript(cfg.appsScriptUrl);
        return { data, source: 'gsheets-webapp' };
      } catch (err) {
        lastErr = err;
      }
    }

    if (cfg.enabled && cfg.sheetId) {
      try {
        const data = await fetchFromSheetsGviz(cfg.sheetId);
        return { data, source: 'gsheets-public' };
      } catch (err) {
        lastErr = err;
      }
    }

    try {
      const res = await fetch(`./${cfg.dataPath}?t=${Date.now()}`, { cache: 'no-store' });
      if (res.ok) {
        const json = await res.json();
        if (isValidDbObject(json)) {
          return { data: json, source: 'local-pages' };
        }
      }
    } catch (err) {
      lastErr = err;
    }

    throw lastErr || new Error('Could not reach online shared data.');
  }

  // Save/publish full ledger (including compressed bill photos) to Google Sheet via Apps Script Web App
  async function publishToSheets(db) {
    if (!navigator.onLine) {
      throw new Error('You are currently offline. Changes are saved locally — publish once back online.');
    }
    const cfg = getConfig(db);
    if (!cfg.appsScriptUrl) {
      throw new Error('Paste your Google Apps Script Web App URL in Settings → Google Sheets Sync to save directly to the sheet.');
    }

    const updatedAt = new Date().toISOString();
    const payload = {
      ...db,
      updatedAt,
      settings: {
        ...db.settings,
        sync: {
          ...(db.settings?.sync || {}),
          provider: 'gsheets',
          sheetId: cfg.sheetId,
          sheetUrl: cfg.sheetUrl,
          appsScriptUrl: cfg.appsScriptUrl,
          enabled: true
        }
      }
    };

    const jsonStr = JSON.stringify(payload);
    const sizeMB = jsonStr.length / (1024 * 1024);
    if (sizeMB > 8) {
      throw new Error(`Data payload is ${sizeMB.toFixed(1)} MB — please remove or compress older bill photos before saving to Google Sheets.`);
    }

    // Use text/plain to avoid CORS preflight on Google Apps Script Web Apps
    const res = await fetch(cfg.appsScriptUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: 'save', updatedAt, data: payload }),
      redirect: 'follow'
    });

    if (!res.ok) {
      throw new Error(`Google Sheets save failed (${res.status}). Check that Web App access is set to "Anyone".`);
    }

    let json;
    try {
      json = await res.json();
    } catch (_) {
      throw new Error('Unexpected non-JSON response from Apps Script Web App.');
    }

    if (!json || !json.ok) {
      throw new Error((json && json.error) || 'Failed to save ledger to Google Sheet.');
    }

    return {
      updatedData: payload,
      updatedAt: json.updatedAt || updatedAt,
      chunks: json.chunks || 0,
      sizeBytes: json.sizeBytes || jsonStr.length
    };
  }

  function downloadJsonBackup(db, filename) {
    const json = JSON.stringify(db, null, 2);
    const blob = new Blob([json], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename || `db-apartments-backup-${global.DBAData.todayISO()}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function parseBackupFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Failed to read backup file.'));
      reader.onload = () => {
        try {
          const parsed = JSON.parse(reader.result);
          if (!isValidDbObject(parsed)) {
            reject(new Error('Invalid DB Apartments backup JSON format.'));
            return;
          }
          resolve(parsed);
        } catch (e) {
          reject(new Error('File is not valid JSON.'));
        }
      };
      reader.readAsText(file);
    });
  }

  global.DBASync = {
    extractSheetId,
    getConfig,
    pingSheets,
    fetchFromSheetsGviz,
    fetchRemoteData,
    publishToSheets,
    downloadJsonBackup,
    parseBackupFile
  };
})(window);
