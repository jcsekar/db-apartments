/* DB Apartments - Online Sync (GitHub Repo Live JSON) & Backup/Restore */
(function (global) {
  'use strict';

  const { DEFAULT_REPO, DEFAULT_BRANCH, DEFAULT_DATA_PATH } = global.DBAData;

  function getConfig(db) {
    const s = db?.settings?.sync || {};
    return {
      repo: (s.repo || DEFAULT_REPO).trim(),
      branch: (s.branch || DEFAULT_BRANCH).trim(),
      dataPath: (s.dataPath || DEFAULT_DATA_PATH).trim().replace(/^\/+/, ''),
      enabled: s.enabled !== false
    };
  }

  function utf8ToBase64(str) {
    const bytes = new TextEncoder().encode(str);
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function base64ToUtf8(b64) {
    const clean = String(b64 || '').replace(/\s+/g, '');
    const bin = atob(clean);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return new TextDecoder().decode(bytes);
  }

  // Public online fetch: tries local ./data/db.json first (same GitHub Pages origin, fast & reliable),
  // AND raw.githubusercontent.com with cache-busting so residents get near-instant updates after Admin publishes!
  async function fetchRemoteData(db) {
    const cfg = getConfig(db);
    const ts = Date.now();
    const candidates = [];

    if (cfg.repo && cfg.enabled) {
      candidates.push({
        source: 'github-raw',
        url: `https://raw.githubusercontent.com/${cfg.repo}/${cfg.branch}/${cfg.dataPath}?t=${ts}`
      });
    }
    candidates.push({
      source: 'local-pages',
      url: `./${cfg.dataPath}?t=${ts}`
    });

    let lastErr = null;
    for (const c of candidates) {
      try {
        const res = await fetch(c.url, { cache: 'no-store' });
        if (!res.ok) continue;
        const json = await res.json();
        if (json && Array.isArray(json.flats) && json.settings) {
          return { data: json, source: c.source };
        }
      } catch (err) {
        lastErr = err;
      }
    }
    throw lastErr || new Error('Could not reach online shared data.');
  }

  // Admin-only: Publish current database (including compressed bill images) straight to GitHub repo
  async function publishToGitHub(db, commitMessage) {
    const token = global.DBAStorage.getSyncToken();
    if (!token) {
      throw new Error('Add your GitHub Fine-Grained Token in Settings → Online Sync to publish directly.');
    }
    if (!navigator.onLine) {
      throw new Error('You are currently offline. Changes are saved locally — publish once back online.');
    }
    const cfg = getConfig(db);
    const apiUrl = `https://api.github.com/repos/${cfg.repo}/contents/${cfg.dataPath}`;
    const headers = {
      'Accept': 'application/vnd.github+json',
      'Authorization': `Bearer ${token}`,
      'X-GitHub-Api-Version': '2022-11-28'
    };

    // Fetch existing SHA (if file already exists)
    let sha = undefined;
    try {
      const getRes = await fetch(`${apiUrl}?ref=${encodeURIComponent(cfg.branch)}&t=${Date.now()}`, { headers });
      if (getRes.ok) {
        const existing = await getRes.json();
        sha = existing.sha;
      } else if (getRes.status === 401 || getRes.status === 403) {
        throw new Error('GitHub token unauthorized or lacks Contents Read/Write permission.');
      }
    } catch (e) {
      if (String(e.message).includes('unauthorized')) throw e;
    }

    const payload = {
      ...db,
      updatedAt: new Date().toISOString()
    };
    const jsonStr = JSON.stringify(payload, null, 2);
    const sizeMB = jsonStr.length / (1024 * 1024);
    if (sizeMB > 20) {
      throw new Error(`Data file is ${sizeMB.toFixed(1)} MB — please compress/remove older bill images before publishing.`);
    }

    const body = {
      message: commitMessage || `Update DB Apartments ledger (${new Date().toISOString().slice(0, 16).replace('T', ' ')})`,
      content: utf8ToBase64(jsonStr),
      branch: cfg.branch
    };
    if (sha) body.sha = sha;

    const putRes = await fetch(apiUrl, {
      method: 'PUT',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify(body)
    });

    if (!putRes.ok) {
      let msg = `GitHub publish failed (${putRes.status})`;
      try {
        const errJson = await putRes.json();
        if (errJson.message) msg = errJson.message;
      } catch (_) {}
      throw new Error(msg);
    }

    const result = await putRes.json();
    return {
      updatedData: payload,
      sha: result.content?.sha || null,
      commitUrl: result.commit?.html_url || null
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
          if (!parsed || !Array.isArray(parsed.flats) || !parsed.settings) {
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
    getConfig,
    fetchRemoteData,
    publishToGitHub,
    downloadJsonBackup,
    parseBackupFile
  };
})(window);
