/* DB Apartments - Two-Way Google Sheets Sync (Apps Script Web App + Public Sheet Fallback) */
(function (global) {
  'use strict';

  const {
    DEFAULT_REPO,
    DEFAULT_BRANCH,
    DEFAULT_DATA_PATH,
    DEFAULT_SHEET_ID,
    DEFAULT_SHEET_URL,
    DEFAULT_SHEETS_WEBAPP_URL,
    createEmptyDatabase,
    defaultHeads,
    defaultFlats,
    addMonthsToDate,
    uid
  } = global.DBAData;

  const HEAD_COLORS = ['#0f766e', '#0284c7', '#4f46e5', '#7c3aed', '#10b981', '#f59e0b', '#ea580c', '#dc2626', '#06b6d4', '#64748b', '#db2777', '#4338ca'];

  function extractSheetId(input) {
    const str = String(input || '').trim();
    if (!str) return DEFAULT_SHEET_ID;
    const m = str.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    return m ? m[1] : str;
  }

  function getConfig(db) {
    const s = db?.settings?.sync || {};
    const localWebAppUrl = (global.DBAStorage && global.DBAStorage.getSheetsWebAppUrl)
      ? global.DBAStorage.getSheetsWebAppUrl()
      : '';
    const sheetId = extractSheetId(s.sheetId || s.sheetUrl || DEFAULT_SHEET_ID);
    const sheetUrl = (s.sheetUrl || '').trim() || `https://docs.google.com/spreadsheets/d/${sheetId}/edit?usp=sharing`;
    const appsScriptUrl = (localWebAppUrl || s.appsScriptUrl || DEFAULT_SHEETS_WEBAPP_URL || '').trim();
    return {
      provider: appsScriptUrl ? 'gsheets-webapp' : 'gsheets-readonly',
      readOnly: !appsScriptUrl,
      sheetId,
      sheetUrl,
      appsScriptUrl,
      repo: (s.repo || DEFAULT_REPO).trim(),
      branch: (s.branch || DEFAULT_BRANCH).trim(),
      dataPath: (s.dataPath || DEFAULT_DATA_PATH).trim().replace(/^\/+/, ''),
      enabled: s.enabled !== false
    };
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
    const clean = String(appsScriptUrl || DEFAULT_SHEETS_WEBAPP_URL || '').trim();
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

  async function publishToSheets(db) {
    if (!navigator.onLine) {
      throw new Error('You are currently offline. Changes are saved locally and will sync when back online.');
    }
    const cfg = getConfig(db);
    if (!cfg.appsScriptUrl) {
      throw new Error('Missing Google Apps Script Web App URL.');
    }

    const updatedAt = db.updatedAt || new Date().toISOString();
    const payload = {
      ...db,
      updatedAt,
      settings: {
        ...db.settings,
        sync: {
          ...(db.settings?.sync || {}),
          provider: 'gsheets-webapp',
          readOnly: false,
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
      throw new Error(`Data payload is ${sizeMB.toFixed(1)} MB — please remove or compress older bill photos before saving.`);
    }

    const res = await fetch(cfg.appsScriptUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: 'save', updatedAt, data: payload }),
      redirect: 'follow'
    });

    if (!res.ok) {
      throw new Error(`Google Sheets save failed (${res.status}).`);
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

  function isValidDbObject(json) {
    return !!(json && Array.isArray(json.flats) && json.settings);
  }

  /* -------------------- Gviz Table Parsing Helpers -------------------- */

  function normKey(s) {
    return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  }

  function parseNumber(val) {
    if (typeof val === 'number' && Number.isFinite(val)) return val;
    const cleaned = String(val == null ? '' : val).replace(/[₹$,\s]/g, '');
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  }

  function parseBool(val) {
    const s = String(val == null ? '' : val).trim().toLowerCase();
    return s === 'yes' || s === 'y' || s === 'true' || s === '1' || s === 'capital' || s === 'capex';
  }

  function parseISODate(rawVal, formattedVal) {
    // gviz Date(year, monthIndex, day)
    const str = String(rawVal == null ? '' : rawVal).trim();
    const gvizMatch = str.match(/^Date\((\d{4}),\s*(\d{1,2}),\s*(\d{1,2})/);
    if (gvizMatch) {
      const y = gvizMatch[1];
      const m = String(Number(gvizMatch[2]) + 1).padStart(2, '0');
      const d = String(Number(gvizMatch[3])).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
    const candidates = [str, String(formattedVal == null ? '' : formattedVal).trim()];
    for (const c of candidates) {
      if (!c) continue;
      // Already YYYY-MM-DD
      const iso = c.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (iso) {
        return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`;
      }
      // DD/MM/YYYY or DD-MM-YYYY
      const dmy = c.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
      if (dmy) {
        return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
      }
      // DD Mon YYYY
      const dMonY = c.match(/^(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})$/);
      if (dMonY) {
        const dt = new Date(`${dMonY[2]} ${dMonY[1]}, ${dMonY[3]}`);
        if (!Number.isNaN(dt.getTime())) {
          return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
        }
      }
    }
    return '';
  }

  function parseMonthISO(rawVal, formattedVal, fallbackDate) {
    const str = String(rawVal == null ? '' : rawVal).trim();
    const gvizMatch = str.match(/^Date\((\d{4}),\s*(\d{1,2})/);
    if (gvizMatch) {
      return `${gvizMatch[1]}-${String(Number(gvizMatch[2]) + 1).padStart(2, '0')}`;
    }
    const candidates = [str, String(formattedVal == null ? '' : formattedVal).trim()];
    for (const c of candidates) {
      if (!c) continue;
      const ym = c.match(/^(\d{4})-(\d{1,2})/);
      if (ym) return `${ym[1]}-${ym[2].padStart(2, '0')}`;
      // Mon YYYY (e.g., "Dec 2026" or "December 2026")
      const monY = c.match(/^([A-Za-z]{3,})[\s\-']+('?\d{2,4})$/);
      if (monY) {
        const yr = monY[2].replace("'", '');
        const fullYr = yr.length === 2 ? '20' + yr : yr;
        const dt = new Date(`${monY[1]} 1, ${fullYr}`);
        if (!Number.isNaN(dt.getTime())) {
          return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}`;
        }
      }
      // MM/YYYY or MM-YYYY
      const mmy = c.match(/^(\d{1,2})[\/\-](\d{4})$/);
      if (mmy) return `${mmy[2]}-${mmy[1].padStart(2, '0')}`;
    }
    if (fallbackDate && fallbackDate.length >= 7) return fallbackDate.slice(0, 7);
    return '';
  }

  function cellText(cell) {
    if (!cell) return '';
    if (cell.f != null && String(cell.f).trim() !== '') return String(cell.f).trim();
    if (cell.v != null) return String(cell.v).trim();
    return '';
  }

  // Fetches one named tab via Google Visualization API (no auth, no Apps Script).
  // Returns { headers: string[], rows: Array<Record<string, { v, f, text }>> } or null if unavailable.
  async function fetchGvizTab(sheetId, tabName) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(sheetId)}/gviz/tq?tqx=out:json&headers=1&sheet=${encodeURIComponent(tabName)}&t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) return null;
    const text = await res.text();
    const start = text.indexOf('{');
    const end = text.lastIndexOf('}');
    if (start === -1 || end === -1) return null;
    const parsed = JSON.parse(text.slice(start, end + 1));
    if (parsed.status === 'error' || !parsed.table) return null;

    const cols = parsed.table.cols || [];
    let rawRows = parsed.table.rows || [];
    let headers = cols.map((c) => normKey(c.label));

    // If all column labels are empty, treat first data row as header row
    if (headers.every((h) => !h) && rawRows.length > 0) {
      headers = (rawRows[0].c || []).map((cell) => normKey(cellText(cell)));
      rawRows = rawRows.slice(1);
    }

    const rows = rawRows
      .map((r) => {
        const obj = {};
        let hasAny = false;
        (r.c || []).forEach((cell, i) => {
          const key = headers[i];
          if (!key) return;
          const v = cell ? cell.v : null;
          const f = cell ? cell.f : null;
          const txt = cellText(cell);
          if (txt !== '') hasAny = true;
          obj[key] = { v, f, text: txt };
        });
        return hasAny ? obj : null;
      })
      .filter(Boolean);

    return { headers, rows };
  }

  function hasCols(headers, groups) {
    return groups.every((alts) => alts.some((a) => headers.includes(a)));
  }

  function pick(row, keys) {
    for (const k of keys) {
      if (row[k] && row[k].text !== '') return row[k];
    }
    return { v: '', f: '', text: '' };
  }

  // Reads all human-readable tabs from the public Google Sheet and builds a DB Apartments object.
  async function fetchFromPublicSheetTabs(sheetId, sheetUrl) {
    const [settingsTab, flatsTab, headsTab, colsTab, expsTab, reimbsTab, admTab] = await Promise.all([
      fetchGvizTab(sheetId, 'Settings'),
      fetchGvizTab(sheetId, 'Flats'),
      fetchGvizTab(sheetId, 'Heads'),
      fetchGvizTab(sheetId, 'Collections'),
      fetchGvizTab(sheetId, 'Expenses'),
      fetchGvizTab(sheetId, 'Reimbursements'),
      fetchGvizTab(sheetId, 'AdminHistory')
    ]);

    // Guard against gviz silently returning the first sheet for missing tab names
    const validSettings = settingsTab && hasCols(settingsTab.headers, [['key'], ['value']]);
    const validFlats = flatsTab && hasCols(flatsTab.headers, [['flat', 'flatno'], ['ownername', 'owner']]);
    const validHeads = headsTab && hasCols(headsTab.headers, [['name', 'headname'], ['type']]);
    const validCols = colsTab && hasCols(colsTab.headers, [['receiptdate', 'date'], ['flat', 'flatno'], ['amount']]);
    const validExps = expsTab && hasCols(expsTab.headers, [['date'], ['amount'], ['description', 'head']]);
    const validReimbs = reimbsTab && hasCols(reimbsTab.headers, [['date'], ['toflat', 'flat'], ['amount']]);
    const validAdm = admTab && hasCols(admTab.headers, [['name'], ['flat', 'flatno']]);

    const matchedCount = [validSettings, validFlats, validHeads, validCols, validExps, validReimbs, validAdm].filter(Boolean).length;
    if (matchedCount === 0) {
      throw new Error('Google Sheet does not have DB Apartments tabs yet (Flats, Collections, Expenses, etc.). Download the Sheet Template (.xlsx) in Settings and import it into Google Sheets.');
    }

    const db = createEmptyDatabase();
    db.isSampleData = false;
    db.updatedAt = new Date().toISOString();
    db.settings.sync = {
      provider: 'gsheets-readonly',
      readOnly: true,
      sheetId,
      sheetUrl,
      enabled: true
    };

    // 1. Settings
    if (validSettings && settingsTab.rows.length) {
      const kv = {};
      settingsTab.rows.forEach((r) => {
        const k = normKey(pick(r, ['key']).text);
        const v = pick(r, ['value']);
        if (k) kv[k] = v;
      });
      if (kv.apartmentname?.text) db.settings.apartmentName = kv.apartmentname.text;
      if (kv.address?.text) db.settings.address = kv.address.text;
      if (kv.openingbalance?.text) db.settings.openingBalance = parseNumber(kv.openingbalance.v ?? kv.openingbalance.text);
      if (kv.openingdate?.text) {
        const d = parseISODate(kv.openingdate.v, kv.openingdate.f);
        if (d) db.settings.openingDate = d;
      }
      if (kv.startmonth?.text) {
        const m = parseMonthISO(kv.startmonth.v, kv.startmonth.f, db.settings.openingDate);
        if (m) db.settings.startMonth = m;
        db.settings.startMonthManuallySet = true;
      }
      if (kv.defaultmonthlyamount?.text) {
        const rate = parseNumber(kv.defaultmonthlyamount.v ?? kv.defaultmonthlyamount.text);
        if (rate > 0) {
          db.settings.defaultMonthlyAmount = rate;
          db.rateHistory = [{
            id: 'rate_init',
            amount: rate,
            effectiveFrom: db.settings.startMonth || '2026-10',
            note: 'Loaded from Google Sheet',
            updatedAt: db.updatedAt
          }];
        }
      }
      if (kv.adminname?.text) db.settings.admin.name = kv.adminname.text;
      if (kv.adminflatno?.text) db.settings.admin.flatNo = kv.adminflatno.text;
      if (kv.adminphone?.text) db.settings.admin.phone = kv.adminphone.text;
      if (kv.adminPinHash?.text || kv.adminpinhash?.text) {
        db.settings.admin.pinHash = (kv.adminPinHash?.text || kv.adminpinhash?.text).trim();
      }
      if (kv.adminpinisdefault?.text) {
        db.settings.admin.pinIsDefault = parseBool(kv.adminpinisdefault.text);
      }
      if (kv.termstartdate?.text) {
        const d = parseISODate(kv.termstartdate.v, kv.termstartdate.f);
        if (d) db.settings.admin.termStartDate = d;
      }
      if (kv.nextrotationdate?.text) {
        const d = parseISODate(kv.nextrotationdate.v, kv.nextrotationdate.f);
        if (d) db.settings.admin.nextRotationDate = d;
      } else if (db.settings.admin.termStartDate) {
        db.settings.admin.nextRotationDate = addMonthsToDate(db.settings.admin.termStartDate, 6);
      }
    }

    // 2. Flats
    if (validFlats && flatsTab.rows.length) {
      db.flats = flatsTab.rows.map((r) => {
        const flatNo = pick(r, ['flat', 'flatno']).text.toUpperCase();
        const occRaw = pick(r, ['occupiedby', 'occupancy']).text;
        const tenantName = pick(r, ['tenantname', 'tenant']).text;
        const occupiedBy = occRaw
          ? (occRaw.toLowerCase().includes('tenant') ? 'Tenant' : 'Owner')
          : (tenantName ? 'Tenant' : 'Owner');
        return {
          flatNo,
          ownerName: pick(r, ['ownername', 'owner']).text || `Owner ${flatNo}`,
          ownerPhone: pick(r, ['ownerphone', 'phone']).text,
          occupiedBy,
          tenantName,
          tenantPhone: pick(r, ['tenantphone']).text
        };
      }).filter((f) => f.flatNo);
      if (!db.flats.length) db.flats = defaultFlats();
    }

    // 3. Heads
    if (validHeads && headsTab.rows.length) {
      db.expenseHeads = headsTab.rows.map((r, i) => {
        const name = pick(r, ['name', 'headname']).text;
        if (!name) return null;
        const typeRaw = pick(r, ['type']).text.toLowerCase();
        const activeRaw = pick(r, ['active']).text.toLowerCase();
        return {
          id: pick(r, ['id']).text || `h_gs_${normKey(name) || i}`,
          name,
          type: typeRaw.includes('cap') ? 'Capital' : 'Maintenance',
          color: pick(r, ['color']).text || HEAD_COLORS[i % HEAD_COLORS.length],
          active: activeRaw ? !(activeRaw === 'no' || activeRaw === 'false' || activeRaw === '0') : true
        };
      }).filter(Boolean);
      if (!db.expenseHeads.length) db.expenseHeads = defaultHeads();
    }

    // Helper: resolve head name/id to headId (auto-create if new head typed in sheet)
    const resolveHeadId = (rawHead, isCap) => {
      const label = String(rawHead || '').trim();
      if (!label) return db.expenseHeads[0]?.id || 'h_misc';
      const n = normKey(label);
      let found = db.expenseHeads.find((h) => normKey(h.id) === n || normKey(h.name) === n);
      if (!found) {
        found = {
          id: `h_gs_${n || uid('x')}`,
          name: label,
          type: isCap ? 'Capital' : 'Maintenance',
          color: HEAD_COLORS[db.expenseHeads.length % HEAD_COLORS.length],
          active: true
        };
        db.expenseHeads.push(found);
      }
      return found.id;
    };

    // 4. Expenses
    const expenseList = [];
    if (validExps && expsTab.rows.length) {
      expsTab.rows.forEach((r, i) => {
        const amtCell = pick(r, ['amount']);
        const amount = parseNumber(amtCell.v ?? amtCell.text);
        const dateCell = pick(r, ['date']);
        const date = parseISODate(dateCell.v, dateCell.f);
        const desc = pick(r, ['description', 'details', 'particulars']).text;
        if (!amount && !desc) return;
        const capRaw = pick(r, ['capital', 'iscapital', 'capex']).text;
        const isCapital = parseBool(capRaw);
        const headRaw = pick(r, ['head', 'headname', 'headid', 'category']).text;
        const paidByFlat = pick(r, ['ownerflat', 'paidbyflat']).text.toUpperCase();
        const paidByRaw = pick(r, ['paidby', 'paidbytype']).text;
        const paidByType = (paidByRaw.toLowerCase().includes('owner') || paidByFlat) ? 'Owner' : 'Trustee';
        const billUrl = pick(r, ['billurl', 'bill', 'receipturl', 'imageurl']).text;
        const id = pick(r, ['id', 'expenseid']).text || `exp_gs_${i + 1}`;
        expenseList.push({
          id,
          date: date || db.settings.openingDate,
          headId: resolveHeadId(headRaw, isCapital),
          description: desc || headRaw || 'Expense',
          vendor: pick(r, ['vendor']).text,
          amount,
          isCapital,
          ownerFlats: isCapital ? db.flats.map((f) => f.flatNo) : undefined,
          paidByType,
          paidByFlat: paidByType === 'Owner' ? (paidByFlat || null) : null,
          offsetPayerShare: isCapital && paidByType === 'Owner',
          mode: pick(r, ['mode', 'paymentmode']).text || 'UPI / GPay',
          reference: pick(r, ['reference', 'ref']).text,
          billImages: billUrl && /^https?:\/\//i.test(billUrl)
            ? [{ id: `bill_gs_${i + 1}`, name: 'Bill Receipt', dataUrl: billUrl, size: 0, uploadedAt: db.updatedAt }]
            : [],
          remarks: pick(r, ['remarks', 'notes']).text,
          createdAt: db.updatedAt
        });
      });
    }
    db.expenses = expenseList;

    // 5. Collections
    const colList = [];
    if (validCols && colsTab.rows.length) {
      colsTab.rows.forEach((r, i) => {
        const amtCell = pick(r, ['amount']);
        const amount = parseNumber(amtCell.v ?? amtCell.text);
        const flatNo = pick(r, ['flat', 'flatno']).text.toUpperCase();
        if (!flatNo && !amount) return;
        const dateCell = pick(r, ['receiptdate', 'date']);
        const receiptDate = parseISODate(dateCell.v, dateCell.f) || db.settings.openingDate;
        const monthCell = pick(r, ['month', 'period']);
        const month = parseMonthISO(monthCell.v, monthCell.f, receiptDate);
        const typeRaw = pick(r, ['type']).text.toLowerCase();
        const isCapex = typeRaw.includes('cap');
        colList.push({
          id: pick(r, ['id']).text || `col_gs_${i + 1}`,
          type: isCapex ? 'capex' : 'maintenance',
          capexId: isCapex ? (pick(r, ['capexid', 'expenseid']).text || '') : undefined,
          flatNo,
          month,
          amount,
          receiptDate,
          paidBy: pick(r, ['paidby']).text || (isCapex ? 'Owner' : ''),
          mode: pick(r, ['mode', 'paymentmode']).text || 'UPI / GPay',
          reference: pick(r, ['reference', 'ref']).text,
          remarks: pick(r, ['remarks', 'notes']).text,
          createdAt: db.updatedAt
        });
      });
    }
    db.collections = colList;

    // 6. Reimbursements
    if (validReimbs && reimbsTab.rows.length) {
      db.reimbursements = reimbsTab.rows.map((r, i) => {
        const amtCell = pick(r, ['amount']);
        const amount = parseNumber(amtCell.v ?? amtCell.text);
        const toFlat = pick(r, ['toflat', 'flat', 'flatno']).text.toUpperCase();
        if (!toFlat && !amount) return null;
        const dateCell = pick(r, ['date']);
        return {
          id: pick(r, ['id']).text || `reimb_gs_${i + 1}`,
          expenseId: pick(r, ['expenseid', 'capexid']).text || '',
          toFlat,
          amount,
          date: parseISODate(dateCell.v, dateCell.f) || db.settings.openingDate,
          mode: pick(r, ['mode', 'paymentmode']).text || 'Bank Transfer',
          reference: pick(r, ['reference', 'ref']).text,
          billImages: [],
          remarks: pick(r, ['remarks', 'notes']).text,
          createdAt: db.updatedAt
        };
      }).filter(Boolean);
    }

    // 7. AdminHistory
    if (validAdm && admTab.rows.length) {
      db.adminHistory = admTab.rows.map((r, i) => {
        const name = pick(r, ['name']).text;
        if (!name) return null;
        const startCell = pick(r, ['termstart', 'termstartdate']);
        const endCell = pick(r, ['termend', 'termenddate']);
        return {
          id: `adm_gs_${i + 1}`,
          name,
          flatNo: pick(r, ['flat', 'flatno']).text.toUpperCase(),
          phone: pick(r, ['phone']).text,
          termStartDate: parseISODate(startCell.v, startCell.f),
          termEndDate: parseISODate(endCell.v, endCell.f),
          handoffNote: pick(r, ['handovernote', 'handoffnote', 'note', 'remarks']).text
        };
      }).filter(Boolean);
    }

    return db;
  }

  // Fallback: direct read of chunked DBA_Store tab if present
  async function fetchFromSheetsGviz(sheetId) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(sheetId)}/gviz/tq?tqx=out:json&sheet=DBA_Store&t=${Date.now()}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`Google Sheet read failed (${res.status}).`);
    const text = await res.text();
    const start = text.indexOf('{');
    const end = text.lastIndexOf('}');
    if (start === -1 || end === -1) throw new Error('Unexpected response from Google Sheets.');
    const parsed = JSON.parse(text.slice(start, end + 1));
    if (parsed.status === 'error') throw new Error('DBA_Store tab not found.');
    const rows = parsed?.table?.rows || [];
    const chunks = rows
      .map((r) => ({ idx: Number(r.c?.[0]?.v), val: r.c?.[1]?.v != null ? String(r.c[1].v) : '' }))
      .filter((c) => Number.isFinite(c.idx) && c.val)
      .sort((a, b) => a.idx - b.idx);
    const raw = chunks.map((c) => c.val).join('');
    if (!raw) throw new Error('DBA_Store tab is empty.');
    const db = JSON.parse(raw);
    if (!isValidDbObject(db)) throw new Error('Invalid DB Apartments data in DBA_Store.');
    return db;
  }

  // Public online fetch priority:
  // 1. Google Apps Script Web App (full JSON including compressed bill photos)
  // 2. Human-readable tabs directly from the Google Sheet via gviz/tq
  // 3. Fallback to chunked DBA_Store tab (if present)
  // 4. Fallback to bundled ./data/db.json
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
        const data = await fetchFromPublicSheetTabs(cfg.sheetId, cfg.sheetUrl);
        return { data, source: 'gsheets-tabs' };
      } catch (err) {
        lastErr = err;
      }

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
    fetchFromAppsScript,
    publishToSheets,
    fetchFromPublicSheetTabs,
    fetchFromSheetsGviz,
    fetchRemoteData,
    downloadJsonBackup,
    parseBackupFile
  };
})(window);
