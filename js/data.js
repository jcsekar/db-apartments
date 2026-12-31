/* DB Apartments - Default Schema, Constants, Seed Data & Formatters */
(function (global) {
  'use strict';

  const APP_VERSION = '1.0.0';
  const FLAT_NOS = ['F1', 'F2', 'F3', 'S1', 'S2', 'S3', 'T1', 'T2'];
  const PAYMENT_MODES = ['UPI / GPay', 'Bank Transfer', 'Cash', 'Cheque'];
  const DEFAULT_REPO = 'jcsekar/db-apartments';
  const DEFAULT_BRANCH = 'main';
  const DEFAULT_DATA_PATH = 'data/db.json';
  const DEFAULT_SHEET_ID = '1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770';
  const DEFAULT_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770/edit?usp=sharing';
  const DEFAULT_SHEETS_WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbyKyB2A1zU4etEtYKSTcoIu8PMWNbhqncLFU82WzYBg_GLHsWn02bFf9n5W2iIVG31K/exec';

  // Synchronous lightweight SHA-256 fallback (for non-HTTPS local preview) + Web Crypto helper
  function simpleSaltHash(input) {
    const str = 'DBA_2026_SALT::' + String(input || '');
    let h1 = 0xdeadbeef ^ str.length;
    let h2 = 0x41c6ce57 ^ str.length;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 2654435761);
      h2 = Math.imul(h2 ^ ch, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return 'fh1_' + (h2 >>> 0).toString(16).padStart(8, '0') + (h1 >>> 0).toString(16).padStart(8, '0');
  }

  async function hashPin(pin) {
    const salted = 'DBA_2026_SALT::' + String(pin || '');
    if (global.crypto && global.crypto.subtle) {
      try {
        const buf = new TextEncoder().encode(salted);
        const digest = await global.crypto.subtle.digest('SHA-256', buf);
        return 'sha_' + Array.from(new Uint8Array(digest)).map((b) => b.toString(16).padStart(2, '0')).join('');
      } catch (e) {
        return simpleSaltHash(pin);
      }
    }
    return simpleSaltHash(pin);
  }

  async function verifyPin(pin, storedHash) {
    if (!storedHash) return false;
    if (storedHash.startsWith('sha_')) {
      const h = await hashPin(pin);
      return h === storedHash;
    }
    return simpleSaltHash(pin) === storedHash;
  }

  // Precomputed hash for default PIN "2026" (using Web Crypto SHA-256? Wait - verified dynamically via dual fallback!)
  const DEFAULT_PIN_FALLBACK_HASH = simpleSaltHash('2026');

  function uid(prefix) {
    return (prefix || 'id') + '_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
  }

  function todayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function currentMonthISO() {
    return todayISO().slice(0, 7);
  }

  function addMonths(ym, delta) {
    const [y, m] = ym.split('-').map(Number);
    const d = new Date(y, m - 1 + delta, 1);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  }

  function addDaysToISO(iso, days) {
    const [y, m, d] = iso.split('-').map(Number);
    const dt = new Date(y, m - 1, d + days);
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }

  function addMonthsToDate(iso, months) {
    const [y, m, d] = iso.split('-').map(Number);
    const dt = new Date(y, m - 1 + months, d);
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }

  function formatINR(num, decimals) {
    const n = Number(num) || 0;
    const abs = Math.abs(n);
    const opts = {
      minimumFractionDigits: decimals != null ? decimals : (Number.isInteger(Math.round(abs * 100) / 100) && Math.abs(abs - Math.round(abs)) < 0.005 ? 0 : 2),
      maximumFractionDigits: 2
    };
    return (n < -0.005 ? '-' : '') + '₹' + abs.toLocaleString('en-IN', opts);
  }

  function formatDate(iso) {
    if (!iso) return '—';
    const parts = iso.split('-');
    if (parts.length !== 3) return iso;
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${parts[2]} ${months[Number(parts[1]) - 1]} ${parts[0]}`;
  }

  function formatMonth(ym) {
    if (!ym) return '—';
    const [y, m] = ym.split('-');
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${months[Number(m) - 1]} ${y}`;
  }

  function formatMonthShort(ym) {
    if (!ym) return '—';
    const [y, m] = ym.split('-');
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${months[Number(m) - 1]} '${y.slice(2)}`;
  }

  function monthsBetween(startYm, endYm) {
    const result = [];
    if (!startYm || !endYm || startYm > endYm) return result;
    let cur = startYm;
    let guard = 0;
    while (cur <= endYm && guard < 120) {
      result.push(cur);
      cur = addMonths(cur, 1);
      guard++;
    }
    return result;
  }

  function daysBetween(isoA, isoB) {
    const [y1, m1, d1] = isoA.split('-').map(Number);
    const [y2, m2, d2] = isoB.split('-').map(Number);
    const t1 = Date.UTC(y1, m1 - 1, d1);
    const t2 = Date.UTC(y2, m2 - 1, d2);
    return Math.round((t2 - t1) / 86400000);
  }

  function defaultHeads() {
    return [
      { id: 'h_elec', name: 'Electricity (Common)', type: 'Maintenance', color: '#f59e0b', active: true },
      { id: 'h_water', name: 'Water & Tanker', type: 'Maintenance', color: '#0284c7', active: true },
      { id: 'h_sec', name: 'Security / Watchman', type: 'Maintenance', color: '#0f766e', active: true },
      { id: 'h_clean', name: 'Housekeeping & Cleaning', type: 'Maintenance', color: '#10b981', active: true },
      { id: 'h_lift', name: 'Lift Maintenance (AMC)', type: 'Maintenance', color: '#8b5cf6', active: true },
      { id: 'h_dg', name: 'Generator & Diesel', type: 'Maintenance', color: '#ea580c', active: true },
      { id: 'h_plumb', name: 'Plumbing & Electrical', type: 'Maintenance', color: '#06b6d4', active: true },
      { id: 'h_misc', name: 'General Repairs / Misc', type: 'Maintenance', color: '#64748b', active: true },
      { id: 'h_cap_paint', name: 'CapEx: Building Painting', type: 'Capital', color: '#4f46e5', active: true },
      { id: 'h_cap_motor', name: 'CapEx: Motor / Pump Upgrade', type: 'Capital', color: '#6366f1', active: true },
      { id: 'h_cap_cctv', name: 'CapEx: CCTV & Security System', type: 'Capital', color: '#7c3aed', active: true },
      { id: 'h_cap_other', name: 'CapEx: Major Civil / Asset', type: 'Capital', color: '#4338ca', active: true }
    ];
  }

  function defaultFlats() {
    return [
      { flatNo: 'F1', ownerName: 'Owner F1', ownerPhone: '', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'F2', ownerName: 'Owner F2', ownerPhone: '', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'F3', ownerName: 'Owner F3', ownerPhone: '', tenantName: 'Tenant F3', tenantPhone: '', occupiedBy: 'Tenant' },
      { flatNo: 'S1', ownerName: 'Owner S1', ownerPhone: '', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'S2', ownerName: 'Owner S2', ownerPhone: '', tenantName: 'Tenant S2', tenantPhone: '', occupiedBy: 'Tenant' },
      { flatNo: 'S3', ownerName: 'Owner S3', ownerPhone: '', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'T1', ownerName: 'Owner T1', ownerPhone: '', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'T2', ownerName: 'Owner T2', ownerPhone: '', tenantName: 'Tenant T2', tenantPhone: '', occupiedBy: 'Tenant' }
    ];
  }

  function createEmptyDatabase() {
    const startMonth = '2026-10';
    const openingDate = '2026-10-01';
    const today = todayISO();
    return {
      schemaVersion: 1,
      appVersion: APP_VERSION,
      updatedAt: new Date().toISOString(),
      isSampleData: false,
      settings: {
        apartmentName: 'DB Apartments',
        address: '',
        openingBalance: 0,
        openingDate: openingDate,
        startMonth: startMonth,
        defaultMonthlyAmount: 2500,
        currency: 'INR',
        admin: {
          name: 'Trustee (F1)',
          flatNo: 'F1',
          phone: '',
          termStartDate: openingDate,
          nextRotationDate: addMonthsToDate(openingDate, 6),
          rotationMonths: 6,
          pinHash: DEFAULT_PIN_FALLBACK_HASH,
          pinIsDefault: true
        },
        sync: {
          provider: 'gsheets-webapp',
          readOnly: false,
          sheetId: DEFAULT_SHEET_ID,
          sheetUrl: DEFAULT_SHEET_URL,
          appsScriptUrl: DEFAULT_SHEETS_WEBAPP_URL,
          repo: DEFAULT_REPO,
          branch: DEFAULT_BRANCH,
          dataPath: DEFAULT_DATA_PATH,
          enabled: true
        }
      },
      rateHistory: [
        { id: 'rate_init', amount: 2500, effectiveFrom: startMonth, note: 'Initial fixed monthly maintenance (from 01.10.2026)', updatedAt: new Date().toISOString() }
      ],
      flats: defaultFlats(),
      expenseHeads: defaultHeads(),
      collections: [],
      expenses: [],
      reimbursements: [],
      adminHistory: []
    };
  }

  function createSampleDatabase() {
    const cm = currentMonthISO();       // e.g. 2026-12
    const m1 = addMonths(cm, -2);       // 2026-10
    const m2 = addMonths(cm, -1);       // 2026-11
    const m3 = cm;                      // 2026-12
    const today = todayISO();
    const termStart = m1 + '-01';
    const nextRot = addMonthsToDate(termStart, 6);

    const db = createEmptyDatabase();
    db.isSampleData = true;
    db.settings.openingBalance = 18500;
    db.settings.openingDate = m1 + '-01';
    db.settings.startMonth = m1;
    db.settings.admin = {
      name: 'Rajesh Kumar',
      flatNo: 'F1',
      phone: '98400 11001',
      termStartDate: termStart,
      nextRotationDate: nextRot,
      rotationMonths: 6,
      pinHash: DEFAULT_PIN_FALLBACK_HASH,
      pinIsDefault: true
    };
    db.rateHistory = [
      { id: 'rate_init', amount: 2500, effectiveFrom: m1, note: 'Fixed monthly maintenance ₹2,500/-', updatedAt: m1 + '-01T09:00:00.000Z' }
    ];
    db.flats = [
      { flatNo: 'F1', ownerName: 'Rajesh Kumar', ownerPhone: '98400 11001', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'F2', ownerName: 'Suresh Babu', ownerPhone: '98400 11002', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'F3', ownerName: 'Meenakshi S.', ownerPhone: '98400 11003', tenantName: 'Karthik Rajan', tenantPhone: '98400 22003', occupiedBy: 'Tenant' },
      { flatNo: 'S1', ownerName: 'Vijay Anand', ownerPhone: '98400 11004', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'S2', ownerName: 'Priya Dharshini', ownerPhone: '98400 11005', tenantName: 'Arun Prakash', tenantPhone: '98400 22005', occupiedBy: 'Tenant' },
      { flatNo: 'S3', ownerName: 'Natarajan V.', ownerPhone: '98400 11006', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'T1', ownerName: 'Lakshmi Narayanan', ownerPhone: '98400 11007', tenantName: '', tenantPhone: '', occupiedBy: 'Owner' },
      { flatNo: 'T2', ownerName: 'Deepak Menon', ownerPhone: '98400 11008', tenantName: 'Sneha Iyer', tenantPhone: '98400 22008', occupiedBy: 'Tenant' }
    ];

    db.adminHistory = [
      {
        id: 'adm_prev_1',
        name: 'Vijay Anand',
        flatNo: 'S1',
        phone: '98400 11004',
        termStartDate: addMonthsToDate(termStart, -6),
        termEndDate: addDaysToISO(termStart, -1),
        handoffNote: 'Completed 6-month term; handed over ₹18,500 closing balance.'
      }
    ];

    // Month 1 collections (all 8 flats paid)
    const tenantFlats = new Set(['F3', 'S2', 'T2']);
    FLAT_NOS.forEach((f, idx) => {
      db.collections.push({
        id: `col_m1_${f}`,
        type: 'maintenance',
        flatNo: f,
        month: m1,
        amount: 2500,
        receiptDate: `${m1}-${String(3 + idx).padStart(2, '0')}`,
        paidBy: tenantFlats.has(f) ? 'Tenant' : 'Owner',
        mode: idx % 4 === 3 ? 'Cash' : (idx % 3 === 0 ? 'Bank Transfer' : 'UPI / GPay'),
        reference: idx % 4 === 3 ? `CASH-${m1.replace('-', '')}-${f}` : `UTR${m1.replace('-', '')}0${idx + 1}`,
        remarks: 'Sample monthly maintenance receipt',
        createdAt: `${m1}-${String(3 + idx).padStart(2, '0')}T10:00:00.000Z`
      });
    });

    // Month 2 collections (7 paid, T2 pending)
    FLAT_NOS.filter((f) => f !== 'T2').forEach((f, idx) => {
      db.collections.push({
        id: `col_m2_${f}`,
        type: 'maintenance',
        flatNo: f,
        month: m2,
        amount: 2500,
        receiptDate: `${m2}-${String(4 + idx).padStart(2, '0')}`,
        paidBy: tenantFlats.has(f) ? 'Tenant' : 'Owner',
        mode: idx === 5 ? 'Cash' : 'UPI / GPay',
        reference: idx === 5 ? `CASH-${m2.replace('-', '')}-${f}` : `UPI${m2.replace('-', '')}1${idx + 1}`,
        remarks: 'Sample monthly maintenance receipt',
        createdAt: `${m2}-${String(4 + idx).padStart(2, '0')}T11:30:00.000Z`
      });
    });

    // Current month collections (5 paid, S2/T1/T2 pending)
    ['F1', 'F2', 'F3', 'S1', 'S3'].forEach((f, idx) => {
      db.collections.push({
        id: `col_m3_${f}`,
        type: 'maintenance',
        flatNo: f,
        month: m3,
        amount: 2500,
        receiptDate: `${m3}-${String(Math.min(28, 2 + idx * 2)).padStart(2, '0')}`,
        paidBy: tenantFlats.has(f) ? 'Tenant' : 'Owner',
        mode: idx === 4 ? 'Bank Transfer' : 'UPI / GPay',
        reference: `UPI${m3.replace('-', '')}2${idx + 1}`,
        remarks: 'Sample monthly maintenance receipt',
        createdAt: `${m3}-${String(Math.min(28, 2 + idx * 2)).padStart(2, '0')}T09:45:00.000Z`
      });
    });

    // Capital expenditure paid by Owner F2 (₹32,000 -> ₹4,000 each across 8 owners; F2 auto-offset -> ₹28,000 reimbursable)
    const capexId = 'exp_cap_sample_1';
    db.expenses = [
      { id: 'exp_m1_1', date: `${m1}-06`, headId: 'h_sec', description: 'Watchman monthly salary', vendor: 'Ravi Security', amount: 8000, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'Bank Transfer', reference: 'SAL-M1', billImages: [], remarks: 'Sample entry', createdAt: `${m1}-06T12:00:00.000Z` },
      { id: 'exp_m1_2', date: `${m1}-11`, headId: 'h_elec', description: 'Common EB meter & lift power bill', vendor: 'TANGEDCO', amount: 3450, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'UPI / GPay', reference: 'EB-M1', billImages: [], remarks: 'Sample entry', createdAt: `${m1}-11T12:00:00.000Z` },
      { id: 'exp_m1_3', date: `${m1}-16`, headId: 'h_clean', description: 'Staircase & parking housekeeping', vendor: 'Malar Services', amount: 2500, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'Cash', reference: 'CLN-M1', billImages: [], remarks: 'Sample entry', createdAt: `${m1}-16T12:00:00.000Z` },
      { id: 'exp_m1_4', date: `${m1}-22`, headId: 'h_water', description: 'Metro water & 1 tanker load', vendor: 'Sri Murugan Water', amount: 1800, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'UPI / GPay', reference: 'WTR-M1', billImages: [], remarks: 'Sample entry', createdAt: `${m1}-22T12:00:00.000Z` },

      { id: 'exp_m2_1', date: `${m2}-05`, headId: 'h_sec', description: 'Watchman monthly salary', vendor: 'Ravi Security', amount: 8000, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'Bank Transfer', reference: 'SAL-M2', billImages: [], remarks: 'Sample entry', createdAt: `${m2}-05T12:00:00.000Z` },
      { id: 'exp_m2_2', date: `${m2}-10`, headId: 'h_elec', description: 'Common EB bill', vendor: 'TANGEDCO', amount: 3180, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'UPI / GPay', reference: 'EB-M2', billImages: [], remarks: 'Sample entry', createdAt: `${m2}-10T12:00:00.000Z` },
      { id: 'exp_m2_3', date: `${m2}-14`, headId: 'h_lift', description: 'Lift quarterly servicing & grease', vendor: 'Apex Elevators', amount: 3500, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'UPI / GPay', reference: 'LFT-M2', billImages: [], remarks: 'Sample entry', createdAt: `${m2}-14T12:00:00.000Z` },
      { id: 'exp_m2_4', date: `${m2}-18`, headId: 'h_clean', description: 'Housekeeping salary', vendor: 'Malar Services', amount: 2500, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'Cash', reference: 'CLN-M2', billImages: [], remarks: 'Sample entry', createdAt: `${m2}-18T12:00:00.000Z` },
      {
        id: capexId,
        date: `${m2}-20`,
        headId: 'h_cap_motor',
        description: 'New 2HP Borewell Submersible Motor & Starter (Owners Only)',
        vendor: 'Texmo Pumps Dealer',
        amount: 32000,
        isCapital: true,
        ownerFlats: FLAT_NOS.slice(),
        paidByType: 'Owner',
        paidByFlat: 'F2',
        offsetPayerShare: true,
        mode: 'Bank Transfer',
        reference: 'TXM-INV-442',
        billImages: [],
        remarks: 'Sample CapEx paid directly by Owner F2 (Suresh Babu). Divided equally across 8 owners (₹4,000 each).',
        createdAt: `${m2}-20T15:00:00.000Z`
      },

      { id: 'exp_m3_1', date: `${m3}-05`, headId: 'h_sec', description: 'Watchman monthly salary', vendor: 'Ravi Security', amount: 8000, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'Bank Transfer', reference: 'SAL-M3', billImages: [], remarks: 'Sample entry', createdAt: `${m3}-05T12:00:00.000Z` },
      { id: 'exp_m3_2', date: `${m3}-09`, headId: 'h_plumb', description: 'Overhead tank float valve replacement', vendor: 'Siva Plumbing', amount: 1450, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'Cash', reference: 'PLB-M3', billImages: [], remarks: 'Sample entry', createdAt: `${m3}-09T12:00:00.000Z` },
      { id: 'exp_m3_3', date: `${m3}-12`, headId: 'h_elec', description: 'Common area EB bill', vendor: 'TANGEDCO', amount: 3320, isCapital: false, paidByType: 'Trustee', paidByFlat: null, mode: 'UPI / GPay', reference: 'EB-M3', billImages: [], remarks: 'Sample entry', createdAt: `${m3}-12T12:00:00.000Z` }
    ];

    // 4 other owners already paid their ₹4,000 CapEx share (F1, F3, S1, S3); F2 is auto-offset; S2, T1, T2 pending!
    ['F1', 'F3', 'S1', 'S3'].forEach((f, idx) => {
      db.collections.push({
        id: `col_cap1_${f}`,
        type: 'capex',
        capexId,
        flatNo: f,
        month: m2,
        amount: 4000,
        receiptDate: `${m2}-${String(24 + idx).padStart(2, '0')}`,
        paidBy: 'Owner',
        mode: 'UPI / GPay',
        reference: `CAP1-${f}`,
        remarks: 'CapEx share for 2HP Borewell Motor',
        createdAt: `${m2}-${String(24 + idx).padStart(2, '0')}T14:00:00.000Z`
      });
    });

    // Partial reimbursement of ₹16,000 paid back to Owner F2 (₹12,000 still to reimburse!)
    db.reimbursements = [
      {
        id: 'reimb_sample_1',
        expenseId: capexId,
        toFlat: 'F2',
        amount: 16000,
        date: `${m3}-08`,
        mode: 'Bank Transfer',
        reference: 'REIMB-F2-01',
        billImages: [],
        remarks: 'Part 1 reimbursement for Borewell Motor out of ₹28,000 net payable.',
        createdAt: `${m3}-08T16:00:00.000Z`
      }
    ];

    db.updatedAt = today + 'T09:00:00.000Z';
    return db;
  }

  global.DBAData = {
    APP_VERSION,
    FLAT_NOS,
    PAYMENT_MODES,
    DEFAULT_REPO,
    DEFAULT_BRANCH,
    DEFAULT_DATA_PATH,
    DEFAULT_SHEET_ID,
    DEFAULT_SHEET_URL,
    DEFAULT_SHEETS_WEBAPP_URL,
    hashPin,
    verifyPin,
    uid,
    todayISO,
    currentMonthISO,
    addMonths,
    addDaysToISO,
    addMonthsToDate,
    formatINR,
    formatDate,
    formatMonth,
    formatMonthShort,
    monthsBetween,
    daysBetween,
    defaultHeads,
    defaultFlats,
    createEmptyDatabase,
    createSampleDatabase
  };
})(window);
