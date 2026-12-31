/** @OnlyCurrentDoc */
/**
 * DB Apartments — Google Sheets Backend (Apps Script Web App)
 *
 * Scoped strictly to the single Google Sheet this script is bound to
 * via @OnlyCurrentDoc (no access to any other spreadsheets or Drive files).
 *
 * Sheet ID: 1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770
 * Sheet URL: https://docs.google.com/spreadsheets/d/1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770/edit?usp=sharing
 *
 * Deploy as Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 *
 * Endpoints:
 *   GET  ?action=ping  -> health check & metadata
 *   GET  ?action=get   -> full JSON ledger (reassembled from DBA_Store chunks)
 *   POST               -> saves JSON ledger into DBA_Store (chunked <= 45,000 chars/cell)
 *                         and refreshes human-readable tabs:
 *                         DBA_Meta, Flats, Collections, Expenses, Reimbursements, Heads, AdminHistory
 */

var STORE_TAB = 'DBA_Store';
var META_TAB = 'DBA_Meta';
var CHUNK_SIZE = 45000;

function getSpreadsheet_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('This script must be bound to your DB Apartments Google Sheet (Extensions -> Apps Script).');
  }
  return active;
}

function getOrCreateSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readStoredData_(ss) {
  var sheet = ss.getSheetByName(STORE_TAB);
  if (!sheet || sheet.getLastRow() < 2) {
    return null;
  }
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  values.sort(function (a, b) { return Number(a[0]) - Number(b[0]); });
  var raw = '';
  for (var i = 0; i < values.length; i++) {
    raw += String(values[i][1] || '');
  }
  if (!raw) return null;
  return JSON.parse(raw);
}

function writeStoredChunks_(ss, jsonStr, updatedAt) {
  var storeSheet = getOrCreateSheet_(ss, STORE_TAB);
  storeSheet.clearContents();

  var chunks = [];
  for (var i = 0; i < jsonStr.length; i += CHUNK_SIZE) {
    chunks.push([chunks.length, jsonStr.slice(i, i + CHUNK_SIZE)]);
  }
  var rows = [['chunkIndex', 'payload']].concat(chunks);
  storeSheet.getRange(1, 1, rows.length, 2).setValues(rows);

  var metaSheet = getOrCreateSheet_(ss, META_TAB);
  metaSheet.clearContents();
  metaSheet.getRange(1, 1, 4, 2).setValues([
    ['key', 'value'],
    ['updatedAt', updatedAt],
    ['chunks', chunks.length],
    ['sizeBytes', jsonStr.length]
  ]);

  return chunks.length;
}

function writeMirrorTabs_(ss, db) {
  // 0. Settings (includes Admin PIN hash so auth lives in Google Sheet only)
  var st = db.settings || {};
  var adm = st.admin || {};
  var settingsSheet = getOrCreateSheet_(ss, 'Settings');
  settingsSheet.clearContents();
  settingsSheet.getRange(1, 1, 14, 2).setValues([
    ['Key', 'Value'],
    ['apartmentName', st.apartmentName || 'DB Apartments'],
    ['address', st.address || ''],
    ['openingBalance', Number(st.openingBalance) || 0],
    ['openingDate', st.openingDate || '2026-10-01'],
    ['startMonth', st.startMonth || '2026-10'],
    ['defaultMonthlyAmount', Number(st.defaultMonthlyAmount) || 2500],
    ['adminName', adm.name || ''],
    ['adminFlatNo', adm.flatNo || 'F1'],
    ['adminPhone', adm.phone || ''],
    ['termStartDate', adm.termStartDate || ''],
    ['nextRotationDate', adm.nextRotationDate || ''],
    ['adminPinHash', adm.pinHash || ''],
    ['adminPinIsDefault', adm.pinIsDefault ? 'Yes' : 'No']
  ]);

  // 1. Flats
  var flatsSheet = getOrCreateSheet_(ss, 'Flats');
  flatsSheet.clearContents();
  var flatRows = [['Flat', 'Owner Name', 'Owner Phone', 'Occupied By', 'Tenant Name', 'Tenant Phone']];
  var flats = db.flats || [];
  for (var i = 0; i < flats.length; i++) {
    var f = flats[i];
    flatRows.push([
      f.flatNo || '',
      f.ownerName || '',
      f.ownerPhone || '',
      f.occupiedBy || 'Owner',
      f.tenantName || '',
      f.tenantPhone || ''
    ]);
  }
  flatsSheet.getRange(1, 1, flatRows.length, flatRows[0].length).setValues(flatRows);

  // Build head lookup
  var headMap = {};
  var heads = db.expenseHeads || [];
  for (var h = 0; h < heads.length; h++) {
    headMap[heads[h].id] = heads[h].name;
  }

  // 2. Collections
  var colSheet = getOrCreateSheet_(ss, 'Collections');
  colSheet.clearContents();
  var colRows = [['Receipt Date', 'Flat', 'Type', 'Month', 'Amount', 'Paid By', 'Mode', 'Reference', 'Remarks', 'CapEx ID']];
  var cols = db.collections || [];
  for (var c = 0; c < cols.length; c++) {
    var item = cols[c];
    colRows.push([
      item.receiptDate || '',
      item.flatNo || '',
      item.type || 'maintenance',
      item.month || '',
      Number(item.amount) || 0,
      item.paidBy || '',
      item.mode || '',
      item.reference || '',
      item.remarks || '',
      item.capexId || ''
    ]);
  }
  colSheet.getRange(1, 1, colRows.length, colRows[0].length).setValues(colRows);

  // 3. Expenses (bill photo base64 strings omitted from readable tab; stored in DBA_Store)
  var expSheet = getOrCreateSheet_(ss, 'Expenses');
  expSheet.clearContents();
  var expRows = [['Date', 'Head', 'Description', 'Vendor', 'Amount', 'Capital?', 'Paid By', 'Owner Flat', 'Mode', 'Reference', 'Bills Count', 'Remarks']];
  var exps = db.expenses || [];
  for (var e = 0; e < exps.length; e++) {
    var ex = exps[e];
    expRows.push([
      ex.date || '',
      headMap[ex.headId] || ex.headId || '',
      ex.description || '',
      ex.vendor || '',
      Number(ex.amount) || 0,
      ex.isCapital ? 'Yes' : 'No',
      ex.paidByType || 'Trustee',
      ex.paidByFlat || '',
      ex.mode || '',
      ex.reference || '',
      (ex.billImages && ex.billImages.length) ? ex.billImages.length : 0,
      ex.remarks || ''
    ]);
  }
  expSheet.getRange(1, 1, expRows.length, expRows[0].length).setValues(expRows);

  // 4. Reimbursements
  var reSheet = getOrCreateSheet_(ss, 'Reimbursements');
  reSheet.clearContents();
  var reRows = [['Date', 'To Flat', 'Amount', 'Mode', 'Reference', 'Expense ID', 'Remarks']];
  var reimbs = db.reimbursements || [];
  for (var r = 0; r < reimbs.length; r++) {
    var re = reimbs[r];
    reRows.push([
      re.date || '',
      re.toFlat || '',
      Number(re.amount) || 0,
      re.mode || '',
      re.reference || '',
      re.expenseId || '',
      re.remarks || ''
    ]);
  }
  reSheet.getRange(1, 1, reRows.length, reRows[0].length).setValues(reRows);

  // 5. Heads
  var headSheet = getOrCreateSheet_(ss, 'Heads');
  headSheet.clearContents();
  var headRows = [['ID', 'Name', 'Type', 'Color', 'Active']];
  for (var j = 0; j < heads.length; j++) {
    var hd = heads[j];
    headRows.push([hd.id || '', hd.name || '', hd.type || 'Maintenance', hd.color || '', hd.active === false ? 'No' : 'Yes']);
  }
  headSheet.getRange(1, 1, headRows.length, headRows[0].length).setValues(headRows);

  // 6. AdminHistory
  var admSheet = getOrCreateSheet_(ss, 'AdminHistory');
  admSheet.clearContents();
  var admRows = [['Name', 'Flat', 'Phone', 'Term Start', 'Term End', 'Handover Note']];
  var hist = db.adminHistory || [];
  for (var a = 0; a < hist.length; a++) {
    var ah = hist[a];
    admRows.push([ah.name || '', ah.flatNo || '', ah.phone || '', ah.termStartDate || '', ah.termEndDate || '', ah.handoffNote || '']);
  }
  admSheet.getRange(1, 1, admRows.length, admRows[0].length).setValues(admRows);
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).toLowerCase() : 'get';
    var ss = getSpreadsheet_();

    if (action === 'ping') {
      var metaSheet = ss.getSheetByName(META_TAB);
      var updatedAt = null;
      var chunks = 0;
      if (metaSheet && metaSheet.getLastRow() >= 2) {
        var metaVals = metaSheet.getRange(2, 1, metaSheet.getLastRow() - 1, 2).getValues();
        for (var i = 0; i < metaVals.length; i++) {
          if (metaVals[i][0] === 'updatedAt') updatedAt = metaVals[i][1];
          if (metaVals[i][0] === 'chunks') chunks = Number(metaVals[i][1]) || 0;
        }
      }
      return jsonResponse_({
        ok: true,
        sheetId: ss.getId(),
        sheetName: ss.getName(),
        hasData: chunks > 0,
        updatedAt: updatedAt,
        chunks: chunks
      });
    }

    var data = readStoredData_(ss);
    if (!data) {
      return jsonResponse_({
        ok: false,
        empty: true,
        error: 'No DB Apartments ledger data stored in this Google Sheet yet.'
      });
    }

    return jsonResponse_({
      ok: true,
      updatedAt: data.updatedAt || null,
      data: data
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var bodyText = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
    if (!bodyText) {
      return jsonResponse_({ ok: false, error: 'Empty request body.' });
    }

    var payload = JSON.parse(bodyText);
    var db = payload.data || payload;
    if (!db || !Array.isArray(db.flats) || !db.settings) {
      return jsonResponse_({ ok: false, error: 'Invalid DB Apartments data format (missing flats or settings).' });
    }

    var updatedAt = db.updatedAt || new Date().toISOString();
    db.updatedAt = updatedAt;

    var jsonStr = JSON.stringify(db);
    var ss = getSpreadsheet_();
    var chunkCount = writeStoredChunks_(ss, jsonStr, updatedAt);

    // Mirror human-readable tabs for anyone browsing the sheet directly
    try {
      writeMirrorTabs_(ss, db);
    } catch (mirrorErr) {
      // Non-fatal: primary JSON store succeeded
    }

    return jsonResponse_({
      ok: true,
      updatedAt: updatedAt,
      chunks: chunkCount,
      sizeBytes: jsonStr.length
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
