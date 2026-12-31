/* DB Apartments - Offline Multi-Sheet Excel (.xlsx) Export via SheetJS */
(function (global) {
  'use strict';

  const { formatDate, formatMonth, todayISO } = global.DBAData;
  const {
    computeTrusteeSummary,
    computeHeadwiseExpenses,
    computePeriodCollections,
    getHeadMap,
    getFlatMap
  } = global.DBACalc;

  function autoColWidths(aoa) {
    if (!aoa || !aoa.length) return [];
    const widths = [];
    aoa.forEach((row) => {
      row.forEach((cell, i) => {
        const len = String(cell == null ? '' : cell).length;
        widths[i] = Math.min(48, Math.max(widths[i] || 10, len + 3));
      });
    });
    return widths.map((w) => ({ wch: w }));
  }

  function addSheet(wb, name, aoa) {
    const ws = global.XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = autoColWidths(aoa);
    // Excel sheet name limit is 31 chars
    global.XLSX.utils.book_append_sheet(wb, ws, name.slice(0, 31));
  }

  function exportWorkbook(db, options) {
    if (!global.XLSX) {
      throw new Error('Excel library (SheetJS) not loaded. Please refresh the app.');
    }
    options = options || {};
    const fromDate = options.fromDate || '';
    const toDate = options.toDate || '';
    const periodLabel = options.periodLabel || (fromDate || toDate ? `${fromDate || 'Start'} to ${toDate || 'Today'}` : 'All Time');

    const summary = computeTrusteeSummary(db);
    const headMap = getHeadMap(db);
    const flatMap = getFlatMap(db);
    const cm = global.DBAData.currentMonthISO();
    const cmStart = `${cm}-01`;
    const [cy, cmo] = cm.split('-').map(Number);
    const cmEnd = `${cm}-${String(new Date(cy, cmo, 0).getDate()).padStart(2, '0')}`;
    const cmHeadwise = computeHeadwiseExpenses(db, cmStart, cmEnd, 'ALL');
    const periodHeadwise = computeHeadwiseExpenses(db, fromDate, toDate, 'ALL');
    const periodCols = computePeriodCollections(db, fromDate, toDate, 'ALL', 'ALL');
    const admin = db.settings?.admin || {};

    const wb = global.XLSX.utils.book_new();
    wb.Props = {
      Title: `${db.settings?.apartmentName || 'DB Apartments'} Ledger`,
      Author: admin.name || 'DB Apartments Trustee',
      CreatedDate: new Date()
    };

    // 1. Summary Sheet
    const summaryRows = [
      [db.settings?.apartmentName || 'DB Apartments', 'Financial Summary & Trustee Statement'],
      ['Export Generated', formatDate(todayISO())],
      ['Report Period Filter', periodLabel],
      ['Total Flats / Owners', `${summary.pendingSummary.ownerCount} Flats / ${summary.pendingSummary.ownerCount} Owners`],
      ['Tenant-Occupied Flats', summary.pendingSummary.tenantCount],
      ['Current Monthly Maintenance Rate (₹)', summary.currentRate],
      [],
      ['TRUSTEE BALANCE RECONCILIATION', 'Amount (₹)'],
      ['Opening Balance', summary.openingBalance],
      ['(+) Total Maintenance Collections', summary.maintCollections],
      ['(+) Total CapEx Share Collections (Owners Only)', summary.capexCollections],
      ['Total Collections Received', summary.totalCollections],
      ['(-) Expenses Paid by Trustee', summary.expensesPaidByTrustee],
      ['(-) Owner Reimbursements Paid', summary.totalReimbursementsPaid],
      ['AVAILABLE BALANCE WITH TRUSTEE', summary.trusteeBalance],
      [],
      ['OTHER KEY POSITIONS', 'Amount (₹)'],
      ['Expenses Paid Out-of-Pocket by Owners (CapEx)', summary.expensesPaidByOwners],
      ['Pending Owner Reimbursements Payable', summary.pendingReimbursements],
      ['Net Committed Balance (Trustee - Payable Reimb.)', summary.netCommittedBalance],
      ['Pending Monthly Maintenance (All Flats)', summary.pendingSummary.totalMaintPending],
      ['Pending CapEx Shares (Owners Only)', summary.pendingSummary.totalCapexPending],
      ['Total Pending Collections', summary.pendingSummary.totalPending],
      [],
      ['CURRENT ADMIN / TRUSTEE DETAILS', 'Value'],
      ['Name', admin.name || '—'],
      ['Flat No', admin.flatNo || '—'],
      ['Phone', admin.phone || '—'],
      ['Term Start Date', formatDate(admin.termStartDate)],
      ['Next Rotation Date (6 months)', formatDate(admin.nextRotationDate)]
    ];
    addSheet(wb, 'Summary', summaryRows);

    // 2. Flats & Owners Sheet
    const flatsRows = [
      ['Flat No', 'Owner Name', 'Owner Phone', 'Occupied By', 'Tenant Name', 'Tenant Phone', 'Maint. Due (₹)', 'Maint. Paid (₹)', 'Maint. Pending (₹)', 'CapEx Pending (₹)', 'Total Pending (₹)', 'Reimb. Receivable (₹)', 'Unpaid Months']
    ];
    summary.pendingSummary.flats.forEach((f) => {
      flatsRows.push([
        f.flatNo,
        f.ownerName,
        f.ownerPhone || '',
        f.occupiedBy,
        f.tenantName || '—',
        f.tenantPhone || '',
        f.maintDue,
        f.maintPaid,
        f.maintPending,
        f.capexPending,
        f.totalPending,
        f.reimbReceivable,
        f.unpaidMonths.map((m) => formatMonth(m.month)).join(', ') || 'None'
      ]);
    });
    addSheet(wb, 'Flats & Pending', flatsRows);

    // 3. Collections Sheet (Filtered Period)
    const colRows = [
      ['Date of Receipt', 'Flat No', 'Owner Name', 'Tenant Name', 'Type', 'For Month / CapEx', 'Paid By', 'Payment Mode', 'Reference / UTR', 'Amount (₹)', 'Remarks']
    ];
    periodCols.items.forEach((c) => {
      const capexItem = c.type === 'capex' ? (db.expenses || []).find((e) => e.id === c.capexId) : null;
      colRows.push([
        c.receiptDate || '',
        c.flatNo,
        c.ownerName,
        c.tenantName || '—',
        c.type === 'capex' ? 'CapEx Share (Owner)' : 'Monthly Maintenance',
        c.type === 'capex' ? (capexItem?.description || 'CapEx Share') : formatMonth(c.month),
        c.paidBy || 'Owner',
        c.mode || '',
        c.reference || '',
        Number(c.amount) || 0,
        c.remarks || ''
      ]);
    });
    colRows.push(['', '', '', '', '', '', '', '', 'TOTAL', periodCols.total, `${periodCols.count} receipts`]);
    addSheet(wb, 'Collections', colRows);

    // 4. Expenses Sheet (Filtered Period)
    const expRows = [
      ['Date', 'Expense Head', 'Type', 'Description', 'Vendor / Payee', 'Paid By', 'Owner Flat (if Out-of-Pocket)', 'Mode', 'Reference', 'Amount (₹)', 'Bill Image Attached', 'Remarks']
    ];
    periodHeadwise.expenses.forEach((e) => {
      const h = headMap[e.headId];
      expRows.push([
        e.date || '',
        h?.name || 'Uncategorized',
        e.isCapital ? 'Capital (Owners Only)' : 'Maintenance',
        e.description || '',
        e.vendor || '',
        e.paidByType === 'Owner' ? 'Owner (Reimbursable)' : 'Trustee Fund',
        e.paidByFlat || '',
        e.mode || '',
        e.reference || '',
        Number(e.amount) || 0,
        (e.billImages && e.billImages.length) ? `Yes (${e.billImages.length})` : 'No',
        e.remarks || ''
      ]);
    });
    expRows.push(['', '', '', '', '', '', '', '', 'TOTAL', periodHeadwise.grandTotal, '', `${periodHeadwise.count} bills`]);
    addSheet(wb, 'Expenses', expRows);

    // 5. Head-wise Summary Sheet (Current Month + Selected Period)
    const hwRows = [
      [`HEAD-WISE EXPENSES — CURRENT MONTH (${formatMonth(cm)})`],
      ['Expense Head', 'Type', 'Bills Count', 'Trustee Paid (₹)', 'Owner Paid (₹)', 'Total (₹)', '% Share']
    ];
    cmHeadwise.rows.forEach((r) => {
      hwRows.push([r.name, r.type, r.count, r.trusteePaid, r.ownerPaid, r.total, `${r.pct}%`]);
    });
    hwRows.push(['TOTAL (This Month)', '', cmHeadwise.count, '', '', cmHeadwise.grandTotal, '100%']);
    hwRows.push([]);
    hwRows.push([`HEAD-WISE EXPENSES — SPECIFIED PERIOD (${periodLabel})`]);
    hwRows.push(['Expense Head', 'Type', 'Bills Count', 'Trustee Paid (₹)', 'Owner Paid (₹)', 'Total (₹)', '% Share']);
    periodHeadwise.rows.forEach((r) => {
      hwRows.push([r.name, r.type, r.count, r.trusteePaid, r.ownerPaid, r.total, `${r.pct}%`]);
    });
    hwRows.push(['TOTAL (Selected Period)', '', periodHeadwise.count, '', '', periodHeadwise.grandTotal, '100%']);
    addSheet(wb, 'Head-wise Summary', hwRows);

    // 6. CapEx & Reimbursements Sheet
    const capRows = [
      ['Date', 'CapEx Description', 'Total Cost (₹)', 'Sharing Owners', 'Share / Owner (₹)', 'Paid By', 'Payer Share Offset?', 'Net Reimbursable (₹)', 'Reimbursed Paid (₹)', 'Reimb. Pending (₹)', 'Reimb. Status', 'Owners Collected (₹)', 'Owners Pending (₹)']
    ];
    summary.capexList.forEach((cd) => {
      capRows.push([
        cd.expense.date || '',
        cd.expense.description,
        cd.expense.amount,
        cd.participants.join(', '),
        cd.sharePerOwner,
        cd.isOwnerPaid ? `Owner ${cd.payerFlat} (${cd.payerName})` : 'Trustee Fund',
        cd.isOwnerPaid ? (cd.offsetPayer ? 'Yes' : 'No') : 'N/A',
        cd.reimbursableAmount,
        cd.reimbursedTotal,
        cd.reimbursementPending,
        cd.reimbursementStatus,
        cd.totalCollectedFromOwners,
        cd.totalPendingFromOwners
      ]);
    });
    capRows.push([]);
    capRows.push(['OWNER REIMBURSEMENT PAYOUT LOG']);
    capRows.push(['Payout Date', 'To Owner Flat', 'Owner Name', 'CapEx Item', 'Mode', 'Reference', 'Amount (₹)', 'Remarks']);
    (db.reimbursements || []).forEach((r) => {
      const exp = (db.expenses || []).find((e) => e.id === r.expenseId);
      capRows.push([
        r.date || '',
        r.toFlat,
        flatMap[r.toFlat]?.ownerName || r.toFlat,
        exp?.description || 'CapEx',
        r.mode || '',
        r.reference || '',
        Number(r.amount) || 0,
        r.remarks || ''
      ]);
    });
    addSheet(wb, 'CapEx & Reimbursements', capRows);

    // 7. Pending Dues Matrix
    const matrixHeader = ['Flat No', 'Owner', 'Tenant', 'Occupied By'];
    summary.pendingSummary.months.forEach((m) => matrixHeader.push(formatMonth(m) + ' (Paid/Due)'));
    matrixHeader.push('Total Maint. Pending (₹)');
    const matrixRows = [matrixHeader];
    summary.pendingSummary.flats.forEach((f) => {
      const row = [f.flatNo, f.ownerName, f.tenantName || '—', f.occupiedBy];
      f.monthRows.forEach((mr) => {
        row.push(mr.status === 'Paid' ? `Paid ₹${mr.paid}` : mr.status === 'Partial' ? `Partial ₹${mr.paid}/₹${mr.due}` : `DUE ₹${mr.pending}`);
      });
      row.push(f.maintPending);
      matrixRows.push(row);
    });
    addSheet(wb, 'Pending Matrix', matrixRows);

    // 8. Admin / Trustee History
    const admRows = [
      ['Role', 'Name', 'Flat No', 'Phone', 'Term Start', 'Term End / Next Rotation', 'Notes'],
      ['CURRENT ADMIN / TRUSTEE', admin.name || '', admin.flatNo || '', admin.phone || '', admin.termStartDate || '', admin.nextRotationDate || '', `Rotation cycle: every ${admin.rotationMonths || 6} months`]
    ];
    (db.adminHistory || []).forEach((h) => {
      admRows.push(['Former Admin', h.name || '', h.flatNo || '', h.phone || '', h.termStartDate || '', h.termEndDate || '', h.handoffNote || '']);
    });
    addSheet(wb, 'Admin History', admRows);

    const safeTag = (fromDate || toDate) ? `_${fromDate || 'start'}_to_${toDate || 'now'}` : `_${todayISO()}`;
    const filename = `DB_Apartments_Ledger${safeTag}.xlsx`;
    global.XLSX.writeFile(wb, filename);
    return filename;
  }

  // Exports a ready-to-import .xlsx template matching the exact Google Sheets tabs
  // read directly by js/sync.js (zero Apps Script required).
  function exportSheetTemplate(db) {
    if (!global.XLSX) {
      throw new Error('Excel library (SheetJS) not loaded. Please refresh the app.');
    }
    const wb = global.XLSX.utils.book_new();
    const st = db.settings || {};
    const adm = st.admin || {};
    const headMap = getHeadMap(db);

    addSheet(wb, 'Settings', [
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
      ['termStartDate', adm.termStartDate || '2026-10-01'],
      ['nextRotationDate', adm.nextRotationDate || '2027-04-01'],
      ['adminPinHash', adm.pinHash || ''],
      ['adminPinIsDefault', adm.pinIsDefault ? 'Yes' : 'No']
    ]);

    const flatRows = [['Flat', 'Owner Name', 'Owner Phone', 'Occupied By', 'Tenant Name', 'Tenant Phone']];
    (db.flats || []).forEach((f) => {
      flatRows.push([f.flatNo || '', f.ownerName || '', f.ownerPhone || '', f.occupiedBy || 'Owner', f.tenantName || '', f.tenantPhone || '']);
    });
    addSheet(wb, 'Flats', flatRows);

    const headRows = [['ID', 'Name', 'Type', 'Color', 'Active']];
    (db.expenseHeads || []).forEach((h) => {
      headRows.push([h.id || '', h.name || '', h.type || 'Maintenance', h.color || '#0f766e', h.active === false ? 'No' : 'Yes']);
    });
    addSheet(wb, 'Heads', headRows);

    const colRows = [['Receipt Date', 'Flat', 'Type', 'Month', 'Amount', 'Paid By', 'Mode', 'Reference', 'Remarks', 'CapEx ID']];
    (db.collections || []).forEach((c) => {
      colRows.push([c.receiptDate || '', c.flatNo || '', c.type || 'maintenance', c.month || '', Number(c.amount) || 0, c.paidBy || '', c.mode || '', c.reference || '', c.remarks || '', c.capexId || '']);
    });
    addSheet(wb, 'Collections', colRows);

    const expRows = [['ID', 'Date', 'Head', 'Description', 'Vendor', 'Amount', 'Capital?', 'Paid By', 'Owner Flat', 'Mode', 'Reference', 'Bill URL', 'Remarks']];
    (db.expenses || []).forEach((e) => {
      expRows.push([e.id || '', e.date || '', headMap[e.headId]?.name || e.headId || '', e.description || '', e.vendor || '', Number(e.amount) || 0, e.isCapital ? 'Yes' : 'No', e.paidByType || 'Trustee', e.paidByFlat || '', e.mode || '', e.reference || '', '', e.remarks || '']);
    });
    addSheet(wb, 'Expenses', expRows);

    const reimbRows = [['Date', 'To Flat', 'Amount', 'Mode', 'Reference', 'Expense ID', 'Remarks']];
    (db.reimbursements || []).forEach((r) => {
      reimbRows.push([r.date || '', r.toFlat || '', Number(r.amount) || 0, r.mode || '', r.reference || '', r.expenseId || '', r.remarks || '']);
    });
    addSheet(wb, 'Reimbursements', reimbRows);

    const admRows = [['Name', 'Flat', 'Phone', 'Term Start', 'Term End', 'Handover Note']];
    (db.adminHistory || []).forEach((a) => {
      admRows.push([a.name || '', a.flatNo || '', a.phone || '', a.termStartDate || '', a.termEndDate || '', a.handoffNote || '']);
    });
    addSheet(wb, 'AdminHistory', admRows);

    const filename = `DB-Apartments-Google-Sheet-Template-${todayISO()}.xlsx`;
    global.XLSX.writeFile(wb, filename);
    return filename;
  }

  global.DBAExcel = { exportWorkbook, exportSheetTemplate };
})(window);
