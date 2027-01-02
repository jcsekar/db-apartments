/* DB Apartments - Financial Calculation Engine (Pure & Reconciled) */
(function (global) {
  'use strict';

  const { FLAT_NOS, currentMonthISO, monthsBetween, todayISO, daysBetween } = global.DBAData;

  function round2(n) {
    return Math.round((Number(n) || 0) * 100) / 100;
  }

  // A share or month with less than this left to pay counts as paid
  const SMALL_DUE_LIMIT = 10;

  function pendingAfter(due, settled) {
    const left = round2(due - settled);
    return left < SMALL_DUE_LIMIT ? 0 : left;
  }

  function getRateForMonth(db, ym) {
    const history = (db.rateHistory || []).slice().sort((a, b) => a.effectiveFrom.localeCompare(b.effectiveFrom));
    let rate = Number(db.settings?.defaultMonthlyAmount) || 2500;
    for (const r of history) {
      if (r.effectiveFrom <= ym) rate = Number(r.amount) || rate;
    }
    return rate;
  }

  function getCurrentRate(db) {
    return getRateForMonth(db, currentMonthISO());
  }

  function getFlatMap(db) {
    const map = {};
    (db.flats || []).forEach((f) => { map[f.flatNo] = f; });
    return map;
  }

  function getHeadMap(db) {
    const map = {};
    (db.expenseHeads || []).forEach((h) => { map[h.id] = h; });
    return map;
  }

  function isCashMode(mode) {
    return String(mode || '').toLowerCase().includes('cash');
  }

  // Normalize owner out-of-pocket payments (supports 1, 2, 3+ paying owners; backward compatible)
  function getOwnerPayments(exp) {
    if (!exp || exp.paidByType !== 'Owner') return [];
    if (Array.isArray(exp.ownerPayments) && exp.ownerPayments.length > 0) {
      const merged = {};
      exp.ownerPayments.forEach((p) => {
        const flatNo = String(p?.flatNo || '').trim();
        const amt = round2(p?.amount || 0);
        if (!flatNo || !(amt > 0)) return;
        merged[flatNo] = round2((merged[flatNo] || 0) + amt);
      });
      const list = Object.entries(merged).map(([flatNo, amount]) => ({ flatNo, amount }));
      if (list.length > 0) return list;
    }
    if (exp.paidByFlat) {
      return [{ flatNo: exp.paidByFlat, amount: round2(exp.amount) }];
    }
    return [];
  }

  // Exact share calculation for a Capital Expenditure across participating owners
  function computeCapexDetail(db, exp) {
    const flatMap = getFlatMap(db);
    const participants = (Array.isArray(exp.ownerFlats) && exp.ownerFlats.length > 0)
      ? exp.ownerFlats
      : FLAT_NOS.slice();
    const total = round2(exp.amount);
    const count = participants.length;
    const baseShare = Math.floor((total / count) * 100) / 100;
    let remainder = round2(total - baseShare * count);

    const shareMap = {};
    participants.forEach((f) => {
      // Distribute any rounding paisa cleanly to the first few flats
      const extra = remainder >= 0.009 ? 0.01 : 0;
      if (extra) remainder = round2(remainder - 0.01);
      shareMap[f] = round2(baseShare + extra);
    });

    const ownerPayments = getOwnerPayments(exp);
    const isOwnerPaid = ownerPayments.length > 0;
    const offsetPayer = isOwnerPaid && exp.offsetPayerShare !== false;
    const paymentMap = {};
    ownerPayments.forEach((p) => { paymentMap[p.flatNo] = round2((paymentMap[p.flatNo] || 0) + p.amount); });

    const shares = participants.map((flatNo) => {
      const due = shareMap[flatNo] || 0;
      const grossPaidByOwner = paymentMap[flatNo] || 0;
      const isPayer = grossPaidByOwner > 0;
      const offsetAmount = (isPayer && offsetPayer) ? Math.min(due, grossPaidByOwner) : 0;
      const cashPaid = round2(
        (db.collections || [])
          .filter((c) => c.type === 'capex' && c.capexId === exp.id && c.flatNo === flatNo)
          .reduce((s, c) => s + (Number(c.amount) || 0), 0)
      );
      const settled = round2(cashPaid + offsetAmount);
      const pending = pendingAfter(due, settled);
      const status = pending <= 0.01 ? (offsetAmount > 0 && cashPaid === 0 ? 'Offset' : 'Paid') : (settled > 0 ? 'Partial' : 'Pending');
      return {
        flatNo,
        ownerName: flatMap[flatNo]?.ownerName || flatNo,
        tenantName: flatMap[flatNo]?.tenantName || '',
        occupiedBy: flatMap[flatNo]?.occupiedBy || 'Owner',
        due,
        cashPaid,
        offsetAmount,
        settled,
        pending,
        status,
        isPayer,
        grossPaidByOwner
      };
    });

    const totalCollectedFromOwners = round2(shares.reduce((s, x) => s + x.cashPaid, 0));
    const totalPendingFromOwners = round2(shares.reduce((s, x) => s + x.pending, 0));

    // Per-owner reimbursement summaries (supports 1, 2, 3+ paying owners + direct-to-owner collections)
    const allPayouts = (db.reimbursements || []).filter((r) => r.expenseId === exp.id);
    const allCapexCols = (db.collections || []).filter((c) => c.type === 'capex' && c.capexId === exp.id);
    const ownerReimbursements = ownerPayments.map((p) => {
      const due = shareMap[p.flatNo] || 0;
      const offsetAmt = offsetPayer ? Math.min(due, p.amount) : 0;
      const netReimb = Math.max(0, round2(p.amount - offsetAmt));
      const payoutsForOwner = allPayouts.filter((r) => {
        if (r.toFlat) return r.toFlat === p.flatNo;
        return ownerPayments.length === 1;
      });
      const directColsForOwner = allCapexCols.filter((c) => c.paidToFlat === p.flatNo);
      const directReceivedTotal = round2(directColsForOwner.reduce((s, c) => s + (Number(c.amount) || 0), 0));
      const paidForOwner = round2(payoutsForOwner.reduce((s, r) => s + (Number(r.amount) || 0), 0));
      const settledForOwner = round2(paidForOwner + directReceivedTotal);
      const pendingForOwner = Math.max(0, round2(netReimb - settledForOwner));
      const statusForOwner = netReimb <= 0.01
        ? 'Offset Only'
        : pendingForOwner <= 0.01
          ? 'Reimbursed'
          : settledForOwner > 0
            ? 'Partial'
            : 'Pending';
      return {
        flatNo: p.flatNo,
        ownerName: flatMap[p.flatNo]?.ownerName || p.flatNo,
        grossPaid: p.amount,
        offsetAmount: offsetAmt,
        reimbursableAmount: netReimb,
        payouts: payoutsForOwner,
        directCollections: directColsForOwner,
        directReceivedTotal,
        reimbursedTotal: paidForOwner,
        settledTotal: settledForOwner,
        reimbursementPending: pendingForOwner,
        status: statusForOwner
      };
    });

    const payerShare = round2(ownerReimbursements.reduce((s, x) => s + x.offsetAmount, 0));
    const reimbursableAmount = round2(ownerReimbursements.reduce((s, x) => s + x.reimbursableAmount, 0));
    const reimbursedTotal = round2(allPayouts.reduce((s, r) => s + (Number(r.amount) || 0), 0));
    const directReimbursedTotal = round2(ownerReimbursements.reduce((s, x) => s + x.directReceivedTotal, 0));
    const reimbursementPending = isOwnerPaid
      ? round2(ownerReimbursements.reduce((s, x) => s + x.reimbursementPending, 0))
      : 0;
    const reimbursementStatus = !isOwnerPaid
      ? 'Trustee Paid'
      : reimbursementPending <= 0.01
        ? 'Reimbursed'
        : (reimbursedTotal + directReimbursedTotal) > 0
          ? 'Partial'
          : 'Pending';

    const primaryPayer = ownerPayments[0] || null;
    const payerSummaryLabel = !isOwnerPaid
      ? 'Trustee Fund'
      : ownerPayments.map((p) => `Owner ${p.flatNo}${ownerPayments.length > 1 ? ' (' + global.DBAData.formatINR(p.amount, 0) + ')' : ''}`).join(', ');

    return {
      expense: exp,
      participants,
      sharePerOwner: round2(total / count),
      shares,
      totalCollectedFromOwners,
      totalPendingFromOwners,
      isOwnerPaid,
      ownerPayments,
      ownerReimbursements,
      payerSummaryLabel,
      payerFlat: primaryPayer ? primaryPayer.flatNo : null,
      payerName: primaryPayer ? (flatMap[primaryPayer.flatNo]?.ownerName || primaryPayer.flatNo) : 'Trustee Fund',
      offsetPayer,
      payerShare,
      reimbursableAmount,
      payouts: allPayouts,
      reimbursedTotal,
      reimbursementPending,
      reimbursementStatus
    };
  }

  function computeAllCapex(db) {
    return (db.expenses || [])
      .filter((e) => e.isCapital)
      .sort((a, b) => (b.date || '').localeCompare(a.date || ''))
      .map((e) => computeCapexDetail(db, e));
  }

  // Monthly maintenance matrix & pending per flat
  function computePendingSummary(db, upToMonth) {
    const endMonth = upToMonth || currentMonthISO();
    const startMonth = db.settings?.startMonth || endMonth;
    const months = monthsBetween(startMonth, endMonth);
    const flatMap = getFlatMap(db);
    const capexDetails = computeAllCapex(db);

    const maintPaidLookup = {};
    (db.collections || [])
      .filter((c) => c.type !== 'capex')
      .forEach((c) => {
        const key = `${c.flatNo}__${c.month}`;
        maintPaidLookup[key] = round2((maintPaidLookup[key] || 0) + (Number(c.amount) || 0));
      });

    const flats = (db.flats || []).map((flat) => {
      const monthRows = months.map((ym) => {
        const due = getRateForMonth(db, ym);
        const paid = maintPaidLookup[`${flat.flatNo}__${ym}`] || 0;
        const pending = pendingAfter(due, paid);
        const status = pending <= 0.01 ? 'Paid' : (paid > 0 ? 'Partial' : 'Pending');
        return { month: ym, due, paid, pending, status };
      });
      const maintDue = round2(monthRows.reduce((s, r) => s + r.due, 0));
      const maintPaid = round2(monthRows.reduce((s, r) => s + r.paid, 0));
      const maintPending = round2(monthRows.reduce((s, r) => s + r.pending, 0));
      const unpaidMonths = monthRows.filter((r) => r.pending > 0.01);

      const capexItems = [];
      let capexDue = 0, capexSettled = 0, capexPending = 0;
      capexDetails.forEach((cd) => {
        const sh = cd.shares.find((s) => s.flatNo === flat.flatNo);
        if (sh) {
          capexDue = round2(capexDue + sh.due);
          capexSettled = round2(capexSettled + sh.settled);
          capexPending = round2(capexPending + sh.pending);
          if (sh.pending > 0.01) {
            capexItems.push({
              expenseId: cd.expense.id,
              description: cd.expense.description,
              date: cd.expense.date,
              due: sh.due,
              paid: sh.settled,
              pending: sh.pending
            });
          }
        }
      });

      const reimbReceivable = round2(
        capexDetails.reduce((sum, cd) => {
          const match = (cd.ownerReimbursements || []).find((o) => o.flatNo === flat.flatNo);
          return sum + (match ? match.reimbursementPending : 0);
        }, 0)
      );

      return {
        flat,
        flatNo: flat.flatNo,
        ownerName: flat.ownerName,
        ownerPhone: flat.ownerPhone,
        tenantName: flat.tenantName,
        tenantPhone: flat.tenantPhone,
        occupiedBy: flat.occupiedBy,
        monthRows,
        unpaidMonths,
        maintDue,
        maintPaid,
        maintPending,
        capexDue,
        capexSettled,
        capexPending,
        capexItems,
        totalPending: round2(maintPending + capexPending),
        reimbReceivable
      };
    });

    const totalMaintPending = round2(flats.reduce((s, f) => s + f.maintPending, 0));
    const totalCapexPending = round2(flats.reduce((s, f) => s + f.capexPending, 0));
    const totalPending = round2(totalMaintPending + totalCapexPending);

    return {
      months,
      flats,
      flatMap,
      totalMaintPending,
      totalCapexPending,
      totalPending,
      ownerCount: flats.length,
      tenantCount: flats.filter((f) => f.occupiedBy === 'Tenant').length
    };
  }

  // Master Trustee Balance Reconciliation
  function computeTrusteeSummary(db) {
    const openingBalance = round2(db.settings?.openingBalance || 0);
    const collections = db.collections || [];
    const expenses = db.expenses || [];
    const reimbursements = db.reimbursements || [];

    const totalCollections = round2(collections.reduce((s, c) => s + (Number(c.amount) || 0), 0));
    const maintCollections = round2(collections.filter((c) => c.type !== 'capex').reduce((s, c) => s + (Number(c.amount) || 0), 0));
    const capexCollections = round2(collections.filter((c) => c.type === 'capex').reduce((s, c) => s + (Number(c.amount) || 0), 0));
    const directToOwnerCollections = round2(collections.filter((c) => c.type === 'capex' && !!c.paidToFlat).reduce((s, c) => s + (Number(c.amount) || 0), 0));
    const collectionsToTrustee = round2(totalCollections - directToOwnerCollections);

    const totalExpensesBooked = round2(expenses.reduce((s, e) => s + (Number(e.amount) || 0), 0));
    const maintExpenses = round2(expenses.filter((e) => !e.isCapital).reduce((s, e) => s + (Number(e.amount) || 0), 0));
    const capexExpenses = round2(expenses.filter((e) => e.isCapital).reduce((s, e) => s + (Number(e.amount) || 0), 0));
    const expensesPaidByTrustee = round2(expenses.filter((e) => e.paidByType !== 'Owner').reduce((s, e) => s + (Number(e.amount) || 0), 0));
    const expensesPaidByOwners = round2(expenses.filter((e) => e.paidByType === 'Owner').reduce((s, e) => s + (Number(e.amount) || 0), 0));

    const totalReimbursementsPaid = round2(reimbursements.reduce((s, r) => s + (Number(r.amount) || 0), 0));

    // Direct-to-owner CapEx payments go straight to the paying owner (not into Trustee balance)
    const trusteeBalance = round2(openingBalance + collectionsToTrustee - expensesPaidByTrustee - totalReimbursementsPaid);

    // Cash vs Bank/UPI movement estimate (excluding direct-to-owner transfers)
    const trusteeCols = collections.filter((c) => !(c.type === 'capex' && !!c.paidToFlat));
    const cashIn = round2(trusteeCols.filter((c) => isCashMode(c.mode)).reduce((s, c) => s + (Number(c.amount) || 0), 0));
    const bankIn = round2(collectionsToTrustee - cashIn);
    const cashOutExp = round2(expenses.filter((e) => e.paidByType !== 'Owner' && isCashMode(e.mode)).reduce((s, e) => s + (Number(e.amount) || 0), 0));
    const cashOutReimb = round2(reimbursements.filter((r) => isCashMode(r.mode)).reduce((s, r) => s + (Number(r.amount) || 0), 0));
    const cashNetMovement = round2(cashIn - cashOutExp - cashOutReimb);
    const bankNetMovement = round2(bankIn - (expensesPaidByTrustee - cashOutExp) - (totalReimbursementsPaid - cashOutReimb));

    const capexList = computeAllCapex(db);
    const pendingReimbursements = round2(capexList.reduce((s, c) => s + c.reimbursementPending, 0));
    const pendingSummary = computePendingSummary(db);

    const netCommittedBalance = round2(trusteeBalance - pendingReimbursements);
    const projectedBalanceAfterAll = round2(trusteeBalance + pendingSummary.totalPending - pendingReimbursements);

    // Current month quick metrics
    const cm = currentMonthISO();
    const cmCollections = round2(collections.filter((c) => (c.receiptDate || '').slice(0, 7) === cm).reduce((s, c) => s + (Number(c.amount) || 0), 0));
    const cmExpenses = round2(expenses.filter((e) => (e.date || '').slice(0, 7) === cm).reduce((s, e) => s + (Number(e.amount) || 0), 0));

    // Admin 6-month rotation countdown
    const admin = db.settings?.admin || {};
    const today = todayISO();
    const daysToRotation = admin.nextRotationDate ? daysBetween(today, admin.nextRotationDate) : null;

    return {
      openingBalance,
      totalCollections,
      collectionsToTrustee,
      directToOwnerCollections,
      maintCollections,
      capexCollections,
      totalExpensesBooked,
      maintExpenses,
      capexExpenses,
      expensesPaidByTrustee,
      expensesPaidByOwners,
      totalReimbursementsPaid,
      trusteeBalance,
      cashNetMovement,
      bankNetMovement,
      pendingReimbursements,
      netCommittedBalance,
      projectedBalanceAfterAll,
      pendingSummary,
      capexList,
      cmCollections,
      cmExpenses,
      currentRate: getCurrentRate(db),
      daysToRotation
    };
  }

  // Head-wise expense aggregation for any date range
  function computeHeadwiseExpenses(db, fromDate, toDate, typeFilter) {
    const headMap = getHeadMap(db);
    const filtered = (db.expenses || []).filter((e) => {
      if (fromDate && e.date < fromDate) return false;
      if (toDate && e.date > toDate) return false;
      if (typeFilter === 'Maintenance' && e.isCapital) return false;
      if (typeFilter === 'Capital' && !e.isCapital) return false;
      return true;
    });

    const buckets = {};
    let grandTotal = 0;
    filtered.forEach((e) => {
      const h = headMap[e.headId] || {
        id: e.headId || 'unknown',
        name: e.isCapital ? 'Uncategorized CapEx' : 'Uncategorized',
        type: e.isCapital ? 'Capital' : 'Maintenance',
        color: '#64748b'
      };
      if (!buckets[h.id]) {
        buckets[h.id] = {
          headId: h.id,
          name: h.name,
          type: e.isCapital ? 'Capital' : h.type,
          color: h.color || '#0f766e',
          count: 0,
          total: 0,
          trusteePaid: 0,
          ownerPaid: 0,
          items: []
        };
      }
      const amt = round2(e.amount);
      buckets[h.id].count += 1;
      buckets[h.id].total = round2(buckets[h.id].total + amt);
      if (e.paidByType === 'Owner') buckets[h.id].ownerPaid = round2(buckets[h.id].ownerPaid + amt);
      else buckets[h.id].trusteePaid = round2(buckets[h.id].trusteePaid + amt);
      buckets[h.id].items.push(e);
      grandTotal = round2(grandTotal + amt);
    });

    const rows = Object.values(buckets)
      .map((r) => ({ ...r, pct: grandTotal > 0 ? round2((r.total / grandTotal) * 100) : 0 }))
      .sort((a, b) => b.total - a.total);

    return {
      rows,
      expenses: filtered.sort((a, b) => (b.date || '').localeCompare(a.date || '')),
      grandTotal,
      maintenanceTotal: round2(filtered.filter((e) => !e.isCapital).reduce((s, e) => s + (Number(e.amount) || 0), 0)),
      capitalTotal: round2(filtered.filter((e) => e.isCapital).reduce((s, e) => s + (Number(e.amount) || 0), 0)),
      count: filtered.length
    };
  }

  // Collections for a specified receipt date period
  function computePeriodCollections(db, fromDate, toDate, flatFilter, typeFilter) {
    const flatMap = getFlatMap(db);
    const items = (db.collections || []).filter((c) => {
      if (fromDate && (c.receiptDate || '') < fromDate) return false;
      if (toDate && (c.receiptDate || '') > toDate) return false;
      if (flatFilter && flatFilter !== 'ALL' && c.flatNo !== flatFilter) return false;
      if (typeFilter === 'maintenance' && c.type === 'capex') return false;
      if (typeFilter === 'capex' && c.type !== 'capex') return false;
      return true;
    }).sort((a, b) => (b.receiptDate || '').localeCompare(a.receiptDate || ''));

    const modeTotals = {};
    let total = 0, maintTotal = 0, capexTotal = 0;
    items.forEach((c) => {
      const amt = round2(c.amount);
      total = round2(total + amt);
      if (c.type === 'capex') capexTotal = round2(capexTotal + amt);
      else maintTotal = round2(maintTotal + amt);
      const m = c.mode || 'Other';
      modeTotals[m] = round2((modeTotals[m] || 0) + amt);
    });

    return {
      items: items.map((c) => ({
        ...c,
        ownerName: flatMap[c.flatNo]?.ownerName || c.flatNo,
        tenantName: flatMap[c.flatNo]?.tenantName || '',
        occupiedBy: flatMap[c.flatNo]?.occupiedBy || 'Owner'
      })),
      total,
      maintTotal,
      capexTotal,
      modeTotals,
      count: items.length
    };
  }

  // Preset date ranges for Reports
  function getPresetRange(preset) {
    const today = todayISO();
    const cm = currentMonthISO();
    const [y, m] = cm.split('-').map(Number);
    const lastDay = (yr, mo) => new Date(yr, mo, 0).getDate();

    switch (preset) {
      case 'this_month':
        return { from: `${cm}-01`, to: `${cm}-${String(lastDay(y, m)).padStart(2, '0')}`, label: global.DBAData.formatMonth(cm) };
      case 'last_month': {
        const lm = global.DBAData.addMonths(cm, -1);
        const [ly, lmo] = lm.split('-').map(Number);
        return { from: `${lm}-01`, to: `${lm}-${String(lastDay(ly, lmo)).padStart(2, '0')}`, label: global.DBAData.formatMonth(lm) };
      }
      case 'last_3': {
        const sm = global.DBAData.addMonths(cm, -2);
        return { from: `${sm}-01`, to: `${cm}-${String(lastDay(y, m)).padStart(2, '0')}`, label: `${global.DBAData.formatMonthShort(sm)} – ${global.DBAData.formatMonthShort(cm)}` };
      }
      case 'last_6': {
        const sm = global.DBAData.addMonths(cm, -5);
        return { from: `${sm}-01`, to: `${cm}-${String(lastDay(y, m)).padStart(2, '0')}`, label: `${global.DBAData.formatMonthShort(sm)} – ${global.DBAData.formatMonthShort(cm)}` };
      }
      case 'this_year':
        return { from: `${y}-01-01`, to: `${y}-12-31`, label: `Year ${y}` };
      case 'all':
        return { from: '', to: '', label: 'All Time' };
      default:
        return { from: `${cm}-01`, to: today, label: 'Custom Period' };
    }
  }

  global.DBACalc = {
    SMALL_DUE_LIMIT,
    round2,
    getRateForMonth,
    getCurrentRate,
    getFlatMap,
    getHeadMap,
    getOwnerPayments,
    computeCapexDetail,
    computeAllCapex,
    computePendingSummary,
    computeTrusteeSummary,
    computeHeadwiseExpenses,
    computePeriodCollections,
    getPresetRange
  };
})(window);
