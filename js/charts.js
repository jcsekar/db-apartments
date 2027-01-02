/* DB Apartments - Crisp Offline SVG Charts */
(function (global) {
  'use strict';

  const { formatINR, formatMonthShort } = global.DBAData;

  // Two heads were seeded with the old theme's teal and indigo; show them in the current palette
  const RETONED = { '#0f766e': '#2f4fd0', '#4338ca': '#7b3f9c' };
  function headTone(color) {
    return RETONED[String(color || '#0f766e').toLowerCase()] || color;
  }

  function renderDonutSVG(rows, grandTotal, centerLabel) {
    const size = 210;
    const stroke = 28;
    const r = (size - stroke) / 2;
    const cx = size / 2;
    const cy = size / 2;
    const circ = 2 * Math.PI * r;

    if (!rows || !rows.length || grandTotal <= 0) {
      return `
        <svg viewBox="0 0 ${size} ${size}" class="donut-svg" role="img" aria-label="No expenses">
          <circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="#e3e6ef" stroke-width="${stroke}" />
          <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="12" fill="#5f6885" font-weight="600">${centerLabel || 'Total'}</text>
          <text x="${cx}" y="${cy + 16}" text-anchor="middle" font-size="18" fill="#151b36" font-weight="800">₹0</text>
        </svg>
      `;
    }

    let offset = 0;
    const segments = rows.map((row) => {
      const frac = row.total / grandTotal;
      const dash = frac * circ;
      const seg = `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${headTone(row.color)}" stroke-width="${stroke}" stroke-dasharray="${dash.toFixed(2)} ${circ.toFixed(2)}" stroke-dashoffset="${(-offset).toFixed(2)}" transform="rotate(-90 ${cx} ${cy})"><title>${row.name}: ${formatINR(row.total)} (${row.pct}%)</title></circle>`;
      offset += dash;
      return seg;
    }).join('');

    return `
      <svg viewBox="0 0 ${size} ${size}" class="donut-svg" role="img" aria-label="Head-wise expense chart">
        <circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="#e7eaf3" stroke-width="${stroke}" />
        ${segments}
        <text x="${cx}" y="${cy - 6}" text-anchor="middle" font-size="11.5" fill="#5f6885" font-weight="600">${centerLabel || 'Total Spent'}</text>
        <text x="${cx}" y="${cy + 15}" text-anchor="middle" font-size="17" fill="#151b36" font-weight="800">${formatINR(grandTotal, 0)}</text>
      </svg>
    `;
  }

  function renderMonthlyBarSVG(db, months) {
    const list = (months || []).slice(-6);
    if (!list.length) return '<div class="empty-inline">No monthly data yet</div>';

    const data = list.map((ym) => {
      const col = (db.collections || [])
        .filter((c) => (c.receiptDate || '').slice(0, 7) === ym)
        .reduce((s, c) => s + (Number(c.amount) || 0), 0);
      const exp = (db.expenses || [])
        .filter((e) => (e.date || '').slice(0, 7) === ym)
        .reduce((s, e) => s + (Number(e.amount) || 0), 0);
      return { ym, label: formatMonthShort(ym), col, exp };
    });

    // Round the axis up to a clean step so gridline labels stay readable
    const rawMax = Math.max(1000, ...data.flatMap((d) => [d.col, d.exp]));
    const mag = Math.pow(10, Math.floor(Math.log10(rawMax / 4)));
    const step = [1, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10].map((m) => m * mag).find((v) => v * 4 >= rawMax);
    const maxVal = step * 4;
    // Draw close to 1:1 on phones so chart text is not scaled down
    const W = window.innerWidth < 640 ? 330 : 480;
    const H = 190;
    const padL = 52;
    const padR = 14;
    const padT = 16;
    const padB = 34;
    const chartW = W - padL - padR;
    const chartH = H - padT - padB;
    const groupW = chartW / data.length;
    const barW = Math.min(26, groupW * 0.30);

    const gridLines = [0, 0.25, 0.5, 0.75, 1].map((t) => {
      const y = padT + chartH * (1 - t);
      const val = maxVal * t;
      const lbl = val < 1000 ? `₹${Math.round(val)}` : `₹${Number((val / 1000).toFixed(2))}k`;
      return `
        <line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="#e3e6ef" stroke-dasharray="3 3" />
        <text x="${padL - 8}" y="${(y + 4).toFixed(1)}" text-anchor="end" font-size="10.5" fill="#5f6885">${lbl}</text>
      `;
    }).join('');

    const bars = data.map((d, i) => {
      const cx = padL + groupW * i + groupW / 2;
      const ch = (d.col / maxVal) * chartH;
      const eh = (d.exp / maxVal) * chartH;
      const cy = padT + chartH - ch;
      const ey = padT + chartH - eh;
      return `
        <g>
          <rect x="${(cx - barW - 2).toFixed(1)}" y="${cy.toFixed(1)}" width="${barW.toFixed(1)}" height="${ch.toFixed(1)}" rx="5" class="chart-bar" fill="#2f4fd0">
            <title>${d.label} Collections: ${formatINR(d.col)}</title>
          </rect>
          <rect x="${(cx + 2).toFixed(1)}" y="${ey.toFixed(1)}" width="${barW.toFixed(1)}" height="${eh.toFixed(1)}" rx="5" class="chart-bar" fill="#ffb340">
            <title>${d.label} Expenses: ${formatINR(d.exp)}</title>
          </rect>
          <text x="${cx.toFixed(1)}" y="${H - 12}" text-anchor="middle" font-size="11" font-weight="600" fill="#414a68">${d.label}</text>
        </g>
      `;
    }).join('');

    return `
      <svg viewBox="0 0 ${W} ${H}" class="bar-svg" role="img" aria-label="Monthly Collections vs Expenses">
        ${gridLines}
        ${bars}
      </svg>
    `;
  }

  global.DBACharts = { headTone, renderDonutSVG, renderMonthlyBarSVG };
})(window);
