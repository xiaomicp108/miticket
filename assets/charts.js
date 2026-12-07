// Tiny dependency-free SVG bar chart with hover tooltip, legend and click-to-drill.
// barChart(el, { categories, series:[{name, color, values}], stacked, horizontal,
//               height, onClick(ci, si), fmt, showLabels, subLabels, legend })
(function () {
  const NS = 'http://www.w3.org/2000/svg';
  const fmtDefault = (v) => Number(v || 0).toLocaleString('en-IN');
  let tip;
  function tooltip() {
    if (!tip) { tip = document.createElement('div'); tip.className = 'viz-tip'; document.body.appendChild(tip); }
    return tip;
  }
  function el(tag, attrs, parent) {
    const n = document.createElementNS(NS, tag);
    for (const k in attrs) n.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(n);
    return n;
  }
  function niceMax(v) {
    if (v <= 0) return 4;
    const p = Math.pow(10, Math.floor(Math.log10(v)));
    for (const m of [1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10]) if (m * p >= v) return m * p;
    return 10 * p;
  }
  // rect with rounded data-end (top for vertical, right for horizontal)
  function barPath(x, y, w, h, r, horizontal) {
    r = Math.max(0, Math.min(r, horizontal ? w / 2 : h / 2, horizontal ? h / 2 : w / 2));
    if (horizontal) return `M${x},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h - r}Q${x + w},${y + h} ${x + w - r},${y + h}H${x}Z`;
    return `M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z`;
  }
  function trunc(s, n) { s = String(s); return s.length > n ? s.slice(0, n - 1) + '…' : s; }

  function draw(host, o) {
    host.innerHTML = '';
    const fmt = o.fmt || fmtDefault;
    const cats = o.categories || [];
    const S = o.series || [];
    if (o.legend !== false && S.length > 1) {
      const lg = document.createElement('div'); lg.className = 'viz-legend';
      S.forEach((s) => { const i = document.createElement('span'); i.innerHTML = `<i style="background:${s.color}"></i>${s.name}`; lg.appendChild(i); });
      host.appendChild(lg);
    }
    if (!cats.length) { const e = document.createElement('div'); e.className = 'viz-empty'; e.textContent = 'No data for the selected filters'; host.appendChild(e); return; }
    const W = Math.max(280, host.clientWidth);
    const horizontal = !!o.horizontal;
    const totals = cats.map((_, i) => S.reduce((a, s) => a + (s.values[i] || 0), 0));
    const maxV = o.stacked ? Math.max(...totals) : Math.max(...S.flatMap((s) => s.values.map((v) => v || 0)));
    const yMax = niceMax(maxV * 1.08);
    const svg = el('svg', { class: 'viz-svg', role: 'img' });
    host.appendChild(svg);
    const t = tooltip();
    const showTip = (ev, ci) => {
      let h = `<b>${cats[ci]}</b>`;
      S.forEach((s) => { h += `<div><i style="background:${s.color}"></i>${s.name}<span>${fmt(s.values[ci])}</span></div>`; });
      if (o.stacked && S.length > 1) h += `<div class="tot">Total<span>${fmt(totals[ci])}</span></div>`;
      if (o.subLabels && o.subLabels[ci]) h += `<div class="tot">${o.subLabels[ci]}</div>`;
      if (o.onClick) h += `<em>Click a bar to open tickets</em>`;
      t.innerHTML = h; t.style.display = 'block';
      const x = Math.min(ev.clientX + 14, window.innerWidth - t.offsetWidth - 8);
      t.style.left = x + 'px'; t.style.top = (ev.clientY + 14) + 'px';
    };
    const hideTip = () => { t.style.display = 'none'; };
    const bind = (node, ci, si) => {
      node.addEventListener('mousemove', (ev) => showTip(ev, ci));
      node.addEventListener('mouseleave', hideTip);
      if (o.onClick) {
        node.style.cursor = 'pointer';
        node.addEventListener('click', () => { hideTip(); o.onClick(ci, si); });
      }
    };

    if (!horizontal) {
      const H = o.height || 300;
      const groupW0 = (W - 56) / cats.length;
      const rotate = o.noRotate ? false : groupW0 < 74;
      const mb = rotate ? 86 : (o.subLabels ? 50 : 34);
      const m = { l: 48, r: 8, t: 22, b: mb };
      svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.setAttribute('height', H);
      const pw = W - m.l - m.r, ph = H - m.t - m.b;
      const y = (v) => m.t + ph - (v / yMax) * ph;
      for (let i = 0; i <= 4; i++) {
        const v = (yMax / 4) * i;
        el('line', { x1: m.l, x2: W - m.r, y1: y(v), y2: y(v), class: i ? 'viz-grid' : 'viz-axis' }, svg);
        const tx = el('text', { x: m.l - 8, y: y(v) + 4, 'text-anchor': 'end', class: 'viz-tick' }, svg);
        tx.textContent = v >= 1000 ? (v / 1000).toLocaleString('en-IN', { maximumFractionDigits: 1 }) + 'k' : Math.round(v).toLocaleString('en-IN');
      }
      const gw = pw / cats.length;
      const nS = o.stacked ? 1 : S.length;
      const bw = Math.max(4, Math.min(o.stacked ? 44 : 26, (gw * 0.74 - (nS - 1) * 2) / nS));
      const labelOK = o.showLabels !== false && (o.stacked ? gw > 26 : bw >= 16);
      cats.forEach((c, ci) => {
        const gx = m.l + gw * ci;
        const hit = el('rect', { x: gx, y: m.t, width: gw, height: ph, fill: 'transparent' }, svg);
        bind(hit, ci, o.stacked ? -1 : 0);
        if (o.onClick) hit.style.cursor = 'default';
        const startX = gx + (gw - (bw * nS + 2 * (nS - 1))) / 2;
        if (o.stacked) {
          let acc = 0; let lastIdx = -1;
          S.forEach((s, si) => { if ((s.values[ci] || 0) > 0) lastIdx = si; });
          S.forEach((s, si) => {
            const v = s.values[ci] || 0; if (!v) return;
            const y0 = y(acc), y1 = y(acc + v);
            const h = Math.max(1, y0 - y1 - (si === lastIdx ? 0 : 2));
            const p = el('path', { d: barPath(startX, y0 - h, bw, h, si === lastIdx ? 4 : 0, false), fill: s.color, class: 'viz-bar' }, svg);
            bind(p, ci, si); acc += v;
          });
          if (labelOK && totals[ci]) {
            const tx = el('text', { x: startX + bw / 2, y: y(totals[ci]) - 6, 'text-anchor': 'middle', class: 'viz-val' }, svg);
            tx.textContent = fmt(totals[ci]);
          }
        } else {
          S.forEach((s, si) => {
            const v = s.values[ci] || 0;
            const x = startX + si * (bw + 2);
            const h = v ? Math.max(3, y(0) - y(v)) : 0;
            if (h) { const p = el('path', { d: barPath(x, y(0) - h, bw, h, 4, false), fill: s.color, class: 'viz-bar' }, svg); bind(p, ci, si); }
            if (labelOK && v) {
              const tx = el('text', { x: x + bw / 2, y: y(0) - h - 5, 'text-anchor': 'middle', class: 'viz-val' + (bw < 22 ? ' sm' : '') }, svg);
              tx.textContent = bw < 34 && !o.fmt && v >= 1000 ? (v / 1000).toLocaleString('en-IN', { maximumFractionDigits: 1 }) + 'k' : fmt(v);
            }
          });
        }
        const lx = gx + gw / 2, ly = m.t + ph + 16;
        const lab = el('text', rotate
          ? { x: lx, y: ly, 'text-anchor': 'end', transform: `rotate(-38 ${lx} ${ly})`, class: 'viz-cat' }
          : { x: lx, y: ly, 'text-anchor': 'middle', class: 'viz-cat' }, svg);
        lab.textContent = trunc(c, rotate ? 16 : Math.max(3, Math.floor(gw / 6.5)));
        const ttl = el('title', {}, lab); ttl.textContent = c;
        if (o.subLabels && o.subLabels[ci] && !rotate) {
          const sl = el('text', { x: lx, y: ly + 15, 'text-anchor': 'middle', class: 'viz-sub' }, svg);
          sl.textContent = o.subLabels[ci];
        }
      });
    } else {
      const rowH = o.rowHeight || (o.stacked || S.length === 1 ? 26 : 14 * S.length + 12);
      const longest = Math.max(...cats.map((c) => String(c).length));
      const ml = Math.min(190, Math.max(70, Math.min(longest, 28) * 6.6 + 12));
      const m = { l: ml, r: 56, t: 6, b: 24 };
      const H = m.t + m.b + rowH * cats.length;
      svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.setAttribute('height', H);
      const pw = W - m.l - m.r;
      const x = (v) => m.l + (v / yMax) * pw;
      for (let i = 0; i <= 4; i++) {
        const v = (yMax / 4) * i;
        el('line', { x1: x(v), x2: x(v), y1: m.t, y2: H - m.b, class: i ? 'viz-grid' : 'viz-axis' }, svg);
        const tx = el('text', { x: x(v), y: H - m.b + 15, 'text-anchor': 'middle', class: 'viz-tick' }, svg);
        tx.textContent = o.axisFmt ? o.axisFmt(v) : (v >= 1000 ? (v / 1000).toLocaleString('en-IN', { maximumFractionDigits: 1 }) + 'k' : Math.round(v * 10) / 10);
      }
      const nS = o.stacked ? 1 : S.length;
      const bh = Math.max(6, Math.min(18, (rowH - 8 - (nS - 1) * 2) / nS));
      cats.forEach((c, ci) => {
        const gy = m.t + rowH * ci;
        const hit = el('rect', { x: 0, y: gy, width: W, height: rowH, fill: 'transparent' }, svg);
        bind(hit, ci, o.stacked ? -1 : 0);
        if (o.onClick) hit.style.cursor = 'default';
        const lab = el('text', { x: m.l - 8, y: gy + rowH / 2 + 4, 'text-anchor': 'end', class: 'viz-cat' }, svg);
        lab.textContent = trunc(c, 28);
        const startY = gy + (rowH - (bh * nS + 2 * (nS - 1))) / 2;
        if (o.stacked) {
          let acc = 0; let lastIdx = -1;
          S.forEach((s, si) => { if ((s.values[ci] || 0) > 0) lastIdx = si; });
          S.forEach((s, si) => {
            const v = s.values[ci] || 0; if (!v) return;
            const w = Math.max(1, x(acc + v) - x(acc) - (si === lastIdx ? 0 : 2));
            const p = el('path', { d: barPath(x(acc), startY, w, bh, si === lastIdx ? 4 : 0, true), fill: s.color, class: 'viz-bar' }, svg);
            bind(p, ci, si); acc += v;
          });
          const tx = el('text', { x: x(totals[ci]) + 6, y: startY + bh / 2 + 4, class: 'viz-val' }, svg);
          tx.textContent = o.labelFmt ? o.labelFmt(ci) : fmt(totals[ci]);
        } else {
          S.forEach((s, si) => {
            const v = s.values[ci] || 0;
            const yy = startY + si * (bh + 2);
            const w = v > 0 ? Math.max(3, x(v) - x(0)) : 0;
            if (w) { const p = el('path', { d: barPath(x(0), yy, w, bh, 4, true), fill: s.color, class: 'viz-bar' }, svg); bind(p, ci, si); }
            const tx = el('text', { x: x(0) + w + 6, y: yy + bh / 2 + 4, class: 'viz-val' }, svg);
            tx.textContent = o.labelFmt && S.length === 1 ? o.labelFmt(ci) : fmt(v);
          });
        }
      });
    }
  }

  window.barChart = function (host, opts) {
    host._vizOpts = opts;
    draw(host, opts);
    if (!host._vizRO) {
      let last = host.clientWidth;
      host._vizRO = new ResizeObserver(() => {
        if (Math.abs(host.clientWidth - last) > 4) { last = host.clientWidth; draw(host, host._vizOpts); }
      });
      host._vizRO.observe(host);
    }
  };
})();
