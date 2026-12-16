(function () {
  'use strict';

  // ------------------------------------------------------------------ config
  const SOURCE_URL = 'https://teamchannelplay-my.sharepoint.com/:x:/g/personal/krishna_kumar2_channelplay_in/IQCyJRNmI-HVRpIhmBR7wOAWAdiktarD2aeJMk_PmkD0hfA?e=gAPH4a&download=1';
  const API = 'api/data';
  const REFRESH_MS = 10 * 60 * 1000; // check SharePoint every 10 minutes
  const TAT = { approval: 2, execution: 15, validation: 7 };
  // AOM names to report under another AOM (old name -> name to show)
  const AOM_ALIASES = { 'Mehboob Alam': 'Sourav Samanta' };
  const PAGE_TITLES = { tickets: 'Ticket Performance Dashboard', tat: 'TAT Dashboard', inventory: 'Inventory Dashboard', requirement: 'Inventory Requirement', ai: 'AI Insights' };
  const FILTERS = [
    ['month', 'Month', 'All Months'], ['region', 'Region', 'All Regions'], ['product', 'Product Name', 'All Products'],
    ['aom', 'AOM Name', 'All AOMs'], ['zrm', 'ZRM Name', 'All ZRMs'], ['vmKey', 'VM Name', 'All VMs'],
  ];

  // ------------------------------------------------------------------ helpers
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const fmt = (n) => Number(n || 0).toLocaleString('en-IN');
  const pct = (a, b) => (b ? (a / b) * 100 : 0);
  const fpct = (v) => (Math.round(v * 10) / 10).toFixed(1) + '%';
  const f1 = (v) => (v == null || isNaN(v) ? '—' : (Math.round(v * 10) / 10).toLocaleString('en-IN', { minimumFractionDigits: 1, maximumFractionDigits: 1 }));
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const cssv = (k) => getComputedStyle(document.documentElement).getPropertyValue(k).trim();
  const MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11 };
  const MNAME = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const pad = (n) => String(n).padStart(2, '0');
  const blank = (v) => v == null || String(v).trim() === '' || String(v).trim() === '-';
  const clean = (v) => (blank(v) ? '' : String(v).replace(/\s+/g, ' ').trim());
  const num = (v) => { if (typeof v === 'number') return v; if (blank(v)) return null; const n = parseFloat(String(v).replace(/,/g, '')); return isNaN(n) ? null : n; };
  function parseDate(v) {
    if (blank(v)) return null;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
    const s = String(v).trim();
    if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
    const m = /^(\d{1,2})[\s\-/]+([A-Za-z]+)[\s\-/,]+(\d{2,4})/.exec(s);
    if (m) {
      const mo = MON[m[2].toLowerCase()] ?? MON[m[2].slice(0, 3).toLowerCase()];
      let y = +m[3]; if (y < 100) y += 2000;
      if (mo != null) return `${y}-${pad(mo + 1)}-${pad(m[1])}`;
    }
    const d = new Date(s);
    return isNaN(d) ? null : d.toISOString().slice(0, 10);
  }
  const fdate = (iso) => { if (!iso) return '—'; const [y, m, d] = iso.split('-'); return `${d} ${MNAME[+m - 1]} ${y}`; };
  const dayDiff = (a, b) => (a && b ? Math.round((Date.parse(b) - Date.parse(a)) / 86400000) : null);
  function monthKey(label) {
    const m = /([A-Za-z]+)[\s'’-]*(\d{2,4})/.exec(label || '');
    if (!m) return 0;
    const mo = MON[m[1].toLowerCase()] ?? MON[m[1].slice(0, 3).toLowerCase()];
    let y = +m[2]; if (y < 100) y += 2000;
    return mo == null ? 0 : y * 12 + mo;
  }
  const monthLabelFromISO = (iso) => (iso ? `${MNAME[+iso.slice(5, 7) - 1]} ${iso.slice(0, 4)}` : '');
  function mode(counter) { let best = '', n = -1; for (const k in counter) if (counter[k] > n) { n = counter[k]; best = k; } return best; }
  const bump = (o, k) => { if (k) o[k] = (o[k] || 0) + 1; };

  // ------------------------------------------------------------------ state
  const S = {
    payload: null, hash: null, T: [], I: [], cols: [], invCols: [], upto: null,
    f: { month: '', region: '', product: '', aom: '', zrm: '', vmKey: '' },
    page: 'ai', zrmSeg: 'pendAppr', reqScope: 'all', reqDup: 'include', req: null, fetching: false, lastCheck: null, vmLabel: {},
  };
  const REG = [];
  const reg = (fn) => { REG.push(fn); return REG.length - 1; };
  const TB = {};

  // ------------------------------------------------------------------ data model
  function processPayload(p) {
    S.upto = parseDate(p.meta.updatedUpto) || new Date().toISOString().slice(0, 10);
    const cols = p.tickets.cols; S.cols = cols;
    const ix = {}; cols.forEach((c, i) => { ix[c.toLowerCase()] = i; });
    const g = (r, name) => { const i = ix[name.toLowerCase()]; return i == null ? null : r[i]; };
    const aomIdx = ix['aom name'];
    S.hasZrmCol = ix['zrm name'] != null;
    const T = p.tickets.rows.map((r) => {
      if (aomIdx != null) { const a = clean(r[aomIdx]); if (AOM_ALIASES[a]) r[aomIdx] = AOM_ALIASES[a]; }
      const created = parseDate(g(r, 'Ticket Creation Date'));
      const month = clean(g(r, 'Month')) || monthLabelFromISO(created);
      const vm = clean(g(r, 'VM Name')) || 'Unassigned';
      const t = {
        row: r, id: clean(g(r, 'Ticket ID')), month, mk: monthKey(month),
        storeCode: clean(g(r, 'Store Code')), store: clean(g(r, 'Store Name')), city: clean(g(r, 'City')), state: clean(g(r, 'State')),
        region: clean(g(r, 'Zone')) || 'Unmapped', vm, vmKey: vm.toUpperCase(), vmCode: clean(g(r, 'VM Code')), visi: clean(g(r, 'VM VisiMax Code')),
        aom: clean(g(r, 'AOM Name')) || 'Unassigned', product: clean(g(r, 'Product Name')) || 'Unspecified', subject: clean(g(r, 'Ticket Subject')),
        dup: /^y/i.test(clean(g(r, 'Duplicate'))), issues: num(g(r, 'Issue Count')) || 1, created,
        approvedBy: clean(g(r, 'Approved By')), apprDate: parseDate(g(r, 'Approval Date')), resDate: parseDate(g(r, 'Resolution Date')),
        resDays: num(g(r, 'Resolution Days')), status: clean(g(r, 'Current Ticket Status')).toUpperCase().replace(/\s+/g, '_'),
        tatOpen: clean(g(r, 'TAT Status (Open)')), closer: clean(g(r, 'Closer TAT Status')),
        apprAge: num(g(r, 'Approval Ageing (In Days)')), resAge: num(g(r, 'Resolution Ageing (In Days)')),
        img: { Issue: clean(g(r, 'Issue Image')), Before: clean(g(r, 'Before Image')), After: clean(g(r, 'After Image')) },
      };
      const st = t.status;
      t.pendAppr = st === 'PENDING_APPROVAL';
      t.rej = st === 'REJECTED';
      t.execPending = st === 'APPROVED';
      t.execAppr = st === 'COMPLETED';
      t.execApprPending = st === 'EXECUTION_COMPLETED';
      t.execDone = t.execAppr || t.execApprPending;
      t.approved = t.execPending || t.execDone;
      // Ageing (sheet convention: the start day counts as day 1)
      if (t.apprAge == null && (t.pendAppr || t.approved)) { const d = dayDiff(t.created, t.apprDate || S.upto); if (d != null) t.apprAge = d + 1; }
      if (t.resAge == null && t.approved) { const d = dayDiff(t.apprDate, t.resDate || S.upto); if (d != null) t.resAge = d + 1; }
      t.apprIn = (t.pendAppr || t.approved) && t.apprAge != null ? t.apprAge <= TAT.approval : null;
      t.execIn = t.approved && t.resAge != null ? t.resAge <= TAT.execution : null;
      t.valIn = null; t.valDays = null;
      if (t.execAppr) {
        t.valIn = !/(^|[(,]\s*)Completed \+/i.test(t.closer);
      } else if (t.execApprPending) {
        const w = /^within/i.exec(t.tatOpen), within = /\((\d+)\s*d of/i.exec(t.tatOpen), br = /breached by\s*(\d+)/i.exec(t.tatOpen);
        if (w) { t.valIn = true; t.valDays = within ? +within[1] : null; }
        else if (br) { t.valIn = false; t.valDays = TAT.validation + +br[1]; }
        if (t.valDays == null) { const d = dayDiff(t.resDate, S.upto); t.valDays = d; if (t.valIn == null && d != null) t.valIn = d <= TAT.validation; }
      }
      t.openStage = t.pendAppr ? 'Pending Approval' : t.execPending ? 'Execution Pending' : t.execApprPending ? 'Exec. Approval Pending' : '';
      t.openDays = t.pendAppr ? t.apprAge : t.execPending ? t.resAge : t.execApprPending ? t.valDays : null;
      t.openBreached = t.pendAppr ? t.apprIn === false : t.execPending ? t.execIn === false : t.execApprPending ? t.valIn === false : false;
      t.anyBreach = t.apprIn === false || t.execIn === false || t.valIn === false;
      return t;
    });
    // ZRM comes from the report's "ZRM Name" column. Only if that is blank/missing:
    // the approver, or for tickets not yet approved, the usual approver of that AOM.
    const aomZ = {};
    T.forEach((t) => { if (t.approvedBy) { aomZ[t.aom] = aomZ[t.aom] || {}; bump(aomZ[t.aom], t.approvedBy); } });
    const aomZrm = {}; for (const a in aomZ) aomZrm[a] = mode(aomZ[a]);
    const zi = ix['zrm name'];
    T.forEach((t) => { const z = zi == null ? '' : clean(t.row[zi]); t.zrm = z || t.approvedBy || aomZrm[t.aom] || 'Unassigned'; t.zrmDerived = !z; });
    S.T = T;

    // VM lookup for inventory mapping
    const byVisi = {}, byName = {};
    T.forEach((t) => {
      for (const [map, key] of [[byVisi, t.visi], [byName, t.vmKey]]) {
        if (!key) continue;
        const o = map[key] || (map[key] = { vmKey: t.vmKey, label: t.vm, region: {}, aom: {}, zrm: {} });
        bump(o.region, t.region); bump(o.aom, t.aom); bump(o.zrm, t.zrm);
      }
    });
    const ic = p.inventory.cols; S.invCols = ic;
    const ii = {}; ic.forEach((c, i) => { ii[c.toLowerCase()] = i; });
    const gi = (r, name) => { const i = ii[name.toLowerCase()]; return i == null ? null : r[i]; };
    S.vmLabel = {};
    T.forEach((t) => { if (!S.vmLabel[t.vmKey]) S.vmLabel[t.vmKey] = t.vm; });
    S.I = p.inventory.rows.map((r) => {
      const name = clean(gi(r, 'VM Name')) || 'Unassigned';
      const visi = clean(gi(r, 'VM VisiMax Code'));
      const m = byVisi[visi] || byName[name.toUpperCase()];
      const vmKey = m ? m.vmKey : name.toUpperCase();
      if (!S.vmLabel[vmKey]) S.vmLabel[vmKey] = name;
      const alloc = num(gi(r, 'Allocated')) || 0, dep = num(gi(r, 'Deployed')) || 0;
      let rem = num(gi(r, 'Remaining')); if (rem == null) rem = alloc - dep;
      return {
        row: r, vmKey, vm: S.vmLabel[vmKey], visi, code: clean(gi(r, 'User Code')), email: clean(gi(r, 'Email')),
        product: clean(gi(r, 'Product')) || 'Unspecified', alloc, dep, rem,
        region: m ? mode(m.region) : 'Unmapped', aom: m ? mode(m.aom) : 'Unmapped', zrm: m ? mode(m.zrm) : 'Unmapped',
      };
    });
  }

  // ------------------------------------------------------------------ filtering
  function passT(t, skip) {
    const f = S.f;
    for (const [k] of FILTERS) if (k !== skip && f[k] && t[k] !== f[k]) return false;
    return true;
  }
  function passI(i, skip) {
    const f = S.f;
    for (const [k] of FILTERS) { if (k === 'month' || k === skip) continue; if (f[k] && i[k] !== f[k]) return false; }
    return true;
  }
  const fT = () => S.T.filter((t) => passT(t));
  const fTnoMonth = () => S.T.filter((t) => passT(t, 'month'));
  const fI = () => S.I.filter((i) => passI(i));

  function buildFilters() {
    const host = $('#filterFields');
    host.innerHTML = FILTERS.map(([k, label, all]) => `<div class="f-field"><label for="f-${k}">${label === 'Product Name' ? 'Product' : label === 'VM Name' ? 'VM Name' : label.replace(' Name', '')}</label><select id="f-${k}" data-k="${k}"><option value="">${all}</option></select></div>`).join('');
    $$('select', host).forEach((s) => s.addEventListener('change', () => { S.f[s.dataset.k] = s.value; onFilter(); }));
  }
  function refreshFilterOptions() {
    const regionOrder = ['North', 'East', 'West', 'South'];
    for (const [k] of FILTERS) {
      const vals = new Set();
      S.T.forEach((t) => { if (passT(t, k)) vals.add(t[k]); });
      if (k !== 'month') S.I.forEach((i) => { if (passI(i, k)) vals.add(i[k]); });
      if (S.f[k]) vals.add(S.f[k]);
      let list = Array.from(vals).filter((v) => v !== '' && v != null);
      if (k === 'month') list.sort((a, b) => monthKey(b) - monthKey(a));
      else if (k === 'region') list.sort((a, b) => ((regionOrder.indexOf(a) + 1) || 99) - ((regionOrder.indexOf(b) + 1) || 99) || a.localeCompare(b));
      else if (k === 'vmKey') list.sort((a, b) => (S.vmLabel[a] || a).localeCompare(S.vmLabel[b] || b));
      else list.sort((a, b) => a.localeCompare(b));
      const sel = $('#f-' + k);
      const first = sel.options[0].outerHTML;
      sel.innerHTML = first + list.map((v) => `<option value="${esc(v)}">${esc(k === 'vmKey' ? (S.vmLabel[v] || v) : v)}</option>`).join('');
      sel.value = S.f[k] || '';
      sel.classList.toggle('set', !!S.f[k]);
    }
  }
  function onFilter() { writeHash(); renderAll(); }
  function resetFilters() { for (const k in S.f) S.f[k] = ''; onFilter(); }

  // ------------------------------------------------------------------ metrics
  const PRED = {
    total: () => true, approved: (t) => t.approved, rej: (t) => t.rej, pendAppr: (t) => t.pendAppr,
    execDone: (t) => t.execDone, execPending: (t) => t.execPending, execAppr: (t) => t.execAppr,
    execApprPending: (t) => t.execApprPending, anyBreach: (t) => t.anyBreach, openBreached: (t) => t.openBreached,
  };
  const LABEL = {
    total: 'Total Tickets Created', approved: 'Approved', rej: 'Rejected', pendAppr: 'Approval Pending', execDone: 'Execution Done',
    execPending: 'Execution Pending', execAppr: 'Execution Approved', execApprPending: 'Execution Approval Pending', anyBreach: 'TAT Breached (any stage)',
  };
  function agg(list) {
    const a = { total: list.length, approved: 0, rej: 0, pendAppr: 0, execDone: 0, execPending: 0, execAppr: 0, execApprPending: 0, anyBreach: 0, dup: 0 };
    for (const t of list) {
      if (t.approved) a.approved++; if (t.rej) a.rej++; if (t.pendAppr) a.pendAppr++; if (t.execDone) a.execDone++;
      if (t.execPending) a.execPending++; if (t.execAppr) a.execAppr++; if (t.execApprPending) a.execApprPending++;
      if (t.anyBreach) a.anyBreach++; if (t.dup) a.dup++;
    }
    a.apprRate = pct(a.approved, a.total); a.execRate = pct(a.execDone, a.approved);
    return a;
  }
  function groupBy(list, key) { const m = new Map(); for (const x of list) { const k = typeof key === 'function' ? key(x) : x[key]; if (!m.has(k)) m.set(k, []); m.get(k).push(x); } return m; }
  const avg = (arr) => { const v = arr.filter((x) => x != null && !isNaN(x)); return v.length ? v.reduce((a, b) => a + b, 0) / v.length : null; };

  // Clickable number. getList returns tickets (or inventory rows when kind === 'inv').
  function N(value, title, getList, display, kind) {
    const shown = display != null ? display : fmt(value);
    if (!value) return `<span class="num zero">${shown}</span>`;
    const id = reg(() => (kind === 'inv' ? openInventory(title, getList()) : openTickets(title, getList())));
    return `<span class="num" data-d="${id}" title="Open list">${shown}</span>`;
  }
  function filterSuffix() {
    const parts = FILTERS.filter(([k]) => S.f[k]).map(([k]) => (k === 'vmKey' ? S.vmLabel[S.f[k]] : S.f[k]));
    return parts.length ? ' · ' + parts.join(' · ') : '';
  }

  // ------------------------------------------------------------------ render
  function renderAll() {
    if (!S.payload) return;
    REG.length = 0;
    refreshFilterOptions();
    const list = fT();
    $('#vmCount').textContent = `${new Set(list.map((t) => t.vmKey)).size} VMs`;
    renderTickets(list);
    renderTat(list);
    renderInventory();
    renderRequirement();
    renderAI();
  }

  function kpiTile(o) {
    return `<div class="kpi" style="--accent:${o.accent}"><h4>${o.title}</h4><div class="v">${o.value}</div>${o.bar != null ? `<div class="bar"><i style="width:${Math.min(100, o.bar)}%"></i></div>` : ''}<div class="s">${o.sub || ''}</div></div>`;
  }

  function renderTickets(list) {
    const a = agg(list);
    const sfx = filterSuffix();
    const by = (k) => () => list.filter(PRED[k]);
    const breachOpen = (k, fld) => list.filter((t) => t[k] && t[fld] === false).length;
    $('#kpiTickets').innerHTML = [
      { title: 'Total Ticket Created', value: N(a.total, 'All tickets' + sfx, by('total')), accent: 'var(--s1)', sub: `${fmt(a.dup)} flagged as duplicate` },
      { title: 'Total Ticket Approved', value: N(a.approved, 'Approved tickets' + sfx, by('approved')), accent: 'var(--s2)', sub: `${fpct(pct(a.approved, a.total))} of created` },
      { title: 'Total Rejected', value: N(a.rej, 'Rejected tickets' + sfx, by('rej')), accent: 'var(--bad)', sub: `${fpct(pct(a.rej, a.total))} of created` },
      { title: 'Approval Pending by ZRM', value: N(a.pendAppr, 'Approval pending' + sfx, by('pendAppr')), accent: 'var(--warn)', sub: `${fmt(breachOpen('pendAppr', 'apprIn'))} beyond ${TAT.approval}-day TAT` },
      { title: 'Approval Rate', value: N(a.approved, 'Approved tickets' + sfx, by('approved'), fpct(a.apprRate)), accent: 'var(--brand)', bar: a.apprRate, sub: 'Approved ÷ created' },
      { title: 'Execution Done', value: N(a.execDone, 'Execution done' + sfx, by('execDone')), accent: 'var(--s3)', sub: 'Deployed by VM (incl. validated)' },
      { title: 'Execution Pending', value: N(a.execPending, 'Execution pending' + sfx, by('execPending')), accent: 'var(--warn)', sub: `${fmt(breachOpen('execPending', 'execIn'))} beyond ${TAT.execution}-day TAT` },
      { title: 'Execution Approved', value: N(a.execAppr, 'Execution approved' + sfx, by('execAppr')), accent: 'var(--good)', sub: 'Validated by AOM (Completed)' },
      { title: 'Execution Approval Pending', value: N(a.execApprPending, 'Execution approval pending' + sfx, by('execApprPending')), accent: 'var(--warn)', sub: `${fmt(breachOpen('execApprPending', 'valIn'))} beyond ${TAT.validation}-day TAT` },
      { title: 'Execution Rate', value: N(a.execDone, 'Execution done' + sfx, by('execDone'), fpct(a.execRate)), accent: 'var(--brand)', bar: a.execRate, sub: 'Execution done ÷ approved' },
    ].map(kpiTile).join('');

    // ZRM chart
    const seg = S.zrmSeg;
    const zg = Array.from(groupBy(list, 'zrm').entries()).map(([z, l]) => ({ z, l, a: l.filter(PRED.approved).length, p: l.filter(PRED[seg]).length }))
      .filter((x) => x.a || x.p).sort((x, y) => y.a - x.a);
    barChart($('#chZrm'), {
      categories: zg.map((x) => x.z), height: 330,
      series: [{ name: 'Approved', color: cssv('--s2'), values: zg.map((x) => x.a) }, { name: LABEL[seg], color: cssv('--s1'), values: zg.map((x) => x.p) }],
      onClick: (ci, si) => { const x = zg[ci]; const k = si === 1 ? seg : 'approved'; openTickets(`${x.z} · ${LABEL[k]}${sfx}`, x.l.filter(PRED[k])); },
    });
    // Month chart
    const mg = Array.from(groupBy(list, 'month').entries()).sort((x, y) => monthKey(x[0]) - monthKey(y[0]));
    const mkeys = ['total', 'approved', 'execDone'];
    barChart($('#chMonth'), {
      categories: mg.map((x) => x[0]), height: 330,
      series: [
        { name: 'Created', color: cssv('--s1'), values: mg.map((x) => x[1].length) },
        { name: 'Approved', color: cssv('--s2'), values: mg.map((x) => x[1].filter(PRED.approved).length) },
        { name: 'Execution Completed', color: cssv('--s3'), values: mg.map((x) => x[1].filter(PRED.execDone).length) },
      ],
      onClick: (ci, si) => { const [m, l] = mg[ci]; const k = mkeys[Math.max(0, si)]; openTickets(`${m} · ${si === 2 ? 'Execution Completed' : si === 1 ? 'Approved' : 'Created'}${sfx}`, l.filter(PRED[k])); },
    });
  }

  function renderTat(list) {
    const sfx = filterSuffix();
    const sel = (fn) => () => list.filter(fn);
    // Stage pairs
    const pairs = [
      ['Approval', 'Approved', 'approved', 'Approval Pending', 'pendAppr'],
      ['Execution', 'Executed', 'execDone', 'Execution Pending', 'execPending'],
      ['Execution approval', 'Execution Approved', 'execAppr', 'Execution Approval Pending', 'execApprPending'],
    ];
    $('#tatPairs').innerHTML = pairs.map(([h, dl, dk, pl, pk]) => {
      const d = list.filter(PRED[dk]).length, p = list.filter(PRED[pk]).length, tot = d + p;
      return `<div class="pair"><h4>${h}</h4><div class="row">
        <div class="cell"><small>${dl}</small><div class="v">${N(d, dl + sfx, sel(PRED[dk]))}</div></div>
        <div class="cell"><small>${pl}</small><div class="v">${N(p, pl + sfx, sel(PRED[pk]))}</div></div></div>
        <div class="split">${tot ? `<i style="width:${pct(d, tot)}%;background:var(--s3)"></i><i style="flex:1;background:var(--warn)"></i>` : ''}</div>
        <div class="cap">${fpct(pct(d, tot))} done · ${fpct(pct(p, tot))} pending</div></div>`;
    }).join('');

    // TAT compliance cards
    const cards = [
      ['Approved', 'approved', 'apprIn', `≤ ${TAT.approval} days from creation`],
      ['Approval Pending', 'pendAppr', 'apprIn', `open, ${TAT.approval}-day TAT`],
      ['Execution Completed', 'execDone', 'execIn', `≤ ${TAT.execution} days from approval`],
      ['Execution Pending', 'execPending', 'execIn', `open, ${TAT.execution}-day TAT`],
      ['Completed (Execution Approved)', 'execAppr', 'valIn', `≤ ${TAT.validation} days from execution`],
      ['Execution Approval Pending', 'execApprPending', 'valIn', `open, ${TAT.validation}-day TAT`],
    ];
    $('#tatCards').innerHTML = cards.map(([title, k, fld, rule]) => {
      const base = list.filter(PRED[k]);
      const inL = () => base.filter((t) => t[fld] === true), outL = () => base.filter((t) => t[fld] === false);
      const i = base.filter((t) => t[fld] === true).length, o = base.filter((t) => t[fld] === false).length, tot = i + o;
      return `<div class="tatc"><div class="top"><h4>${title}</h4><span class="tot">Total ${N(base.length, title + sfx, () => base)}</span></div>
        <div class="io"><div class="in"><small>In TAT</small><div class="v">${N(i, `${title} · In TAT${sfx}`, inL)}</div></div>
        <div class="out"><small>Out of TAT</small><div class="v">${N(o, `${title} · Out of TAT${sfx}`, outL)}</div></div></div>
        <div class="meter">${tot ? `<i style="width:${pct(i, tot)}%;background:var(--good)"></i><i style="flex:1;background:var(--bad)"></i>` : ''}</div>
        <div class="pct"><b>${fpct(pct(i, tot))}</b> within TAT · ${rule}</div></div>`;
    }).join('');

    // Average days
    const A = [
      ['Approved', 'done', 'approved', (t) => t.apprAge, 'Creation → approval'],
      ['Execution Completed', 'done', 'execDone', (t) => t.resAge, 'Approval → execution'],
      ['Completed', 'done', 'execAppr', (t) => t.resDays, 'Creation → execution, validated tickets'],
      ['Pending Approval', 'pend', 'pendAppr', (t) => t.apprAge, 'Days waiting for ZRM'],
      ['Execution Pending', 'pend', 'execPending', (t) => t.resAge, 'Days since approval'],
      ['Execution Approval Pending', 'pend', 'execApprPending', (t) => t.valDays, 'Days since execution'],
    ];
    $('#avgCards').innerHTML = A.map(([title, cls, k, fn, sub]) => {
      const base = list.filter(PRED[k]); const v = avg(base.map(fn));
      const sorted = () => base.slice().sort((x, y) => (fn(y) || 0) - (fn(x) || 0));
      return `<div class="avgc ${cls}"><h4>${title}</h4><div class="v">${N(base.length, `${title} · sorted by days${sfx}`, sorted, f1(v))}<small>days</small></div><div class="s">${sub} · ${fmt(base.length)} tickets</div></div>`;
    }).join('');

    // Ageing buckets (open tickets)
    const open = list.filter((t) => t.openStage);
    const stages = [['Pending Approval', cssv('--s1')], ['Execution Pending', cssv('--s2')], ['Exec. Approval Pending', cssv('--s3')]];
    const buckets = [['0–2 d', 0, 2], ['3–7 d', 3, 7], ['8–15 d', 8, 15], ['16–30 d', 16, 30], ['31–60 d', 31, 60], ['60+ d', 61, 1e9]];
    const inB = (t, b) => t.openDays != null && t.openDays >= b[1] && t.openDays <= b[2];
    barChart($('#chAgeing'), {
      categories: buckets.map((b) => b[0]), stacked: true, height: 300,
      series: stages.map(([s, c]) => ({ name: s, color: c, values: buckets.map((b) => open.filter((t) => t.openStage === s && inB(t, b)).length) })),
      onClick: (ci, si) => { const b = buckets[ci]; const l = open.filter((t) => inB(t, b) && (si < 0 || t.openStage === stages[si][0])); openTickets(`Open tickets ageing ${b[0]}${si >= 0 ? ' · ' + stages[si][0] : ''}${sfx}`, l.sort((x, y) => y.openDays - x.openDays)); },
    });
    // Day-wise pending
    const days = []; for (let d = 0; d <= 30; d++) days.push(String(d)); days.push('30+');
    const dayOf = (t) => (t.openDays == null ? null : t.openDays > 30 ? '30+' : String(Math.max(0, t.openDays)));
    barChart($('#chDaywise'), {
      categories: days, stacked: true, height: 300, noRotate: true, showLabels: false,
      series: stages.map(([s, c]) => ({ name: s, color: c, values: days.map((d) => open.filter((t) => t.openStage === s && dayOf(t) === d).length) })),
      onClick: (ci, si) => { const d = days[ci]; const l = open.filter((t) => dayOf(t) === d && (si < 0 || t.openStage === stages[si][0])); openTickets(`Pending ${d} day(s)${si >= 0 ? ' · ' + stages[si][0] : ''}${sfx}`, l); },
    });
    // Month-wise TAT compliance
    const appl = list.filter((t) => !t.rej && (t.apprIn != null));
    const mg = Array.from(groupBy(appl, 'month').entries()).sort((x, y) => monthKey(x[0]) - monthKey(y[0]));
    barChart($('#chTatMonth'), {
      categories: mg.map((x) => x[0]), stacked: true, height: 300,
      subLabels: mg.map((x) => fpct(pct(x[1].filter((t) => !t.anyBreach).length, x[1].length)) + ' in TAT'),
      series: [
        { name: 'Within TAT (all stages so far)', color: cssv('--good'), values: mg.map((x) => x[1].filter((t) => !t.anyBreach).length) },
        { name: 'Breached at least one stage', color: cssv('--bad'), values: mg.map((x) => x[1].filter((t) => t.anyBreach).length) },
      ],
      onClick: (ci, si) => { const [m, l] = mg[ci]; openTickets(`${m} · ${si === 1 ? 'TAT breached' : si === 0 ? 'Within TAT' : 'All'}${sfx}`, si < 0 ? l : l.filter((t) => (si === 1 ? t.anyBreach : !t.anyBreach))); },
    });
    // ZRM breaches
    const bk = [['Approval breach', 'apprIn', cssv('--s1')], ['Execution breach', 'execIn', cssv('--s2')], ['Exec. approval breach', 'valIn', cssv('--s3')]];
    const zb = Array.from(groupBy(list, 'zrm').entries()).map(([z, l]) => ({ z, l, v: bk.map(([, f]) => l.filter((t) => t[f] === false).length) }))
      .map((x) => ({ ...x, tot: x.v.reduce((a, b) => a + b, 0) })).filter((x) => x.tot).sort((a, b) => b.tot - a.tot);
    barChart($('#chZrmBreach'), {
      categories: zb.map((x) => x.z), horizontal: true, stacked: true,
      series: bk.map(([n, , c], i) => ({ name: n, color: c, values: zb.map((x) => x.v[i]) })),
      onClick: (ci, si) => { const x = zb[ci]; const l = si < 0 ? x.l.filter((t) => t.anyBreach) : x.l.filter((t) => t[bk[si][1]] === false); openTickets(`${x.z} · ${si < 0 ? 'TAT breaches' : bk[si][0]}${sfx}`, l); },
    });

    // Summary tables
    const numCols = [
      ['total', 'Total'], ['approved', 'Approved'], ['pendAppr', 'Appr. Pending'], ['rej', 'Rejected'], ['apprRate', 'Approval %'],
      ['execDone', 'Exec. Done'], ['execPending', 'Exec. Pending'], ['execAppr', 'Exec. Approved'], ['execApprPending', 'Exec. Appr. Pending'], ['execRate', 'Exec. Rate'], ['anyBreach', 'TAT Breached'],
    ];
    const mk = (key, extra) => Array.from(groupBy(list, key).entries()).map(([name, l]) => {
      const a = agg(l); const r = { name, _l: l, ...a };
      if (extra) extra.forEach(([k]) => { r[k] = mode(l.reduce((o, t) => (bump(o, t[k]), o), {})); });
      return r;
    });
    const tcols = (first, extra) => [{ k: 'name', label: first, type: 'text' }, ...(extra || []).map(([k, l]) => ({ k, label: l, type: 'text' })),
      ...numCols.map(([k, l]) => ({ k, label: l, type: k.endsWith('Rate') ? 'pct' : 'num', drill: k.endsWith('Rate') ? null : (r) => [`${r.name || 'Total'} · ${LABEL[k] || l}${sfx}`, () => r._l.filter(PRED[k])] }))];
    const footRow = (rows) => { const all = rows.flatMap((r) => r._l); return { name: 'Total', _l: all, ...agg(all) }; };
    const zr = mk('zrm'); setTable('tblZrm', tcols('ZRM'), zr, { sort: 'total', foot: footRow(zr) });
    const ar = mk('aom', [['zrm']]); setTable('tblAom', tcols('AOM', [['zrm', 'ZRM']]), ar, { sort: 'total', foot: footRow(ar) });
    const vr = mk('vmKey', [['aom'], ['zrm'], ['region']]).map((r) => ({ ...r, name: S.vmLabel[r.name] || r.name }));
    setTable('tblVm', tcols('VM', [['aom', 'AOM'], ['zrm', 'ZRM'], ['region', 'Region']]), vr, { sort: 'total', foot: footRow(vr) });
  }

  function invAgg(rows) {
    const a = { alloc: 0, dep: 0, rem: 0 };
    rows.forEach((r) => { a.alloc += r.alloc; a.dep += r.dep; a.rem += r.rem; });
    a.util = pct(a.dep, a.alloc);
    return a;
  }

  function renderInventory() {
    const rows = fI();
    const sfx = filterSuffix().replace(/^ · /, ' · ');
    const a = invAgg(rows);
    const vms = new Set(rows.map((r) => r.vmKey)).size, prods = new Set(rows.map((r) => r.product)).size;
    const over = rows.filter((r) => r.rem < 0);
    const allR = () => rows;
    $('#invNote').classList.toggle('hidden', !S.f.month);
    $('#kpiInv').innerHTML = [
      { title: 'Total Inventory', value: N(a.alloc, 'Inventory' + sfx, allR, null, 'inv'), accent: 'var(--s1)', sub: `${fmt(vms)} VMs · ${fmt(prods)} products` },
      { title: 'Total Deployed', value: N(a.dep, 'Deployed inventory' + sfx, () => rows.filter((r) => r.dep > 0), null, 'inv'), accent: 'var(--s3)', sub: `${fpct(a.util)} of inventory` },
      { title: 'Balance', value: N(a.rem, 'Balance with VMs' + sfx, () => rows.filter((r) => r.rem !== 0), null, 'inv'), accent: 'var(--s2)', sub: over.length ? `${fmt(over.length)} VM-product lines over-deployed (negative balance)` : 'Stock still with VMs' },
      { title: 'Utilized %', value: N(a.alloc, 'Inventory utilization' + sfx, allR, fpct(a.util), 'inv'), accent: 'var(--brand)', bar: a.util, sub: 'Deployed ÷ total inventory' },
    ].map(kpiTile).join('');

    // ZRM chart
    const zg = Array.from(groupBy(rows, 'zrm').entries()).map(([z, l]) => ({ z, l, ...invAgg(l) })).sort((x, y) => y.alloc - x.alloc);
    barChart($('#chInvZrm'), {
      categories: zg.map((x) => x.z), height: 340, subLabels: zg.map((x) => fpct(x.util)),
      series: [
        { name: 'Inventory', color: cssv('--s1'), values: zg.map((x) => x.alloc) },
        { name: 'Deployed', color: cssv('--s3'), values: zg.map((x) => x.dep) },
        { name: 'Balance', color: cssv('--s2'), values: zg.map((x) => Math.max(0, x.rem)) },
      ],
      onClick: (ci) => openInventory(`${zg[ci].z} · inventory${sfx}`, zg[ci].l),
    });

    // Demand vs balance (open demand ignores Month filter, like inventory)
    const pendT = fTnoMonth().filter((t) => t.execPending);
    const demand = {}; pendT.forEach((t) => { demand[t.product] = (demand[t.product] || 0) + t.issues; });
    const pg = Array.from(groupBy(rows, 'product').entries()).map(([p, l]) => ({ p, l, ...invAgg(l), d: demand[p] || 0 }));
    Object.keys(demand).forEach((p) => { if (!pg.find((x) => x.p === p) && !S.f.product) pg.push({ p, l: [], alloc: 0, dep: 0, rem: 0, util: 0, d: demand[p] }); });
    pg.forEach((x) => { x.gap = x.rem - x.d; });
    const pd = pg.filter((x) => x.d || x.rem > 0).sort((x, y) => x.gap - y.gap);
    barChart($('#chDemand'), {
      categories: pd.map((x) => x.p), horizontal: true,
      series: [{ name: 'Balance with VMs', color: cssv('--s2'), values: pd.map((x) => Math.max(0, x.rem)) }, { name: 'Open demand (pending execution)', color: cssv('--s1'), values: pd.map((x) => x.d) }],
      onClick: (ci, si) => { const x = pd[ci]; if (si === 1) openTickets(`${x.p} · approved, pending execution${filterSuffix()}`, pendT.filter((t) => t.product === x.p)); else openInventory(`${x.p} · inventory${sfx}`, x.l); },
    });

    // Product utilization
    const pu = pg.filter((x) => x.alloc > 0).sort((x, y) => x.util - y.util);
    barChart($('#chProdUtil'), {
      categories: pu.map((x) => x.p), horizontal: true, rowHeight: 24, legend: false,
      series: [{ name: 'Utilized %', color: cssv('--brand'), values: pu.map((x) => x.util) }],
      fmt: (v) => fpct(v), axisFmt: (v) => Math.round(v) + '%', labelFmt: (ci) => `${fpct(pu[ci].util)}  (${fmt(pu[ci].dep)}/${fmt(pu[ci].alloc)})`,
      onClick: (ci) => openInventory(`${pu[ci].p} · inventory${sfx}`, pu[ci].l),
    });

    // VM utilization bands
    const vg = Array.from(groupBy(rows, 'vmKey').entries()).map(([k, l]) => ({ k, l, ...invAgg(l) }));
    const bands = [['No stock', (x) => x.alloc <= 0], ['0%', (x) => x.alloc > 0 && x.dep <= 0], ['1–25%', (x) => x.alloc > 0 && x.dep > 0 && x.util <= 25], ['26–50%', (x) => x.util > 25 && x.util <= 50],
      ['51–75%', (x) => x.util > 50 && x.util <= 75], ['76–99%', (x) => x.util > 75 && x.util < 100], ['100%+', (x) => x.alloc > 0 && x.util >= 100]];
    const bandOf = (x) => bands.findIndex(([, f]) => f(x));
    barChart($('#chVmBands'), {
      categories: bands.map((b) => b[0]), height: 220, legend: false,
      series: [{ name: 'VMs', color: cssv('--s7'), values: bands.map((_, i) => vg.filter((x) => bandOf(x) === i).length) }],
      onClick: (ci) => openInventory(`VMs with utilization ${bands[ci][0]}${sfx}`, vg.filter((x) => bandOf(x) === ci).flatMap((x) => x.l)),
    });
    const idle = vg.map((x) => ({ ...x, idle: x.l.reduce((s, r) => s + Math.max(0, r.rem), 0) })).filter((x) => x.idle > 0).sort((x, y) => y.idle - x.idle).slice(0, 10);
    barChart($('#chIdle'), {
      categories: idle.map((x) => S.vmLabel[x.k] || x.k), horizontal: true, rowHeight: 24, legend: false,
      series: [{ name: 'Balance', color: cssv('--s2'), values: idle.map((x) => x.idle) }],
      labelFmt: (ci) => `${fmt(idle[ci].idle)} units · ${fpct(idle[ci].util)} used`,
      onClick: (ci) => openInventory(`${S.vmLabel[idle[ci].k] || idle[ci].k} · inventory${sfx}`, idle[ci].l),
    });

    // Product table
    const prodRows = pg.map((x) => ({ name: x.p, _l: x.l, alloc: x.alloc, dep: x.dep, rem: x.rem, util: x.util, d: x.d, gap: x.gap, holders: new Set(x.l.filter((r) => r.rem > 0).map((r) => r.vmKey)).size }));
    const invDrill = (k, lab) => (r) => [`${r.name} · ${lab}${sfx}`, () => (k === 'dep' ? r._l.filter((x) => x.dep > 0) : k === 'rem' ? r._l.filter((x) => x.rem !== 0) : r._l), 'inv'];
    const pt = prodRows.reduce((o, r) => { o.alloc += r.alloc; o.dep += r.dep; o.rem += r.rem; o.d += r.d; o._l = o._l.concat(r._l); return o; }, { name: 'Total', alloc: 0, dep: 0, rem: 0, d: 0, _l: [] });
    pt.util = pct(pt.dep, pt.alloc); pt.gap = pt.rem - pt.d; pt.holders = new Set(pt._l.filter((r) => r.rem > 0).map((r) => r.vmKey)).size;
    setTable('tblProd', [
      { k: 'name', label: 'Product', type: 'text' },
      { k: 'alloc', label: 'Total Inventory', type: 'num', drill: invDrill('alloc', 'inventory') },
      { k: 'dep', label: 'Deployed', type: 'num', drill: invDrill('dep', 'deployed') },
      { k: 'rem', label: 'Balance', type: 'num', drill: invDrill('rem', 'balance') },
      { k: 'util', label: 'Utilized %', type: 'pct' },
      { k: 'd', label: 'Open Demand', type: 'num', drill: (r) => [`${r.name} · approved, pending execution${filterSuffix()}`, () => pendT.filter((t) => r.name === 'Total' || t.product === r.name)] },
      { k: 'gap', label: 'Balance − Demand', type: 'gap' },
      { k: 'holders', label: 'VMs holding stock', type: 'plain' },
    ], prodRows, { sort: 'alloc', foot: pt });

    // VM x product table
    const vp = rows.map((r) => ({ name: r.vm, region: r.region, aom: r.aom, zrm: r.zrm, product: r.product, alloc: r.alloc, dep: r.dep, rem: r.rem, util: pct(r.dep, r.alloc), _l: [r],
      status: r.rem < 0 ? 'Over-deployed' : r.alloc > 0 && r.dep === 0 ? 'Not used' : r.alloc > 0 && r.rem === 0 ? 'Fully used' : r.alloc === 0 ? 'No stock' : 'In use' }));
    const vt = { name: 'Total', ...invAgg(rows), _l: rows }; vt.util = pct(vt.dep, vt.alloc);
    setTable('tblVmProd', [
      { k: 'name', label: 'VM Name', type: 'text' }, { k: 'region', label: 'Region', type: 'text' }, { k: 'aom', label: 'AOM', type: 'text' }, { k: 'zrm', label: 'ZRM', type: 'text' },
      { k: 'product', label: 'Product', type: 'text' },
      { k: 'alloc', label: 'Inventory', type: 'num', drill: (r) => [`${r.name}${r.product ? ' · ' + r.product : ''}`, () => r._l, 'inv'] },
      { k: 'dep', label: 'Deployed', type: 'plain' }, { k: 'rem', label: 'Balance', type: 'plain' },
      { k: 'util', label: 'Utilized %', type: 'pct' }, { k: 'status', label: 'Status', type: 'status' },
    ], vp, { sort: 'rem', foot: vt });
  }


  // ------------------------------------------------------------------ inventory requirement
  // Open tickets that still need product: APPROVED (+ PENDING_APPROVAL unless "Approved only").
  function computeRequirement(tl, il) {
    const open = (tl || fT()).filter((t) => (t.execPending || (S.reqScope === 'all' && t.pendAppr)) && !(S.reqDup === 'exclude' && t.dup));
    const inv = il || fI();
    const key = (vm, p) => vm + '\u0001' + p;
    const vp = new Map(); // VM x product
    const cell = (vmKey, product) => {
      const k = key(vmKey, product);
      if (!vp.has(k)) vp.set(k, { vmKey, product, tickets: [], inv: [], req: 0, bal: 0, region: {}, aom: {}, zrm: {}, code: {} });
      return vp.get(k);
    };
    open.forEach((t) => { const c = cell(t.vmKey, t.product); c.tickets.push(t); c.req += t.issues; bump(c.code, t.vmCode); bump(c.region, t.region); bump(c.aom, t.aom); bump(c.zrm, t.zrm); });
    inv.forEach((r) => { const c = cell(r.vmKey, r.product); c.inv.push(r); c.bal += Math.max(0, r.rem); bump(c.code, r.code); bump(c.region, r.region); bump(c.aom, r.aom); bump(c.zrm, r.zrm); });
    const cells = Array.from(vp.values()).map((c) => {
      const short = Math.max(0, c.req - c.bal), surplus = Math.max(0, c.bal - c.req);
      return { ...c, short, surplus, vmCode: mode(c.code), region: mode(c.region), aom: mode(c.aom), zrm: mode(c.zrm), vm: S.vmLabel[c.vmKey] || c.vmKey };
    });
    const prod = new Map();
    cells.forEach((c) => {
      if (!prod.has(c.product)) prod.set(c.product, { name: c.product, cells: [], req: 0, bal: 0, short: 0, surplus: 0, qPend: 0, qExec: 0, nT: 0 });
      const p = prod.get(c.product);
      p.cells.push(c); p.req += c.req; p.bal += c.bal; p.short += c.short; p.surplus += c.surplus; p.nT += c.tickets.length;
      c.tickets.forEach((t) => { if (t.pendAppr) p.qPend += t.issues; else p.qExec += t.issues; });
    });
    const products = Array.from(prod.values()).filter((p) => p.req > 0 || p.bal > 0).map((p) => {
      p.net = p.bal - p.req;
      p.cover = p.req ? pct(p.req - p.short, p.req) : 100;
      p.status = p.short === 0 ? 'Covered' : p.net < 0 ? 'Procure' : 'Rebalance';
      p.procure = Math.max(0, -p.net);
      return p;
    });
    return { open, inv, cells, products };
  }

  function renderRequirement() {
    const R = (S.req = computeRequirement());
    const sfx = filterSuffix();
    const scopeTxt = S.reqScope === 'all' ? 'approved + pending approval' : 'approved only';
    const T = R.products.reduce((a, p) => { a.req += p.req; a.bal += p.bal; a.short += p.short; a.surplus += p.surplus; a.procure += p.procure; a.qPend += p.qPend; a.qExec += p.qExec; a.nT += p.nT; return a; },
      { req: 0, bal: 0, short: 0, surplus: 0, procure: 0, qPend: 0, qExec: 0, nT: 0 });
    const cover = T.req ? pct(T.req - T.short, T.req) : 100;
    const shortCells = R.cells.filter((c) => c.short > 0);
    const allOpen = () => R.open;
    const ticketsOf = (cells) => cells.flatMap((c) => c.tickets);
    const invOf = (cells) => cells.flatMap((c) => c.inv);
    const procureProds = R.products.filter((p) => p.procure > 0);
    $('#kpiReq').innerHTML = [
      { title: 'Open Tickets to Execute', value: N(R.open.length, `Open tickets (${scopeTxt})${sfx}`, allOpen), accent: 'var(--s1)', sub: `${fmt(new Set(R.open.map((t) => t.vmKey)).size)} VMs · ${scopeTxt}` },
      { title: 'Inventory Required', value: N(T.req, `Open tickets (${scopeTxt})${sfx}`, allOpen), accent: 'var(--s2)', sub: `Approved ${fmt(T.qExec)} · Pending approval ${fmt(T.qPend)}` },
      { title: 'Available with VMs', value: N(T.bal, 'Balance with VMs' + sfx, () => R.inv.filter((r) => r.rem > 0), null, 'inv'), accent: 'var(--s3)', sub: `${fpct(pct(T.bal, T.req))} of requirement` },
      { title: 'Short at VM Level', value: N(T.short, 'Tickets where the VM is short of stock' + sfx, () => ticketsOf(shortCells)), accent: 'var(--bad)', sub: `${fmt(shortCells.length)} VM-product combinations short` },
      { title: 'To Procure (Total Gap)', value: N(T.procure, 'Products where total stock is below requirement' + sfx, () => ticketsOf(procureProds.flatMap((p) => p.cells))), accent: 'var(--warn)', sub: `${fmt(procureProds.length)} product(s) short overall · rest can be rebalanced` },
      { title: 'Requirement Coverage', value: N(T.req, `Open tickets (${scopeTxt})${sfx}`, allOpen, fpct(cover)), accent: 'var(--brand)', bar: cover, sub: 'Share of requirement VMs already hold' },
    ].map(kpiTile).join('');

    // Product chart: required vs available, largest gap first
    const pc = R.products.filter((p) => p.req > 0).sort((a, b) => b.short - a.short || a.net - b.net);
    barChart($('#chReqProd'), {
      categories: pc.map((p) => p.name), horizontal: true,
      series: [{ name: 'Required', color: cssv('--s1'), values: pc.map((p) => p.req) }, { name: 'Available with VMs', color: cssv('--s3'), values: pc.map((p) => p.bal) }],
      subLabels: pc.map((p) => (p.net < 0 ? `Gap ${fmt(-p.net)}` : `Surplus ${fmt(p.net)}`)),
      onClick: (ci, si) => { const p = pc[ci]; if (si === 1) openInventory(`${p.name} · balance with VMs${sfx}`, invOf(p.cells).filter((r) => r.rem > 0)); else openTickets(`${p.name} · open tickets (${scopeTxt})${sfx}`, ticketsOf(p.cells)); },
    });
    // ZRM chart
    const zg = Array.from(groupBy(R.cells.filter((c) => c.req > 0), 'zrm').entries())
      .map(([z, cs]) => ({ z, cs, req: cs.reduce((a, c) => a + c.req, 0), short: cs.reduce((a, c) => a + c.short, 0) })).sort((a, b) => b.short - a.short || b.req - a.req);
    barChart($('#chReqZrm'), {
      categories: zg.map((x) => x.z), horizontal: true,
      series: [{ name: 'Required', color: cssv('--s1'), values: zg.map((x) => x.req) }, { name: 'Short at VM level', color: cssv('--s2'), values: zg.map((x) => x.short) }],
      onClick: (ci, si) => { const x = zg[ci]; openTickets(`${x.z} · ${si === 1 ? 'tickets where VM is short' : 'open tickets'}${sfx}`, ticketsOf(si === 1 ? x.cs.filter((c) => c.short > 0) : x.cs)); },
    });

    // Product table
    const prow = R.products.map((p) => ({ ...p, _cells: p.cells }));
    const pfoot = { name: 'Total', ...T, net: T.bal - T.req, cover, _cells: R.cells, nT: R.open.length };
    const tD = (lab, fn) => (r) => [`${r.name} · ${lab}${sfx}`, () => ticketsOf(fn(r._cells))];
    setTable('tblReqProd', [
      { k: 'name', label: 'Product', type: 'text' },
      { k: 'nT', label: 'Open Tickets', type: 'num', drill: tD('open tickets', (cs) => cs) },
      { k: 'qPend', label: 'Qty · Pending Approval', type: 'num', drill: (r) => [`${r.name} · pending approval${sfx}`, () => ticketsOf(r._cells).filter((t) => t.pendAppr)] },
      { k: 'qExec', label: 'Qty · Approved', type: 'num', drill: (r) => [`${r.name} · approved, pending execution${sfx}`, () => ticketsOf(r._cells).filter((t) => t.execPending)] },
      { k: 'req', label: 'Total Required', type: 'num', drill: tD('open tickets', (cs) => cs) },
      { k: 'bal', label: 'Available with VMs', type: 'num', drill: (r) => [`${r.name} · balance with VMs${sfx}`, () => invOf(r._cells).filter((x) => x.rem > 0), 'inv'] },
      { k: 'net', label: 'Available − Required', type: 'gap' },
      { k: 'short', label: 'Short at VM Level', type: 'short', drill: tD('tickets where VM is short', (cs) => cs.filter((c) => c.short > 0)) },
      { k: 'surplus', label: 'Surplus at Other VMs', type: 'num', drill: (r) => [`${r.name} · VMs holding more than they need${sfx}`, () => invOf(r._cells.filter((c) => c.surplus > 0)).filter((x) => x.rem > 0), 'inv'] },
      { k: 'cover', label: 'Coverage %', type: 'pct' },
      { k: 'status', label: 'Action', type: 'status' },
    ], prow, { sort: 'short', foot: pfoot });

    // VM x product table (only where there is a requirement)
    const vrows = R.cells.filter((c) => c.req > 0).map((c) => ({
      name: c.vm, vmCode: c.vmCode, region: c.region, aom: c.aom, zrm: c.zrm, product: c.product, nT: c.tickets.length, req: c.req, bal: c.bal, short: c.short, _c: c,
      cover: pct(Math.min(c.req, c.bal), c.req), status: c.short === 0 ? 'Covered' : c.bal <= 0 ? 'No stock at VM' : 'Partly covered',
    }));
    const vfoot = { name: 'Total', nT: vrows.reduce((a, r) => a + r.nT, 0), req: T.req, bal: vrows.reduce((a, r) => a + r.bal, 0), short: T.short, cover, _all: true };
    setTable('tblReqVm', [
      { k: 'name', label: 'VM Name', type: 'text' }, { k: 'vmCode', label: 'VM Code', type: 'text' }, { k: 'region', label: 'Region', type: 'text' }, { k: 'aom', label: 'AOM', type: 'text' }, { k: 'zrm', label: 'ZRM', type: 'text' },
      { k: 'product', label: 'Product', type: 'text' },
      { k: 'nT', label: 'Open Tickets', type: 'num', drill: (r) => [`${r.name}${r.product ? ' · ' + r.product : ''} · open tickets`, () => (r._all ? R.open : r._c.tickets)] },
      { k: 'req', label: 'Required', type: 'plain' },
      { k: 'bal', label: 'Available', type: 'num', drill: (r) => [`${r.name}${r.product ? ' · ' + r.product : ''} · balance`, () => (r._all ? R.inv : r._c.inv), 'inv'] },
      { k: 'short', label: 'Short', type: 'short', drill: (r) => [`${r.name}${r.product ? ' · ' + r.product : ''} · short`, () => (r._all ? ticketsOf(shortCells) : r._c.tickets)] },
      { k: 'cover', label: 'Coverage %', type: 'pct' },
      { k: 'status', label: 'Status', type: 'status' },
    ], vrows, { sort: 'short', foot: vfoot, extra: (shown) => [{ name: 'Store wise requirement', head: STORE_HEAD, rows: storeRequirementRows(shown.map((r) => r._c).filter(Boolean)) }] });
  }

  // One row per VM x product x store, from the open tickets behind each requirement line
  const STORE_HEAD = ['VM Name', 'VM Code', 'Region', 'AOM', 'ZRM', 'Store Code', 'Client Store Code', 'Store Name', 'City', 'State', 'Product',
    'Open Tickets', 'Qty Required', 'Qty Pending Approval', 'Qty Approved', 'Covered from VM Stock', 'Short Qty', 'Store Status',
    'Oldest Ticket Date', 'Oldest Ticket Age (days)', 'Ticket IDs', 'VM Available (this product)', 'VM Short (this product)'];
  // The VM's available stock of a product is shared out across its open tickets:
  // approved tickets first (ready to execute), then oldest first. Whatever is not covered
  // is that store's short, so store rows add up exactly to the VM-level "Short".
  function storeRequirementRows(cells) {
    const ci = S.cols.findIndex((c) => c.toLowerCase() === 'client store code');
    const out = [];
    cells.filter((c) => c.req > 0).forEach((c) => {
      let stock = Math.max(0, c.bal);
      const cover = new Map();
      c.tickets.slice().sort((a, b) => (b.execPending - a.execPending) || String(a.created || '').localeCompare(String(b.created || '')) || String(a.id).localeCompare(String(b.id)))
        .forEach((t) => { const q = Math.min(stock, t.issues); stock -= q; cover.set(t, q); });
      for (const [, ts] of groupBy(c.tickets, (t) => t.storeCode || t.store)) {
        const t0 = ts[0];
        const oldest = ts.map((t) => t.created).filter(Boolean).sort()[0] || null;
        const qP = ts.filter((t) => t.pendAppr).reduce((a, t) => a + t.issues, 0), qA = ts.filter((t) => t.execPending).reduce((a, t) => a + t.issues, 0);
        const req = qP + qA, cov = ts.reduce((a, t) => a + (cover.get(t) || 0), 0), short = req - cov;
        out.push([c.vm, c.vmCode, t0.region, t0.aom, t0.zrm, t0.storeCode, ci >= 0 ? clean(t0.row[ci]) : '', t0.store, t0.city, t0.state, c.product,
          ts.length, req, qP, qA, cov, short, short === 0 ? 'Covered' : cov === 0 ? 'Short' : 'Partly short',
          oldest ? fdate(oldest) : '', oldest ? dayDiff(oldest, S.upto) : '', ts.map((t) => t.id).join(', '), c.bal, c.short]);
      }
    });
    return out.sort((a, b) => String(a[0]).localeCompare(String(b[0])) || String(a[10]).localeCompare(String(b[10])) || b[16] - a[16] || b[12] - a[12]);
  }
  function requirementSheets() {
    const R = S.req || computeRequirement();
    const head = ['Product', 'Open Tickets', 'Qty Pending Approval', 'Qty Approved', 'Total Required', 'Available with VMs', 'Available - Required', 'Short at VM Level', 'Surplus at Other VMs', 'Coverage %', 'Action'];
    const prod = R.products.slice().sort((a, b) => b.short - a.short).map((p) => [p.name, p.nT, p.qPend, p.qExec, p.req, p.bal, p.net, p.short, p.surplus, Math.round(p.cover * 10) / 10, p.status]);
    const vm = R.cells.filter((c) => c.req > 0).sort((a, b) => b.short - a.short).map((c) => [c.vm, c.vmCode, c.region, c.aom, c.zrm, c.product, c.tickets.length, c.req, c.bal, c.short, c.short === 0 ? 'Covered' : c.bal <= 0 ? 'No stock at VM' : 'Partly covered']);
    return [
      { name: 'Requirement by Product', rows: [head, ...prod] },
      { name: 'Requirement by VM', rows: [['VM Name', 'VM Code', 'Region', 'AOM', 'ZRM', 'Product', 'Open Tickets', 'Required', 'Available', 'Short', 'Status'], ...vm] },
      { name: 'Store wise requirement', rows: [STORE_HEAD, ...storeRequirementRows(R.cells)] },
    ];
  }


  // ------------------------------------------------------------------ AI insights & chat
  // Insight items are lists of parts: plain strings, or {v, title, list, disp, kind} numbers
  // that open the matching tickets/inventory when clicked.
  const CREG = [];
  function NC(value, title, getList, display, kind) {
    const shown = display != null ? display : fmt(value);
    if (!value) return `<span class="num zero">${shown}</span>`;
    CREG.push(() => (kind === 'inv' ? openInventory(title, getList()) : openTickets(title, getList())));
    return `<span class="num" data-c="${CREG.length - 1}" title="Open list">${shown}</span>`;
  }
  const partsHtml = (parts, nf) => parts.map((p) => (typeof p === 'string' ? esc(p) : nf(p.v, p.title, p.list, p.disp, p.kind))).join('');
  const partsText = (parts) => parts.map((p) => (typeof p === 'string' ? p : p.disp != null ? p.disp : fmt(p.v))).join('');
  const num1 = (v, title, list, disp, kind) => ({ v, title, list, disp, kind });
  function rank(list, key, k) {
    return Array.from(groupBy(list, key).entries()).map(([name, l]) => ({ name: key === 'vmKey' ? (S.vmLabel[name] || name) : name, key: name, l }))
      .sort((a, b) => b.l.length - a.l.length).slice(0, k);
  }
  const maxOf = (arr) => arr.reduce((m, v) => (v != null && v > m ? v : m), 0);

  function stockTransfers(R) {
    const out = [];
    for (const [p, cs] of groupBy(R.cells, 'product')) {
      const need = cs.filter((c) => c.short > 0).map((c) => ({ c, q: c.short })).sort((a, b) => b.q - a.q);
      const give = cs.filter((c) => c.surplus > 0).map((c) => ({ c, q: c.surplus }));
      for (const n of need) {
        for (const lvl of ['aom', 'zrm', 'region']) {
          if (n.q <= 0) break;
          const donors = give.filter((g) => g.q > 0 && g.c.vmKey !== n.c.vmKey && g.c[lvl] === n.c[lvl] && g.c[lvl] !== 'Unmapped').sort((a, b) => b.q - a.q);
          for (const g of donors) {
            if (n.q <= 0) break;
            const q = Math.min(n.q, g.q);
            out.push({ product: p, from: g.c, to: n.c, q, lvl: { aom: 'Same AOM', zrm: 'Same ZRM', region: 'Same region' }[lvl] });
            n.q -= q; g.q -= q;
          }
        }
      }
    }
    return out.sort((a, b) => b.q - a.q);
  }

  function buildInsights(list, inv) {
    const good = [], bad = [], act = [];
    const out = { good, bad, act, transfers: [], R: null };
    if (!list.length) return out;
    const a = agg(list);
    const F = (fn) => () => list.filter(fn);

    // Approval
    if (a.total >= 20) {
      if (a.apprRate >= 95) good.push({ s: a.apprRate, parts: ['Approval rate is ', num1(a.approved, 'Approved tickets', F(PRED.approved), fpct(a.apprRate)), ' — almost every ticket raised by VMs gets approved.'] });
      else if (a.apprRate < 85) bad.push({ s: 100 - a.apprRate, parts: ['Approval rate is only ', num1(a.approved, 'Approved tickets', F(PRED.approved), fpct(a.apprRate)), '; ', num1(a.rej, 'Rejected tickets', F(PRED.rej)), ' tickets were rejected.'] });
    }
    const apB = list.filter((t) => t.approved);
    if (apB.length >= 20) {
      const inT = apB.filter((t) => t.apprIn).length, p = pct(inT, apB.length), av = avg(apB.map((t) => t.apprAge));
      if (p >= 85) good.push({ s: p, parts: [num1(inT, 'Approved within 2 days', () => apB.filter((t) => t.apprIn), fpct(p)), ` of approvals were done within the ${TAT.approval}-day TAT (average ${f1(av)} days).`] });
      else bad.push({ s: (100 - p) * 2, parts: ['Only ', num1(inT, 'Approved within TAT', () => apB.filter((t) => t.apprIn), fpct(p)), ` of approvals met the ${TAT.approval}-day TAT; `, num1(apB.length - inT, 'Approved late', () => apB.filter((t) => t.apprIn === false)), ` were approved late (average ${f1(av)} days).`] });
    }
    const odA = list.filter((t) => t.pendAppr && t.apprIn === false);
    if (odA.length) {
      const tops = rank(odA, 'zrm', 3);
      bad.push({ s: odA.length * 3, parts: [num1(odA.length, 'Waiting for ZRM approval beyond 2 days', () => odA), ` tickets are waiting for ZRM approval beyond ${TAT.approval} days (oldest ${maxOf(odA.map((t) => t.apprAge))} days). Most are with `,
        ...tops.flatMap((z, i) => [i ? ', ' : '', z.name + ' (', num1(z.l.length, `${z.name} · approval overdue`, () => z.l), ')']), '.'] });
      tops.forEach((z) => act.push({ s: z.l.length * 3, parts: [`ZRM ${z.name}: approve or reject `, num1(z.l.length, `${z.name} · approval overdue`, () => z.l), ` ticket(s) pending beyond ${TAT.approval} days.`] }));
    }
    // Execution
    if (a.approved >= 20) {
      if (a.execRate >= 75) good.push({ s: a.execRate, parts: ['Execution rate is ', num1(a.execDone, 'Execution done', F(PRED.execDone), fpct(a.execRate)), ` — ${fmt(a.execDone)} of ${fmt(a.approved)} approved tickets are deployed.`] });
      else bad.push({ s: (100 - a.execRate) * 2, parts: ['Execution rate is only ', num1(a.execDone, 'Execution done', F(PRED.execDone), fpct(a.execRate)), '; ', num1(a.execPending, 'Execution pending', F(PRED.execPending)), ' approved tickets are still not deployed.'] });
      const ex = list.filter((t) => t.execDone), inT = ex.filter((t) => t.execIn).length, p = pct(inT, ex.length);
      if (ex.length >= 20) {
        if (p >= 80) good.push({ s: p, parts: [num1(inT, 'Executed within TAT', () => ex.filter((t) => t.execIn), fpct(p)), ` of executions happened within ${TAT.execution} days of approval.`] });
        else bad.push({ s: 100 - p, parts: ['Only ', num1(inT, 'Executed within TAT', () => ex.filter((t) => t.execIn), fpct(p)), ` of executions met the ${TAT.execution}-day TAT (average ${f1(avg(ex.map((t) => t.resAge)))} days from approval).`] });
      }
    }
    const odE = list.filter((t) => t.execPending && t.execIn === false);
    if (odE.length) {
      bad.push({ s: odE.length * 2, parts: [num1(odE.length, 'Not executed beyond 15 days', () => odE), ` approved tickets are not executed beyond ${TAT.execution} days (average ${f1(avg(odE.map((t) => t.resAge)))} days since approval, oldest ${maxOf(odE.map((t) => t.resAge))}).`] });
      rank(odE, 'vmKey', 5).forEach((v) => act.push({ s: v.l.length * 2, parts: [`VM ${v.name} (AOM ${v.l[0].aom}): deploy `, num1(v.l.length, `${v.name} · execution overdue`, () => v.l), ` overdue ticket(s), oldest ${maxOf(v.l.map((t) => t.resAge))} days.`] }));
    }
    const odV = list.filter((t) => t.execApprPending && t.valIn === false);
    if (odV.length) {
      const tops = rank(odV, 'aom', 3);
      bad.push({ s: odV.length * 1.5, parts: [num1(odV.length, 'Execution approval overdue', () => odV), ` executions are waiting for AOM approval beyond ${TAT.validation} days. Most are with `, ...tops.flatMap((z, i) => [i ? ', ' : '', z.name + ' (', num1(z.l.length, `${z.name} · execution approval overdue`, () => z.l), ')']), '.'] });
      tops.forEach((z) => act.push({ s: z.l.length * 1.5, parts: [`AOM ${z.name}: check and approve `, num1(z.l.length, `${z.name} · execution approval overdue`, () => z.l), ` execution(s) pending beyond ${TAT.validation} days.`] }));
    }
    // ZRM comparison
    const zs = Array.from(groupBy(list, 'zrm').entries()).map(([z, l]) => ({ z, l, ...agg(l) })).filter((x) => x.approved >= 50 && x.z !== 'Unassigned').sort((x, y) => y.execRate - x.execRate);
    if (zs.length >= 3) {
      const b = zs[0], w = zs[zs.length - 1];
      good.push({ s: b.execRate, parts: [`ZRM ${b.z} leads on execution: `, num1(b.execDone, `${b.z} · execution done`, () => b.l.filter(PRED.execDone), fpct(b.execRate)), ' of approved tickets deployed.'] });
      if (w.execRate < b.execRate - 10) bad.push({ s: (b.execRate - w.execRate) * 1.5, parts: [`ZRM ${w.z} trails at `, num1(w.execDone, `${w.z} · execution done`, () => w.l.filter(PRED.execDone), fpct(w.execRate)), ' execution rate, with ', num1(w.execPending, `${w.z} · execution pending`, () => w.l.filter(PRED.execPending)), ' tickets still to deploy.'] });
    }
    // Month trend (approval TAT compliance)
    const months = Array.from(groupBy(list.filter((t) => t.approved), 'month').entries()).filter(([, l]) => l.length >= 30).sort((x, y) => monthKey(x[0]) - monthKey(y[0]));
    if (months.length >= 2) {
      const [m1, l1] = months[months.length - 2], [m2, l2] = months[months.length - 1];
      const p1 = pct(l1.filter((t) => t.apprIn).length, l1.length), p2 = pct(l2.filter((t) => t.apprIn).length, l2.length);
      if (p2 - p1 >= 5) good.push({ s: p2 - p1, parts: [`Approval TAT compliance improved from ${fpct(p1)} in ${m1} to `, num1(l2.length, `${m2} · approved`, () => l2, fpct(p2)), ` in ${m2}.`] });
      else if (p1 - p2 >= 5) bad.push({ s: (p1 - p2) * 2, parts: [`Approval TAT compliance dropped from ${fpct(p1)} in ${m1} to `, num1(l2.length, `${m2} · approved`, () => l2, fpct(p2)), ` in ${m2}.`] });
    }
    // Rejections by VM
    const rv = Array.from(groupBy(list, 'vmKey').entries()).map(([k, l]) => ({ name: S.vmLabel[k] || k, l, r: l.filter((t) => t.rej) }))
      .filter((x) => x.l.length >= 10 && pct(x.r.length, x.l.length) >= 20).sort((x, y) => y.r.length - x.r.length);
    if (rv.length) {
      bad.push({ s: rv.length * 4, parts: [`${rv.length} VM(s) have 20% or more of their tickets rejected, which points to ticket-quality issues.`] });
      rv.slice(0, 3).forEach((x) => act.push({ s: x.r.length * 2, parts: [`Coach VM ${x.name} on ticket quality: `, num1(x.r.length, `${x.name} · rejected`, () => x.r), ` of ${fmt(x.l.length)} tickets were rejected.`] }));
    }
    if (a.dup >= 5 && pct(a.dup, a.total) >= 1) act.push({ s: a.dup, parts: ['Close duplicate tickets: ', num1(a.dup, 'Duplicate tickets', F((t) => t.dup)), ' are flagged as duplicates and inflate pending counts and stock requirement.'] });
    const unm = list.filter((t) => t.region === 'Unmapped');
    if (unm.length) act.push({ s: unm.length / 2, parts: ['Update the Zone for ', num1(unm.length, 'Tickets without Zone', () => unm), ' tickets with no Region, so they show up correctly in region views.'] });

    // Inventory
    const R = computeRequirement(list, inv); out.R = R;
    const tot = R.products.reduce((o, p) => { o.req += p.req; o.bal += p.bal; o.short += p.short; return o; }, { req: 0, bal: 0, short: 0 });
    if (tot.req) {
      const cov = pct(tot.req - tot.short, tot.req);
      const shortCells = R.cells.filter((c) => c.short > 0);
      if (cov >= 90) good.push({ s: cov, parts: ['VMs already hold ', num1(tot.req, 'Open tickets', () => R.open, fpct(cov)), ' of the stock needed for their open tickets.'] });
      else bad.push({ s: (100 - cov) * 2, parts: ['Only ', num1(tot.req, 'Open tickets', () => R.open, fpct(cov)), ' of the stock needed for open tickets is with the right VM: ', num1(tot.short, 'Tickets where VM is short', () => shortCells.flatMap((c) => c.tickets)), ` units short at VM level, while VMs hold ${fmt(tot.bal)} units in total.`] });
      R.products.filter((p) => p.net < 0).sort((x, y) => x.net - y.net).forEach((p) => act.push({ s: -p.net * 2, parts: [`Procure ${p.name}: `, num1(-p.net, `${p.name} · open tickets`, () => p.cells.flatMap((c) => c.tickets)), ` unit(s) more than all VMs hold together (need ${fmt(p.req)}, have ${fmt(p.bal)}).`] }));
      const covered = R.products.filter((p) => p.req > 0 && p.short === 0);
      if (covered.length) good.push({ s: covered.length, parts: [`${covered.length} product(s) are fully covered by the VMs who need them: ${covered.map((p) => p.name).join(', ')}.`] });
      const tr = stockTransfers(R); out.transfers = tr;
      if (tr.length) {
        const moved = tr.reduce((x, t) => x + t.q, 0);
        act.push({ s: moved / 2, parts: [`Rebalance stock: ${fmt(moved)} units can move from VMs with surplus to VMs that are short (same AOM, ZRM or region) — see Stock transfer suggestions on the AI Insights page.`] });
      }
    }
    const vg = Array.from(groupBy(inv, 'vmKey').entries()).map(([k, l]) => ({ k, l, ...invAgg(l) }));
    const idle = vg.filter((x) => x.alloc > 0 && x.dep === 0);
    if (idle.length) bad.push({ s: idle.length * 2, parts: [`${idle.length} VM(s) have not deployed any of their `, num1(idle.reduce((x, v) => x + v.alloc, 0), 'VMs with zero deployment', () => idle.flatMap((v) => v.l), null, 'inv'), ' allocated units.'] });
    const ia = invAgg(inv);
    if (ia.alloc >= 50) {
      if (ia.util >= 60) good.push({ s: ia.util, parts: ['Inventory utilization is ', num1(ia.alloc, 'Inventory', () => inv, fpct(ia.util), 'inv'), ' of allocated stock.'] });
      else bad.push({ s: (60 - ia.util), parts: ['Inventory utilization is only ', num1(ia.alloc, 'Inventory', () => inv, fpct(ia.util), 'inv'), `; ${fmt(ia.rem)} units are still with VMs.`] });
    }
    [good, bad, act].forEach((arr) => arr.sort((x, y) => y.s - x.s));
    return out;
  }

  function aiMetrics(list, I) {
    const ap = list.filter((t) => t.approved || t.pendAppr), ex = list.filter((t) => t.approved), va = list.filter((t) => t.execAppr || t.execApprPending);
    const comp = (b, f) => { const x = b.filter((t) => t[f] != null); return x.length ? pct(x.filter((t) => t[f]).length, x.length) : null; };
    const a = agg(list);
    let cov = null;
    if (I.R) { const t = I.R.products.reduce((o, p) => { o.req += p.req; o.short += p.short; return o; }, { req: 0, short: 0 }); if (t.req) cov = pct(t.req - t.short, t.req); }
    const parts = [['Approval TAT', comp(ap, 'apprIn')], ['Execution rate', list.length ? a.execRate : null], ['Execution TAT', comp(ex, 'execIn')], ['Exec. approval TAT', comp(va, 'valIn')], ['Stock coverage', cov]].filter((x) => x[1] != null);
    const score = parts.length ? parts.reduce((s2, x) => s2 + x[1], 0) / parts.length : 0;
    return { score, parts, a };
  }
  const ICON = {
    good: '<svg viewBox="0 0 24 24"><path d="M5 12l5 5L20 7"/></svg>',
    bad: '<svg viewBox="0 0 24 24"><path d="M12 8v5M12 16.5v.5"/><circle cx="12" cy="12" r="9"/></svg>',
    act: '<svg viewBox="0 0 24 24"><path d="M5 12h14M13 6l6 6-6 6"/></svg>',
  };
  function ownerOf(it) {
    const t = partsText(it.parts);
    if (/^ZRM /.test(t)) return ['ZRM', 'zrm']; if (/^AOM /.test(t)) return ['AOM', 'aom']; if (/^(VM |Coach VM)/.test(t)) return ['VM', 'vm'];
    if (/^(Procure|Rebalance)/.test(t)) return ['Stock', 'stock']; return ['Data', 'data'];
  }
  function renderAI() {
    const host = $('#aiInsights'); if (!host) return;
    const list = fT(), inv = fI();
    const I = buildInsights(list, inv);
    S.aiLast = I;
    const M = aiMetrics(list, I);
    const moved = I.transfers.reduce((x, t) => x + t.q, 0);
    const sc = Math.round(M.score), scCls = sc >= 80 ? 'good' : sc >= 60 ? 'warn' : 'bad', C = 2 * Math.PI * 42;
    const scope = filterSuffix().replace(/^ · /, '') || 'All regions, all months';
    $('#aiHero').innerHTML = `
      <div class="hero-l">
        <span class="hero-tag"><svg viewBox="0 0 24 24"><path d="M12 3l1.8 4.7L18.5 9.5l-4.7 1.8L12 16l-1.8-4.7L5.5 9.5l4.7-1.8z"/></svg>AI generated · updates with every data refresh</span>
        <h2>Here's how the VM program is doing</h2>
        <p>${esc(scope)} · ${fmt(list.length)} tickets · data up to ${fdate(S.upto)}</p>
        <div class="hero-stats">
          <div><b>${I.good.length}</b><span>going well</span></div>
          <div class="r"><b>${I.bad.length}</b><span>need attention</span></div>
          <div class="o"><b>${I.act.length}</b><span>actions</span></div>
          <div><b>${fmt(moved)}</b><span>units to rebalance</span></div>
        </div>
      </div>
      <div class="hero-r">
        <div class="ring ${scCls}" title="Average of: ${M.parts.map((x) => `${x[0]} ${fpct(x[1])}`).join(', ')}">
          <svg viewBox="0 0 100 100"><circle cx="50" cy="50" r="42" class="trk"/><circle cx="50" cy="50" r="42" class="val" stroke-dasharray="${(C * sc / 100).toFixed(1)} ${C.toFixed(1)}" transform="rotate(-90 50 50)"/></svg>
          <div><b>${sc}</b><span>health score</span></div>
        </div>
        <ul class="hero-parts">${M.parts.map(([n, v]) => `<li><span>${n}</span><i><em style="width:${Math.min(100, v)}%" class="${v >= 80 ? 'good' : v >= 60 ? 'warn' : 'bad'}"></em></i><b>${fpct(v)}</b></li>`).join('')}</ul>
      </div>`;
    const item = (cls, it, i) => {
      if (cls !== 'act') return `<li><span class="ico ico-${cls}">${ICON[cls]}</span><div>${partsHtml(it.parts, N)}</div></li>`;
      const [o, oc] = ownerOf(it), pr = i < 3 ? ['High', 'hi'] : i < 8 ? ['Medium', 'md'] : ['Low', 'lo'];
      return `<li><span class="rank">${i + 1}</span><div>${partsHtml(it.parts, N)}<div class="chipline"><span class="pri ${pr[1]}">${pr[0]} priority</span><span class="own ${oc}">${o}</span></div></div></li>`;
    };
    const block = (cls, title, sub, items) => `<div class="ins ${cls}"><div class="ins-h"><span class="ico ico-${cls} big">${ICON[cls]}</span><div><h3>${title}</h3><p>${sub}</p></div><span class="cnt">${items.length}</span></div>${items.length
      ? `<ul class="ins-list">${items.map((it, i) => item(cls, it, i)).join('')}</ul>` : '<p class="hint" style="margin:6px 0 2px">Nothing to flag for the current filters.</p>'}</div>`;
    host.innerHTML = `<div class="ins-row">${block('good', "What's going well", 'Strengths to keep up', I.good)}${block('bad', 'Needs attention', 'Biggest gaps first', I.bad)}</div>`
      + block('act', 'Recommended actions', 'Who should do what, most impact first', I.act);
    const tr = I.transfers;
    $('#aiTransferSub').textContent = tr.length ? `${fmt(tr.length)} moves · ${fmt(moved)} units · showing the largest 25` : 'No transfers needed for the current filters';
    $('#aiTransfers').innerHTML = tr.length ? `<table class="t"><thead><tr><th class="l">Product</th><th class="l">From VM (surplus)</th><th class="l">To VM (short)</th><th>Qty</th><th class="l">Match</th></tr></thead><tbody>${
      tr.slice(0, 25).map((t) => `<tr><td class="l">${esc(t.product)}</td><td class="l">${esc(t.from.vm)}<small class="sub"> · ${esc(t.from.aom)}</small></td><td class="l">${esc(t.to.vm)}<small class="sub"> · ${esc(t.to.aom)}</small></td><td>${N(t.q, `${t.to.vm} · ${t.product} · open tickets`, () => t.to.tickets)}</td><td class="l"><span class="tag ${t.lvl === 'Same AOM' ? 'ok' : 'mid'}">${t.lvl}</span></td></tr>`).join('')}</tbody></table>` : '';
  }
  function exportTransfers() {
    const tr = (S.aiLast && S.aiLast.transfers) || [];
    downloadXlsx(`Stock_transfer_suggestions_${new Date().toISOString().slice(0, 10)}.xlsx`, [{ name: 'Transfers', rows: [
      ['Product', 'From VM (surplus)', 'From AOM', 'To VM (short)', 'To AOM', 'To ZRM', 'Region', 'Qty', 'Match'],
      ...tr.map((t) => [t.product, t.from.vm, t.from.aom, t.to.vm, t.to.aom, t.to.zrm, t.to.region, t.q, t.lvl])] }]);
  }

  // ---------- chat
  const CHAT = { history: [], mode: null, busy: false };
  const ENT_TYPES = [['vmKey', 'VM'], ['aom', 'AOM'], ['zrm', 'ZRM'], ['product', 'Product'], ['region', 'Region'], ['month', 'Month']];
  function findEntity(ql) {
    let best = null;
    for (const [type, label] of ENT_TYPES) {
      const vals = new Set(S.T.map((t) => t[type]));
      for (const v of vals) {
        const name = type === 'vmKey' ? (S.vmLabel[v] || v) : v;
        if (!name || name.length < 3 || /^(unassigned|unmapped|unspecified)$/i.test(name)) continue;
        const n = name.toLowerCase();
        const re = new RegExp('(^|[^a-z])' + n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '($|[^a-z])');
        if (re.test(ql) && (!best || n.length > best.name.length)) best = { type, label, key: v, name };
      }
    }
    return best;
  }
  function statsLine(list, nf) {
    const a = agg(list);
    return partsHtml(['Tickets ', num1(a.total, 'Tickets', () => list), ' · Approved ', num1(a.approved, 'Approved', () => list.filter(PRED.approved)), ` (${fpct(a.apprRate)})`,
      ' · Rejected ', num1(a.rej, 'Rejected', () => list.filter(PRED.rej)), ' · Approval pending ', num1(a.pendAppr, 'Approval pending', () => list.filter(PRED.pendAppr)),
      ' · Executed ', num1(a.execDone, 'Execution done', () => list.filter(PRED.execDone)), ` (${fpct(a.execRate)})`, ' · Execution pending ', num1(a.execPending, 'Execution pending', () => list.filter(PRED.execPending)),
      ' · Exec. approval pending ', num1(a.execApprPending, 'Execution approval pending', () => list.filter(PRED.execApprPending))], nf);
  }
  function localAnswer(q) {
    const ql = q.toLowerCase();
    const ent = findEntity(ql);
    let list = fT(), inv = fI(), scope = filterSuffix().replace(/^ · /, '') || 'all data';
    if (ent) { list = list.filter((t) => t[ent.type] === ent.key); inv = ent.type === 'month' ? inv : inv.filter((i) => i[ent.type] === ent.key); scope = `${ent.label} ${ent.name}`; }
    if (!list.length) return `<p>I couldn't find any tickets for <b>${esc(scope)}</b> with the current filters.</p>`;
    const I = buildInsights(list, inv);
    const sec = (title, items, k) => (items.length ? `<h4>${title}</h4><ul>${items.slice(0, k).map((it) => `<li>${partsHtml(it.parts, NC)}</li>`).join('')}</ul>` : '');
    const has = (re) => re.test(ql);
    const wGood = has(/good|well|strength|positive|best|doing/), wBad = has(/bad|problem|issue|concern|worst|weak|risk|attention|wrong|poor|doing/);
    const wAct = has(/improv|suggest|action|recommend|should|fix|plan|next|focus|what to do|how to/);
    const wInv = has(/inventor|stock|shortage|short|procure|transfer|requirement|balance|deploy|utili/);
    const wTat = has(/\btat\b|breach|delay|late|overdue|ageing|aging|days|pending/);
    let h = `<p class="scope">Scope: <b>${esc(scope)}</b></p><p>${statsLine(list, NC)}</p>`;
    let any = false;
    if (wTat) {
      any = true;
      const st = [['Approval', list.filter((t) => t.approved || t.pendAppr), 'apprIn', TAT.approval], ['Execution', list.filter((t) => t.approved), 'execIn', TAT.execution], ['Execution approval', list.filter((t) => t.execAppr || t.execApprPending), 'valIn', TAT.validation]];
      h += `<h4>TAT</h4><ul>${st.map(([n, b, f, d]) => { const i = b.filter((t) => t[f] === true), o = b.filter((t) => t[f] === false);
        return `<li>${partsHtml([`${n} (${d} days): `, num1(i.length, `${n} · in TAT`, () => i), ` in TAT (${fpct(pct(i.length, i.length + o.length))}), `, num1(o.length, `${n} · out of TAT`, () => o), ' out of TAT'], NC)}</li>`; }).join('')}</ul>`;
      const open = list.filter((t) => t.openBreached);
      if (open.length) h += `<p>${partsHtml(['Open tickets already past their TAT: ', num1(open.length, 'Open tickets past TAT', () => open), '.'], NC)}</p>`;
    }
    if (wInv && I.R) {
      any = true;
      const t = I.R.products.reduce((o, p) => { o.req += p.req; o.bal += p.bal; o.short += p.short; return o; }, { req: 0, bal: 0, short: 0 });
      h += `<h4>Stock for open tickets</h4><p>${partsHtml(['Required ', num1(t.req, 'Open tickets', () => I.R.open), ` · available with VMs ${fmt(t.bal)} · short at VM level `, num1(t.short, 'Tickets where VM is short', () => I.R.cells.filter((c) => c.short > 0).flatMap((c) => c.tickets))], NC)}</p>`;
      const shortP = I.R.products.filter((p) => p.short > 0).sort((x, y) => y.short - x.short).slice(0, 5);
      if (shortP.length) h += `<ul>${shortP.map((p) => `<li>${partsHtml([`${p.name}: need ${fmt(p.req)}, VMs hold ${fmt(p.bal)}, short at VM level `, num1(p.short, `${p.name} · VM short`, () => p.cells.filter((c) => c.short > 0).flatMap((c) => c.tickets)), ` → ${p.status}`], NC)}</li>`).join('')}</ul>`;
      if (I.transfers.length) h += `<p>Top transfers: ${I.transfers.slice(0, 3).map((x) => `${fmt(x.q)} × ${esc(x.product)} from ${esc(x.from.vm)} to ${esc(x.to.vm)}`).join('; ')}.</p>`;
    }
    if (wGood) { any = true; h += sec("What's going well", I.good, 5); }
    if (wBad) { any = true; h += sec('Needs attention', I.bad, 5); }
    if (wAct) { any = true; h += sec('Suggested actions', I.act, 6); }
    if (!any) h += sec('Needs attention', I.bad, 3) + sec('Suggested actions', I.act, 4) + sec("What's going well", I.good, 2);
    return h;
  }
  function buildContext(q) {
    const list = fT(), inv = fI();
    const I = S.aiLast || buildInsights(list, inv);
    const row = (name, l) => { const a = agg(l); return [name, a.total, a.approved, a.pendAppr, a.rej, a.execDone, a.execPending, a.execAppr, a.execApprPending, Math.round(a.apprRate), Math.round(a.execRate), l.filter((t) => t.openBreached).length]; };
    const tab = (key) => Array.from(groupBy(list, key).entries()).map(([k, l]) => row(key === 'vmKey' ? (S.vmLabel[k] || k) : k, l));
    const ctx = {
      dataUpto: S.upto, filters: Object.fromEntries(FILTERS.map(([k, l]) => [l, S.f[k] ? (k === 'vmKey' ? S.vmLabel[S.f[k]] : S.f[k]) : 'All'])),
      definitions: { TAT: 'approval 2 days from creation; execution 15 days from approval; execution approval (AOM validation) 7 days from execution', statuses: 'PENDING_APPROVAL (ZRM), REJECTED, APPROVED (awaiting VM execution), EXECUTION_COMPLETED (awaiting AOM approval), COMPLETED' },
      tableColumns: ['name', 'total', 'approved', 'approvalPending', 'rejected', 'executionDone', 'executionPending', 'executionApproved', 'executionApprovalPending', 'approvalRate%', 'executionRate%', 'openTicketsPastTAT'],
      overall: row('All', list), byZRM: tab('zrm'), byAOM: tab('aom'), byRegion: tab('region'), byMonth: tab('month'), byProduct: tab('product'),
      topVMsByOpenPastTAT: Array.from(groupBy(list.filter((t) => t.openBreached), 'vmKey').entries()).sort((x, y) => y[1].length - x[1].length).slice(0, 15).map(([k, l]) => [S.vmLabel[k] || k, l[0].aom, l[0].zrm, l.length]),
      inventoryRequirement: I.R ? I.R.products.map((p) => ({ product: p.name, required: p.req, availableWithVMs: p.bal, shortAtVMLevel: p.short, action: p.status })) : [],
      inventory: invAgg(inv),
      stockTransfers: I.transfers.slice(0, 12).map((t) => `${t.q} x ${t.product}: ${t.from.vm} -> ${t.to.vm} (${t.lvl})`),
      insights: { good: I.good.map((x) => partsText(x.parts)), needsAttention: I.bad.map((x) => partsText(x.parts)), actions: I.act.map((x) => partsText(x.parts)) },
    };
    const ent = findEntity(q.toLowerCase());
    if (ent) {
      const l = list.filter((t) => t[ent.type] === ent.key), il = ent.type === 'month' ? inv : inv.filter((i) => i[ent.type] === ent.key);
      const E = buildInsights(l, il);
      ctx.focus = { type: ent.label, name: ent.name, stats: row(ent.name, l), good: E.good.map((x) => partsText(x.parts)), needsAttention: E.bad.map((x) => partsText(x.parts)), actions: E.act.map((x) => partsText(x.parts)) };
      if (ent.type !== 'vmKey') ctx.focus.vms = Array.from(groupBy(l, 'vmKey').entries()).map(([k, x]) => row(S.vmLabel[k] || k, x));
    }
    return ctx;
  }
  function md(text) {
    const lines = esc(text).split(/\n/);
    let h = '', inList = false;
    const inline = (s) => s.replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/`([^`]+)`/g, '<code>$1</code>');
    for (const ln of lines) {
      const li = /^\s*(?:[-*•]|\d+[.)])\s+(.*)/.exec(ln);
      if (li) { if (!inList) { h += '<ul>'; inList = true; } h += `<li>${inline(li[1])}</li>`; continue; }
      if (inList) { h += '</ul>'; inList = false; }
      const hd = /^\s*#{1,4}\s+(.*)/.exec(ln);
      if (hd) h += `<h4>${inline(hd[1])}</h4>`; else if (ln.trim()) h += `<p>${inline(ln)}</p>`;
    }
    if (inList) h += '</ul>';
    return h;
  }
  function chatAdd(role, html) {
    const box = $('#chatLog');
    const d = document.createElement('div'); d.className = 'msg ' + role; d.innerHTML = html;
    if (role === 'bot') { const w = document.createElement('div'); w.className = 'msg-row'; w.innerHTML = '<span class="mini-av"><svg viewBox="0 0 24 24"><path d="M12 3l1.8 4.7L18.5 9.5l-4.7 1.8L12 16l-1.8-4.7L5.5 9.5l4.7-1.8z"/></svg></span>'; w.appendChild(d); box.appendChild(w); box.scrollTop = box.scrollHeight; return d; }
    box.appendChild(d); box.scrollTop = box.scrollHeight;
    return d;
  }
  function setChatMode(mode) {
    CHAT.mode = mode;
    const b = $('#chatMode');
    b.textContent = mode === 'claude' ? 'Claude AI' : 'Built-in analyst';
    b.className = 'mode ' + mode;
    b.title = mode === 'claude' ? 'Answers are written by Claude from the dashboard data' : 'Answers come from the dashboard\'s own analysis. Add ANTHROPIC_API_KEY in Vercel to switch to Claude.';
  }
  async function probeChat() {
    try { const r = await fetch('api/chat', { cache: 'no-store' }); const j = await r.json(); setChatMode(j.enabled ? 'claude' : 'local'); }
    catch (e) { setChatMode('local'); }
  }
  async function ask(q) {
    q = (q || '').trim(); if (!q || CHAT.busy) return;
    if (!S.payload) { chatAdd('bot', '<p>Data is still loading, please try again in a moment.</p>'); return; }
    CHAT.busy = true; $('#chatInput').value = '';
    chatAdd('user', `<p>${esc(q)}</p>`);
    if (CHAT.mode === 'claude') {
      const wait = chatAdd('bot', '<p class="typing">Analysing the data…</p>');
      try {
        const r = await fetch('api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ question: q, context: buildContext(q), history: CHAT.history.slice(-6) }) });
        const j = await r.json();
        if (!r.ok) throw new Error(j.error || 'HTTP ' + r.status);
        wait.innerHTML = md(j.answer);
        CHAT.history.push({ role: 'user', content: q }, { role: 'assistant', content: j.answer });
      } catch (e) {
        wait.innerHTML = `<p class="hint">Claude is not reachable (${esc(e.message)}). Here is the built-in analysis instead:</p>` + localAnswer(q);
      }
    } else {
      chatAdd('bot', localAnswer(q));
    }
    CHAT.busy = false;
  }

  // ------------------------------------------------------------------ tables
  function setTable(id, cols, rows, opt) {
    const prev = TB[id];
    TB[id] = { cols, rows, foot: opt.foot, extra: opt.extra, sort: prev ? prev.sort : opt.sort, dir: prev ? prev.dir : -1, q: prev ? prev.q : '' };
    drawTable(id);
  }
  function pctCell(v) {
    const c = v >= 90 ? 'var(--good)' : v >= 70 ? 'var(--warn)' : 'var(--bad)';
    return `<span class="pctcell">${fpct(v)}<span class="pb"><i style="width:${Math.min(100, Math.max(0, v))}%;background:${c}"></i></span></span>`;
  }
  function cell(c, r) {
    const v = r[c.k];
    if (c.type === 'text') return `<td class="l">${esc(v)}</td>`;
    if (c.type === 'pct') return `<td>${pctCell(v || 0)}</td>`;
    if (c.type === 'plain') return `<td>${fmt(v)}</td>`;
    if (c.type === 'gap') return `<td>${v < 0 ? `<span class="tag bad">Short ${fmt(-v)}</span>` : `<span class="tag ok">+${fmt(v)}</span>`}</td>`;
    if (c.type === 'status') { const cls = { 'Over-deployed': 'bad', 'Not used': 'mid', 'Fully used': 'ok', 'No stock': 'grey', Covered: 'ok', Rebalance: 'mid', Procure: 'bad', 'Partly covered': 'mid', 'No stock at VM': 'bad' }[v] || 'grey'; return `<td><span class="tag ${cls}">${esc(v)}</span></td>`; }
    if (c.drill) { const [title, fn, kind] = c.drill(r); const h = N(v, title, fn, null, kind); return `<td>${c.type === 'short' && v > 0 ? `<span class="shortv">${h}</span>` : h}</td>`; }
    return `<td>${fmt(v)}</td>`;
  }
  function tableRows(id) {
    const tb = TB[id];
    const q = (tb.q || '').toLowerCase();
    let rows = tb.rows;
    if (q) rows = rows.filter((r) => tb.cols.some((c) => c.type === 'text' && String(r[c.k] || '').toLowerCase().includes(q)));
    const sc = tb.cols.find((c) => c.k === tb.sort);
    rows = rows.slice().sort((a, b) => {
      const x = a[tb.sort], y = b[tb.sort];
      if (sc && sc.type === 'text' || sc && sc.type === 'status') return String(x || '').localeCompare(String(y || '')) * tb.dir;
      return ((x || 0) - (y || 0)) * tb.dir;
    });
    return rows;
  }
  function exportTable(id, name) {
    try { exportTableInner(id, name); } catch (e) { console.error(e); toast('Download failed: ' + (e && e.message || e)); }
  }
  function exportTableInner(id, name) {
    const tb = TB[id]; if (!tb) { toast('Table is still loading, try again in a moment'); return; }
    const val = (c, r) => {
      const v = r[c.k];
      if (c.type === 'text' || c.type === 'status') return v == null ? '' : String(v);
      if (c.type === 'pct') return Math.round((v || 0) * 10) / 10;
      return v == null ? 0 : v;
    };
    const head = tb.cols.map((c) => (c.type === 'pct' ? c.label.replace(/\s*%$/, '') + ' %' : c.label));
    const rows = tableRows(id).map((r) => tb.cols.map((c) => val(c, r)));
    if (tb.foot && !tb.q) rows.push(tb.cols.map((c, i) => (i === 0 ? 'Total' : c.type === 'text' || c.type === 'status' ? '' : val(c, tb.foot))));
    const applied = FILTERS.filter(([k]) => S.f[k]).map(([k, label]) => `${label}: ${k === 'vmKey' ? S.vmLabel[S.f[k]] : S.f[k]}`);
    const info = [[name], [`Data updated upto ${fdate(S.upto)} · downloaded ${new Date().toLocaleString('en-IN')}`],
      [`Filters: ${applied.length ? applied.join(' | ') : 'none'}${tb.q ? ` | Search: ${tb.q}` : ''}`]];
    if (id.startsWith('tblReq')) info.push([`Tickets covered: ${S.reqScope === 'all' ? 'Approved + pending approval' : 'Approved only'} | Duplicate tickets: ${S.reqDup === 'exclude' ? 'Excluded' : 'Included'}`]);
    const sheets = [{ name: name.slice(0, 31), rows: [...info, [], head, ...rows] }];
    if (tb.extra) tb.extra(tableRows(id)).forEach((x) => sheets.push({ name: x.name, rows: [...info, [], x.head, ...x.rows] }));
    downloadXlsx(`${safeName(name)}_${new Date().toISOString().slice(0, 10)}.xlsx`, sheets);
    toast('Downloaded ' + name + ' — check your Downloads folder');
  }
  function drawTable(id) {
    const tb = TB[id]; const host = $('#' + id);
    const q = (tb.q || '').toLowerCase();
    const rows = tableRows(id);
    const head = tb.cols.map((c) => `<th class="${c.type === 'text' ? 'l' : ''}" data-k="${c.k}">${c.label}${tb.sort === c.k ? `<span class="ar"> ${tb.dir < 0 ? '▼' : '▲'}</span>` : ''}</th>`).join('');
    const body = rows.length ? rows.map((r) => `<tr>${tb.cols.map((c) => cell(c, r)).join('')}</tr>`).join('') : `<tr><td class="l" colspan="${tb.cols.length}" style="text-align:center;color:var(--muted);padding:24px">No rows</td></tr>`;
    const foot = tb.foot && !q ? `<tfoot><tr>${tb.cols.map((c, i) => (i === 0 ? '<td class="l">Total</td>' : c.type === 'text' ? '<td></td>' : c.type === 'status' ? '<td></td>' : cell(c, tb.foot))).join('')}</tr></tfoot>` : '';
    host.innerHTML = `<table class="t"><thead><tr>${head}</tr></thead><tbody>${body}</tbody>${foot}</table>`;
    $$('th', host).forEach((th) => th.addEventListener('click', () => {
      const k = th.dataset.k; if (tb.sort === k) tb.dir *= -1; else { tb.sort = k; tb.dir = tb.cols.find((c) => c.k === k).type === 'text' ? 1 : -1; }
      drawTable(id);
    }));
  }

  // ------------------------------------------------------------------ drill-down page
  const D = { kind: 'tickets', title: '', list: [], q: '', page: 0, detail: null, per: 50 };
  const TCOLS = [
    ['Ticket ID', (t) => t.id], ['Month', (t) => t.month], ['Created', (t) => fdate(t.created)], ['Store', (t) => t.store], ['City', (t) => t.city],
    ['Region', (t) => t.region], ['VM', (t) => t.vm], ['AOM', (t) => t.aom], ['ZRM', (t) => t.zrm], ['Product', (t) => t.product], ['Qty', (t) => t.issues],
    ['Status', (t) => t.status], ['Approval Ageing', (t) => t.apprAge ?? '—'], ['Resolution Ageing', (t) => t.resAge ?? '—'], ['TAT', (t) => t],
  ];
  const statusTag = (s) => { const m = { COMPLETED: 'ok', EXECUTION_COMPLETED: 'ok', APPROVED: 'mid', PENDING_APPROVAL: 'mid', REJECTED: 'bad' }; return `<span class="tag ${m[s] || 'grey'}">${esc(s.replace(/_/g, ' '))}</span>`; };
  const tatTag = (t) => (t.rej ? '<span class="tag grey">—</span>' : t.anyBreach ? '<span class="tag bad">Breached</span>' : '<span class="tag ok">Within TAT</span>');

  function openTickets(title, list) {
    Object.assign(D, { kind: 'tickets', title, list, q: '', page: 0, detail: null });
    $('#drillSearch').value = '';
    if (list.length === 1) { D.detail = list[0]; D.single = true; } else D.single = false;
    showDrill();
  }
  function openInventory(title, list) {
    Object.assign(D, { kind: 'inv', title, list, q: '', page: 0, detail: null, single: false });
    $('#drillSearch').value = '';
    showDrill();
  }
  function drillRows() {
    const q = D.q.toLowerCase();
    if (!q) return D.list;
    if (D.kind === 'inv') return D.list.filter((r) => [r.vm, r.product, r.region, r.aom, r.zrm].join(' ').toLowerCase().includes(q));
    return D.list.filter((t) => [t.id, t.store, t.storeCode, t.city, t.vm, t.aom, t.zrm, t.product, t.status, t.month].join(' ').toLowerCase().includes(q));
  }
  function showDrill() {
    $('#drill').classList.remove('hidden');
    document.body.style.overflow = 'hidden';
    const body = $('#drillBody');
    $('#drillBack').classList.toggle('hidden', !D.detail || D.single);
    $('#drillSearch').classList.toggle('hidden', !!D.detail);
    if (D.detail) {
      const t = D.detail;
      $('#drillTitle').textContent = `Ticket ${t.id}`;
      $('#drillSub').textContent = `${t.store} · ${t.city} · ${t.product}${D.single ? ' · ' + D.title : ''}`;
      const kv = S.cols.map((c, i) => {
        let v = t.row[i]; if (/date/i.test(c)) v = parseDate(v) ? fdate(parseDate(v)) : v;
        if (/image/i.test(c) && !blank(v)) v = `<a href="${esc(v)}" target="_blank" rel="noopener">Open image</a>`; else v = esc(blank(v) ? '—' : v);
        return `<div>${esc(c)}</div><div>${v}</div>`;
      }).join('') + (S.hasZrmCol && !t.zrmDerived ? '' : `<div>ZRM (derived)</div><div>${esc(t.zrm)}</div>`) + `<div>TAT check</div><div>Approval: ${t.apprIn == null ? '—' : t.apprIn ? 'In TAT' : 'Out of TAT'} · Execution: ${t.execIn == null ? '—' : t.execIn ? 'In TAT' : 'Out of TAT'} · Exec. approval: ${t.valIn == null ? '—' : t.valIn ? 'In TAT' : 'Out of TAT'}</div>`;
      const imgs = Object.entries(t.img).filter(([, u]) => u).map(([k, u]) => `<figure><a href="${esc(u)}" target="_blank" rel="noopener"><img loading="lazy" src="${esc(u)}" alt="${k} image"></a><figcaption>${k} image <a href="${esc(u)}" target="_blank" rel="noopener">Open ↗</a></figcaption></figure>`).join('');
      body.innerHTML = `<div class="detail"><div class="card"><div class="card-h"><h3>Ticket details</h3>${statusTag(t.status)}</div><div class="kv">${kv}</div></div>
        <div class="card"><div class="card-h"><h3>Images</h3></div>${imgs ? `<div class="imgs">${imgs}</div>` : '<div class="hint">No images on this ticket</div>'}</div></div>`;
      $('#drillPager').innerHTML = '';
      return;
    }
    const rows = drillRows();
    const pages = Math.max(1, Math.ceil(rows.length / D.per));
    D.page = Math.min(D.page, pages - 1);
    const slice = rows.slice(D.page * D.per, (D.page + 1) * D.per);
    $('#drillTitle').textContent = D.title;
    $('#drillSub').textContent = D.kind === 'inv'
      ? `${fmt(rows.length)} VM-product lines · Inventory ${fmt(invAgg(rows).alloc)} · Deployed ${fmt(invAgg(rows).dep)} · Balance ${fmt(invAgg(rows).rem)}`
      : `${fmt(rows.length)} tickets · click a row to open the ticket`;
    if (D.kind === 'inv') {
      body.innerHTML = `<div class="tbl-wrap" style="max-height:none"><table class="t"><thead><tr><th class="l">VM Name</th><th class="l">Region</th><th class="l">AOM</th><th class="l">ZRM</th><th class="l">Product</th><th>Inventory</th><th>Deployed</th><th>Balance</th><th>Utilized %</th></tr></thead><tbody>${
        slice.map((r) => `<tr><td class="l">${esc(r.vm)}</td><td class="l">${esc(r.region)}</td><td class="l">${esc(r.aom)}</td><td class="l">${esc(r.zrm)}</td><td class="l">${esc(r.product)}</td><td>${fmt(r.alloc)}</td><td>${fmt(r.dep)}</td><td>${fmt(r.rem)}</td><td>${pctCell(pct(r.dep, r.alloc))}</td></tr>`).join('')}</tbody></table></div>`;
    } else {
      body.innerHTML = `<div class="tbl-wrap" style="max-height:none"><table class="t"><thead><tr>${TCOLS.map(([h], i) => `<th class="${i < 11 && i !== 10 ? 'l' : ''}">${h}</th>`).join('')}</tr></thead><tbody>${
        slice.map((t, i) => `<tr data-i="${D.page * D.per + i}">${TCOLS.map(([h, fn], j) => {
          const v = fn(t);
          if (h === 'Status') return `<td class="l">${statusTag(v)}</td>`;
          if (h === 'TAT') return `<td>${tatTag(v)}</td>`;
          return `<td class="${j < 11 && j !== 10 ? 'l' : ''}">${esc(v)}</td>`;
        }).join('')}</tr>`).join('')}</tbody></table></div>`;
      $$('tbody tr', body).forEach((tr) => tr.addEventListener('click', () => { D.detail = rows[+tr.dataset.i]; showDrill(); $('#drillBody').scrollTop = 0; }));
    }
    const from = rows.length ? D.page * D.per + 1 : 0, to = Math.min(rows.length, (D.page + 1) * D.per);
    $('#drillPager').innerHTML = `<span>${fmt(from)}–${fmt(to)} of ${fmt(rows.length)}</span><button data-p="0" ${D.page === 0 ? 'disabled' : ''}>«</button><button data-p="${D.page - 1}" ${D.page === 0 ? 'disabled' : ''}>‹</button><span>Page ${D.page + 1} / ${pages}</span><button data-p="${D.page + 1}" ${D.page >= pages - 1 ? 'disabled' : ''}>›</button><button data-p="${pages - 1}" ${D.page >= pages - 1 ? 'disabled' : ''}>»</button>`;
    $$('button', $('#drillPager')).forEach((b) => b.addEventListener('click', () => { D.page = +b.dataset.p; showDrill(); $('#drillBody').scrollTop = 0; }));
  }
  function ticketExportRows(list) {
    if (S.hasZrmCol) {
      const zi = S.cols.findIndex((c) => c.toLowerCase() === 'zrm name');
      return [S.cols, ...list.map((t) => { const r = t.row.slice(); if (t.zrmDerived) r[zi] = t.zrm; return r; })];
    }
    return [[...S.cols, 'ZRM (derived)'], ...list.map((t) => [...t.row, t.zrm])];
  }
  function closeDrill() { $('#drill').classList.add('hidden'); document.body.style.overflow = ''; }
  function safeName(s) { return String(s).replace(/[^A-Za-z0-9 ._-]+/g, ' ').replace(/\s+/g, '_').slice(0, 80); }
  function exportDrill() {
    if (D.kind === 'inv') {
      const rows = drillRows();
      downloadXlsx(`${safeName(D.title)}.xlsx`, [{ name: 'Inventory', rows: [[...S.invCols, 'Region', 'AOM', 'ZRM'], ...rows.map((r) => [...r.row, r.region, r.aom, r.zrm])] }]);
    } else {
      const rows = D.detail ? [D.detail] : drillRows();
      downloadXlsx(`${safeName(D.detail ? 'Ticket ' + D.detail.id : D.title)}.xlsx`, [{ name: 'Tickets', rows: [...ticketExportRows(rows)] }]);
    }
  }

  // ------------------------------------------------------------------ download (filtered)
  async function downloadFiltered() {
    if (!S.payload) return;
    const tl = fT(), il = fI();
    const today = new Date().toISOString().slice(0, 10);
    const applied = FILTERS.map(([k, label]) => [label === 'Zone' ? 'Region' : label, S.f[k] ? (k === 'vmKey' ? S.vmLabel[S.f[k]] : S.f[k]) : 'All']);
    toast('Preparing Excel file…');
    await downloadXlsx(`Xiaomi_Ticket_Report_filtered_${today}.xlsx`, [
      { name: 'Ticket Report', rows: [[`Data updated upto ${fdate(S.upto)}`], [], ...ticketExportRows(tl)] },
      { name: 'Inventory', rows: [[...S.invCols, 'Region', 'AOM', 'ZRM'], ...il.map((r) => [...r.row, r.region, r.aom, r.zrm])] },
      ...requirementSheets(),
      { name: 'Filters applied', rows: [['Filter', 'Value'], ...applied, [], ['Ticket rows', tl.length], ['Inventory rows', il.length], ['Downloaded', new Date().toLocaleString('en-IN')], ['Note', 'Month filter does not apply to Inventory'], ['Requirement covers', S.reqScope === 'all' ? 'Approved + pending approval tickets' : 'Approved tickets only'], ['Duplicate tickets', S.reqDup === 'exclude' ? 'Excluded' : 'Included']] },
    ]);
  }

  // ------------------------------------------------------------------ live data
  function setLive(state, text) {
    const p = $('#livePill'); p.classList.remove('sync', 'err');
    if (state !== 'ok') p.classList.add(state);
    $('span', p).textContent = text;
    const next = S.lastCheck ? new Date(S.lastCheck.getTime() + REFRESH_MS) : null;
    p.title = (S.lastCheck ? `Last checked ${S.lastCheck.toLocaleTimeString('en-IN')} · next check ${next.toLocaleTimeString('en-IN')}. ` : '') + 'Click to check SharePoint now.';
  }
  function banner(html, err) { const b = $('#banner'); if (!html) { b.classList.add('hidden'); return; } b.innerHTML = html; b.classList.remove('hidden'); b.classList.toggle('err', !!err); }
  let toastT;
  function toast(msg) { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('show'), 3200); }

  async function load(force) {
    if (S.fetching) return;
    S.fetching = true;
    setLive('sync', 'Checking SharePoint…');
    try {
      const r = await fetch(API + (force ? `?force=${Date.now()}` : ''), { cache: force ? 'no-store' : 'no-cache' });
      if (!r.ok) { let j = {}; try { j = await r.json(); } catch (e) { /* ignore */ } throw new Error(j.error || `Server responded ${r.status}`); }
      const p = await r.json();
      S.lastCheck = new Date();
      if (p.meta.hash !== S.hash) {
        const first = !S.hash;
        S.hash = p.meta.hash; S.payload = p;
        processPayload(p);
        renderAll();
        if (!first) toast('New data loaded from SharePoint');
      }
      $('#upto').textContent = fdate(S.upto);
      const fa = new Date(p.meta.fetchedAt);
      $('#synced').textContent = `${fa.getDate()} ${MNAME[fa.getMonth()]} ${fa.getFullYear()}, ${fa.toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}`;
      setLive('ok', 'Live SharePoint connected');
      banner('');
    } catch (e) {
      S.lastCheck = new Date();
      setLive('err', 'SharePoint not reachable');
      banner(`<b>Could not load the Ticket Report from SharePoint.</b> ${esc(e.message)}${S.payload ? ' Showing the last data loaded.' : ''} The dashboard will try again automatically in 10 minutes, or click the status pill to retry now. <a href="api/data?debug=1" target="_blank" rel="noopener">See connection details</a>`, true);
      if (!S.payload) $$('.kpi-grid').forEach((k) => { k.innerHTML = '<div class="loading" style="grid-column:1/-1">No data loaded yet</div>'; });
    } finally {
      S.fetching = false;
    }
  }

  // ------------------------------------------------------------------ URL state (shareable views)
  function writeHash() {
    const q = new URLSearchParams();
    if (S.page !== 'ai') q.set('page', S.page);
    for (const k in S.f) if (S.f[k]) q.set(k, S.f[k]);
    const h = q.toString();
    history.replaceState(null, '', h ? '#' + h : location.pathname + location.search);
  }
  function readHash() {
    const q = new URLSearchParams(location.hash.slice(1));
    if (q.get('page') && PAGE_TITLES[q.get('page')]) S.page = q.get('page');
    for (const k in S.f) if (q.get(k)) S.f[k] = q.get(k);
  }
  function setPage(p) {
    S.page = p;
    $$('.tab').forEach((t) => t.classList.toggle('active', t.dataset.page === p));
    $$('.page').forEach((s) => s.classList.toggle('active', s.id === 'page-' + p));
    $('#pageTitle').textContent = PAGE_TITLES[p];
    writeHash();
    if (S.payload) renderAll();
  }

  // ------------------------------------------------------------------ boot
  function boot() {
    readHash();
    buildFilters();
    $('#dlSource').href = SOURCE_URL;
    $$('.tab').forEach((t) => t.addEventListener('click', () => setPage(t.dataset.page)));
    $('#resetFilters').addEventListener('click', resetFilters);
    $('#resetTop').addEventListener('click', resetFilters);
    $('#livePill').addEventListener('click', () => load(true));
    $('#themeBtn').addEventListener('click', () => {
      const dark = document.documentElement.getAttribute('data-theme') !== 'dark';
      document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
      try { localStorage.setItem('mi-theme', dark ? 'dark' : 'light'); } catch (e) { /* ignore */ }
      renderAll();
    });
    $('#dlBtn').addEventListener('click', (e) => { e.stopPropagation(); $('#dlMenu').classList.toggle('open'); });
    document.addEventListener('click', (e) => { if (!e.target.closest('.dl-wrap')) $('#dlMenu').classList.remove('open'); });
    $('#dlFiltered').addEventListener('click', () => { $('#dlMenu').classList.remove('open'); downloadFiltered(); });
    $('#zrmPendingSeg').addEventListener('click', (e) => {
      const b = e.target.closest('button'); if (!b) return;
      S.zrmSeg = b.dataset.v; $$('#zrmPendingSeg button').forEach((x) => x.classList.toggle('on', x === b)); renderAll();
    });
    const segBind = (id, prop) => $(id).addEventListener('click', (e) => {
      const b = e.target.closest('button'); if (!b) return;
      S[prop] = b.dataset.v; $$(id + ' button').forEach((x) => x.classList.toggle('on', x === b)); renderAll();
    });
    segBind('#reqScope', 'reqScope'); segBind('#reqDup', 'reqDup');
    $('#reqExport').addEventListener('click', () => downloadXlsx(`Xiaomi_Inventory_Requirement_${new Date().toISOString().slice(0, 10)}.xlsx`, requirementSheets()));
    $('#chatForm').addEventListener('submit', (e) => { e.preventDefault(); ask($('#chatInput').value); });
    $$('#chatChips button').forEach((b) => b.addEventListener('click', () => ask(b.textContent)));
    $('#aiTransferDl').addEventListener('click', exportTransfers);
    document.addEventListener('click', (e) => { const n = e.target.closest('.num[data-c]'); if (n && CREG[+n.dataset.c]) CREG[+n.dataset.c](); });
    probeChat();
    $$('[data-export]').forEach((b) => b.addEventListener('click', () => exportTable(b.dataset.export, b.dataset.name)));
    $$('.tsearch[data-for]').forEach((inp) => inp.addEventListener('input', () => { const tb = TB[inp.dataset.for]; if (tb) { tb.q = inp.value; drawTable(inp.dataset.for); } }));
    document.addEventListener('click', (e) => { const n = e.target.closest('.num[data-d]'); if (n && REG[+n.dataset.d]) REG[+n.dataset.d](); });
    $('#drillClose').addEventListener('click', closeDrill);
    $('#drill').addEventListener('click', (e) => { if (e.target.id === 'drill') closeDrill(); });
    $('#drillBack').addEventListener('click', () => { D.detail = null; showDrill(); });
    $('#drillSearch').addEventListener('input', (e) => { D.q = e.target.value; D.page = 0; showDrill(); });
    $('#drillExport').addEventListener('click', exportDrill);
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#drill').classList.contains('hidden')) { if (D.detail && !D.single) { D.detail = null; showDrill(); } else closeDrill(); } });
    setPage(S.page);
    $$('.kpi-grid').forEach((k) => { k.innerHTML = '<div class="loading" style="grid-column:1/-1">Loading the latest Ticket Report from SharePoint…</div>'; });
    load(false);
    setInterval(() => load(false), REFRESH_MS);
    document.addEventListener('visibilitychange', () => { if (!document.hidden && S.lastCheck && Date.now() - S.lastCheck > REFRESH_MS) load(false); });
  }
  boot();
})();
