import { readXlsx, serialToISO } from './xlsx-reader.js';

function findSheet(sheets, name) {
  const key = Object.keys(sheets).find((k) => k.trim().toLowerCase() === name.toLowerCase());
  return key ? sheets[key] : null;
}

function table(rows, firstHeader) {
  const hi = rows.findIndex((r) => r && r.some((c) => typeof c === 'string' && c.trim() === firstHeader));
  if (hi < 0) return { cols: [], rows: [] };
  const cols = rows[hi].map((c) => (c == null ? '' : String(c).trim()));
  const dateCols = cols.map((c) => /date/i.test(c));
  const out = [];
  for (let i = hi + 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || !r.some((c) => c !== null && c !== undefined && c !== '')) continue;
    const row = new Array(cols.length);
    for (let j = 0; j < cols.length; j++) {
      let v = r[j];
      if (v === undefined) v = null;
      if (dateCols[j] && typeof v === 'number' && v > 20000 && v < 80000) v = serialToISO(v);
      row[j] = v;
    }
    out.push(row);
  }
  return { cols, rows: out };
}

export function buildPayload(buf) {
  const sheets = readXlsx(buf);
  const tr = findSheet(sheets, 'Ticket Report');
  const inv = findSheet(sheets, 'Inventory');
  if (!tr) throw new Error('Sheet "Ticket Report" not found. Sheets: ' + Object.keys(sheets).join(', '));
  let a1 = tr[0] && tr[0][0];
  if (typeof a1 === 'number') a1 = serialToISO(a1);
  return {
    meta: { updatedUpto: a1 == null ? null : String(a1), sheets: Object.keys(sheets) },
    tickets: table(tr, 'Ticket ID'),
    inventory: inv ? table(inv, 'VM Name') : { cols: [], rows: [] },
  };
}
