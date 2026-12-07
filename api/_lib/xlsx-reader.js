// Minimal dependency-free .xlsx reader (zip + SpreadsheetML) for Node 18+.
// Returns { sheetName: [[cell, ...], ...] } with values as string | number | boolean | null.
import zlib from 'node:zlib';

function readZip(buf) {
  // Locate End Of Central Directory record
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Not a zip/xlsx file');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const files = {};
  for (let n = 0; n < count; n++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) throw new Error('Bad central directory');
    const method = buf.readUInt16LE(p + 10);
    const csize = buf.readUInt32LE(p + 20);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    const localOff = buf.readUInt32LE(p + 42);
    const name = buf.slice(p + 46, p + 46 + nameLen).toString('utf8');
    files[name] = { method, csize, localOff };
    p += 46 + nameLen + extraLen + commentLen;
  }
  return {
    names: Object.keys(files),
    read(name) {
      const f = files[name];
      if (!f) return null;
      const lo = f.localOff;
      const start = lo + 30 + buf.readUInt16LE(lo + 26) + buf.readUInt16LE(lo + 28);
      const data = buf.slice(start, start + f.csize);
      if (f.method === 0) return data.toString('utf8');
      if (f.method === 8) return zlib.inflateRawSync(data).toString('utf8');
      throw new Error('Unsupported zip method ' + f.method);
    },
  };
}

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
function decode(s) {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e) => {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return ENT[e];
  }).replace(/_x000D_/g, '');
}
function textOf(xml) {
  let out = '';
  const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g; let m;
  while ((m = re.exec(xml))) out += m[1];
  return decode(out);
}
function colIndex(ref) {
  let n = 0;
  for (let i = 0; i < ref.length; i++) {
    const c = ref.charCodeAt(i);
    if (c < 65 || c > 90) break;
    n = n * 26 + (c - 64);
  }
  return n - 1;
}

export function readXlsx(buf) {
  const zip = readZip(buf);
  const wb = zip.read('xl/workbook.xml');
  const rels = zip.read('xl/_rels/workbook.xml.rels') || '';
  const relMap = {};
  rels.replace(/<Relationship\b[^>]*>/g, (tag) => {
    const id = /\bId="([^"]+)"/.exec(tag); const t = /\bTarget="([^"]+)"/.exec(tag);
    if (id && t) relMap[id[1]] = t[1];
    return '';
  });
  const shared = [];
  const ssx = zip.read('xl/sharedStrings.xml');
  if (ssx) { const re = /<si>([\s\S]*?)<\/si>/g; let m; while ((m = re.exec(ssx))) shared.push(textOf(m[1])); }

  const out = {};
  const sheetRe = /<sheet\b[^>]*>/g; let sm;
  while ((sm = sheetRe.exec(wb))) {
    const tag = sm[0];
    const name = decode(/\bname="([^"]*)"/.exec(tag)[1]);
    const rid = /\br:id="([^"]+)"/.exec(tag)[1];
    let target = relMap[rid] || '';
    target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    const xml = zip.read(target);
    if (!xml) continue;
    const rows = [];
    const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g; let rm;
    while ((rm = rowRe.exec(xml))) {
      const rn = /\br="(\d+)"/.exec(rm[1]);
      const ri = rn ? parseInt(rn[1], 10) - 1 : rows.length;
      const row = [];
      const cRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let cm;
      while ((cm = cRe.exec(rm[2]))) {
        const attrs = cm[1]; const inner = cm[2] || '';
        const r = /\br="([A-Z]+)\d+"/.exec(attrs);
        const ci = r ? colIndex(r[1]) : row.length;
        const t = (/\bt="([^"]+)"/.exec(attrs) || [])[1];
        const vm = /<v>([\s\S]*?)<\/v>/.exec(inner);
        let v = null;
        if (t === 's') v = vm ? shared[parseInt(vm[1], 10)] : null;
        else if (t === 'inlineStr') v = textOf(inner);
        else if (t === 'str') v = vm ? decode(vm[1]) : null;
        else if (t === 'b') v = vm ? vm[1] === '1' : null;
        else if (t === 'e') v = null;
        else if (vm) { const num = Number(vm[1]); v = Number.isFinite(num) ? num : decode(vm[1]); }
        row[ci] = v;
      }
      rows[ri] = row;
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    out[name] = rows;
  }
  return out;
}

// Excel serial date -> ISO yyyy-mm-dd
export function serialToISO(n) {
  const ms = Math.round((n - 25569) * 86400000);
  return new Date(ms).toISOString().slice(0, 10);
}
