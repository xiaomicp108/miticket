// Vercel serverless function: GET /api/data
// Downloads the Ticket Report workbook from SharePoint (server-side, so no CORS issue),
// converts both sheets to compact JSON and returns it gzip-compressed.
// The CDN caches the result for 5 minutes, so SharePoint is re-checked at least every
// 5 minutes; the dashboard itself polls this endpoint every 10 minutes.
//
// SharePoint "Anyone with the link" shares answer the first request with a redirect that
// sets a guest cookie; the file is only served when that cookie is sent back. Plain
// fetch() drops cookies between redirects, so redirects are followed manually here with
// a small cookie jar. GET /api/data?debug=1 returns the step-by-step trace.
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import { buildPayload } from './_lib/transform.js';

export const DEFAULT_SOURCE =
  'https://teamchannelplay-my.sharepoint.com/:x:/g/personal/krishna_kumar2_channelplay_in/IQCyJRNmI-HVRpIhmBR7wOAWAdiktarD2aeJMk_PmkD0hfA?e=gAPH4a&download=1';

const UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36';
const isXlsx = (buf) => buf.length > 4 && buf.readUInt32LE(0) === 0x04034b50;

// Other addresses SharePoint serves the same shared file from.
export function candidates(source) {
  const list = [source];
  try {
    const u = new URL(source);
    const m = /^\/:[a-z]:\/[a-z]\/(personal|sites|teams)\/([^/]+)\/([^/?]+)/i.exec(u.pathname);
    if (m) {
      const [, kind, owner, token] = m;
      const e = u.searchParams.get('e');
      const base = `${u.origin}/${kind}/${owner}/_layouts/15/download.aspx?share=${token}`;
      if (e) list.push(`${base}&e=${e}`);
      list.push(base);
      const noDl = new URL(source); noDl.searchParams.delete('download');
      list.push(noDl.toString());
    }
  } catch (e) { /* keep original only */ }
  return list;
}

function storeCookies(jar, res) {
  const raw = typeof res.headers.getSetCookie === 'function'
    ? res.headers.getSetCookie()
    : (res.headers.get('set-cookie') ? res.headers.get('set-cookie').split(/,(?=\s*[A-Za-z0-9_.-]+=)/) : []);
  for (const c of raw) {
    const pair = c.split(';')[0];
    const i = pair.indexOf('=');
    if (i > 0) jar.set(pair.slice(0, i).trim(), pair.slice(i + 1).trim());
  }
}
const cookieHeader = (jar) => Array.from(jar, ([k, v]) => `${k}=${v}`).join('; ');
const mask = (u) => u.replace(/([?&]e=)[^&]+/, '$1…');

async function download(startUrl, jar, trace) {
  let url = startUrl;
  for (let hop = 0; hop < 12; hop++) {
    const headers = {
      'User-Agent': UA,
      Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*;q=0.8',
      'Accept-Language': 'en-US,en;q=0.9',
    };
    if (jar.size) headers.Cookie = cookieHeader(jar);
    const res = await fetch(url, { redirect: 'manual', headers });
    storeCookies(jar, res);
    const loc = res.headers.get('location');
    const step = { url: mask(url).slice(0, 200), status: res.status, type: res.headers.get('content-type'), cookies: jar.size };
    if (res.status >= 300 && res.status < 400 && loc) {
      const next = new URL(loc, url).toString();
      step.redirect = mask(next).slice(0, 200);
      trace.push(step);
      url = next;
      continue;
    }
    const buf = Buffer.from(await res.arrayBuffer());
    step.bytes = buf.length;
    if (!isXlsx(buf)) step.snippet = buf.slice(0, 200).toString('utf8').replace(/\s+/g, ' ');
    trace.push(step);
    return isXlsx(buf) ? buf : null;
  }
  trace.push({ error: 'too many redirects' });
  return null;
}

export default async function handler(req, res) {
  const source = process.env.SHAREPOINT_URL || DEFAULT_SOURCE;
  const debug = /[?&]debug=1/.test(req.url || '');
  const trace = [];
  try {
    let buf = null;
    const jar = new Map();
    for (const url of candidates(source)) {
      trace.push({ attempt: mask(url) });
      try { buf = await download(url, jar, trace); } catch (e) { trace.push({ error: String(e && e.message || e) }); }
      if (buf) break;
    }
    if (debug) {
      res.setHeader('Cache-Control', 'no-store');
      res.status(200).json({ ok: !!buf, bytes: buf ? buf.length : 0, node: process.version, trace });
      return;
    }
    if (!buf) {
      res.setHeader('Cache-Control', 'no-store');
      res.status(502).json({ error: 'SharePoint did not return an Excel file. Open /api/data?debug=1 to see each step.', trace });
      return;
    }
    const payload = buildPayload(buf);
    payload.meta.hash = crypto.createHash('sha1').update(buf).digest('hex').slice(0, 16);
    payload.meta.fetchedAt = new Date().toISOString();
    payload.meta.sourceBytes = buf.length;
    const gz = zlib.gzipSync(Buffer.from(JSON.stringify(payload)), { level: 6 });
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Content-Encoding', 'gzip');
    res.setHeader('Cache-Control', 'public, max-age=0, s-maxage=300, stale-while-revalidate=300');
    res.setHeader('X-Data-Hash', payload.meta.hash);
    res.status(200).end(gz);
  } catch (e) {
    res.setHeader('Cache-Control', 'no-store');
    res.status(500).json({ error: String((e && e.message) || e), trace });
  }
}
