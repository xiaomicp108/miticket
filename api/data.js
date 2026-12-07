// Vercel serverless function: GET /api/data
// Downloads the Ticket Report workbook from SharePoint (server-side, so no CORS issue),
// converts both sheets to compact JSON and returns it gzip-compressed.
// The CDN caches the result for 5 minutes, so SharePoint is re-checked at least every
// 5 minutes; the dashboard itself polls this endpoint every 10 minutes.
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import { buildPayload } from './_lib/transform.js';

export const DEFAULT_SOURCE =
  'https://teamchannelplay-my.sharepoint.com/:x:/g/personal/krishna_kumar2_channelplay_in/IQCyJRNmI-HVRpIhmBR7wOAWAdiktarD2aeJMk_PmkD0hfA?e=l4M7Tp&download=1';

export default async function handler(req, res) {
  const source = process.env.SHAREPOINT_URL || DEFAULT_SOURCE;
  try {
    const r = await fetch(source, {
      redirect: 'follow',
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36',
        Accept: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*',
      },
    });
    const buf = Buffer.from(await r.arrayBuffer());
    if (!r.ok || buf.length < 4 || buf.readUInt32LE(0) !== 0x04034b50) {
      res.setHeader('Cache-Control', 'no-store');
      res.status(502).json({
        error: 'SharePoint did not return an Excel file. Make sure the link is shared as "Anyone with the link can view".',
        status: r.status,
        contentType: r.headers.get('content-type'),
        finalUrl: r.url,
      });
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
    res.status(500).json({ error: String((e && e.message) || e) });
  }
}
