// Local preview: node dev-server.js /path/to/Ticket_Report.xlsx  -> http://localhost:3000
// Serves the dashboard and an /api/data endpoint built from a local copy of the workbook.
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import crypto from 'node:crypto';
import { buildPayload } from './api/_lib/transform.js';

const file = process.argv[2] || process.env.LOCAL_XLSX;
const root = path.dirname(new URL(import.meta.url).pathname);
const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.png': 'image/png', '.svg': 'image/svg+xml', '.json': 'application/json' };

http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  if (url.pathname === '/api/chat') { res.writeHead(200, { 'Content-Type': 'application/json' }); res.end(JSON.stringify({ enabled: false })); return; }
  if (url.pathname === '/api/data') {
    if (!file) { res.writeHead(500, { 'Content-Type': 'application/json' }); res.end(JSON.stringify({ error: 'Pass a local .xlsx path to dev-server.js' })); return; }
    const buf = fs.readFileSync(file);
    const p = buildPayload(buf);
    p.meta.hash = crypto.createHash('sha1').update(buf).digest('hex').slice(0, 16);
    p.meta.fetchedAt = new Date().toISOString();
    res.writeHead(200, { 'Content-Type': 'application/json', 'Content-Encoding': 'gzip' });
    res.end(zlib.gzipSync(JSON.stringify(p)));
    return;
  }
  const rel = url.pathname === '/' ? 'index.html' : decodeURIComponent(url.pathname).replace(/^\/+/, '');
  const fp = path.join(root, rel);
  if (!fp.startsWith(root) || !fs.existsSync(fp) || fs.statSync(fp).isDirectory()) { res.writeHead(404); res.end('Not found'); return; }
  res.writeHead(200, { 'Content-Type': types[path.extname(fp)] || 'application/octet-stream' });
  fs.createReadStream(fp).pipe(res);
}).listen(3000, () => console.log('Dashboard on http://localhost:3000'));
