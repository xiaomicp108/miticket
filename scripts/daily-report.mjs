// Daily dashboard email.
// Opens the live dashboard, screenshots every page, downloads the full Excel report,
// builds a PDF of the screenshots and emails everything (screenshots in the body,
// Excel + PDF attached).
//
// Settings come from environment variables (GitHub Actions secrets / variables):
//   DASHBOARD_URL         https://<your-project>.vercel.app            (required)
//   MAIL_TO               a@x.com, b@y.com                              (required to send)
//   MAIL_CC               optional
//   MAIL_FROM             optional, defaults to SMTP_USER
//   SMTP_HOST / SMTP_PORT / SMTP_USER / SMTP_PASS                      (required to send)
//   VERCEL_BYPASS_TOKEN   optional, if Vercel Deployment Protection is on
// Run with --dry-run (or without SMTP settings) to only create the files in report-out/.
import fs from 'node:fs';
import path from 'node:path';
import { chromium } from 'playwright';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';

const env = process.env;
const BASE = (env.DASHBOARD_URL || '').trim().replace(/\/+$/, '').replace(/#.*$/, '');
const OUT = path.resolve(env.OUT_DIR || 'report-out');
const DRY = process.argv.includes('--dry-run') || !env.SMTP_HOST;
const PAGES = [
  ['ai', 'AI Insights'],
  ['tickets', 'Ticket Performance Dashboard'],
  ['tat', 'TAT Dashboard'],
  ['inventory', 'Inventory Dashboard'],
  ['requirement', 'Inventory Requirement'],
];

if (!BASE) { console.log('DASHBOARD_URL is not set yet — skipping. Add it under Settings → Secrets and variables → Actions → Variables.'); process.exit(0); }
fs.mkdirSync(OUT, { recursive: true });

const ist = (d = new Date()) => d.toLocaleString('en-IN', { timeZone: 'Asia/Kolkata', day: '2-digit', month: 'short', year: 'numeric' });
const istTime = (d = new Date()) => d.toLocaleString('en-IN', { timeZone: 'Asia/Kolkata', hour: '2-digit', minute: '2-digit', hour12: true });
const today = ist();
const stamp = new Date().toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' });
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

async function capture() {
  const browser = await chromium.launch(env.CHROME_PATH ? { executablePath: env.CHROME_PATH } : {});
  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, acceptDownloads: true,
    locale: 'en-IN', timezoneId: 'Asia/Kolkata', colorScheme: 'light',
  });
  const host = new URL(BASE).host;
  if (env.VERCEL_BYPASS_TOKEN) {
    await context.route('**/*', (route, req) => {
      if (new URL(req.url()).host !== host) return route.continue();
      return route.continue({ headers: { ...req.headers(), 'x-vercel-protection-bypass': env.VERCEL_BYPASS_TOKEN, 'x-vercel-set-bypass-cookie': 'true' } });
    });
  }
  const page = await context.newPage();
  await page.addInitScript(() => { try { localStorage.setItem('mi-theme', 'light'); } catch (e) { /* ignore */ } });
  console.log('Opening', BASE);
  await page.goto(BASE + '/', { waitUntil: 'load', timeout: 120000 });

  // Wait for live data (or the error state)
  await page.waitForFunction(() => {
    const u = document.querySelector('#upto');
    return (u && u.textContent.trim() !== '—') || document.querySelector('#livePill.err');
  }, null, { timeout: 180000 });
  if (await page.$('#livePill.err')) {
    const msg = await page.$eval('#banner', (e) => e.innerText).catch(() => 'unknown error');
    throw new Error('Dashboard could not load data from SharePoint: ' + msg);
  }
  await page.waitForTimeout(2000);
  // Print-friendly tweaks: no sticky bars, no tooltips, chat panel at natural height
  await page.addStyleTag({ content: `
    .filters { position: static !important; }
    .chat { position: static !important; height: 560px !important; }
    .viz-tip, .toast { display: none !important; }
    .tbl-wrap { max-height: 520px !important; }` });

  const summary = await page.evaluate(() => {
    const txt = (sel) => { const e = document.querySelector(sel); return e ? e.innerText.trim() : ''; };
    const kpis = Array.from(document.querySelectorAll('#kpiTickets .kpi')).map((k) => ({ t: k.querySelector('h4')?.innerText.trim(), v: k.querySelector('.v')?.innerText.trim() }));
    const items = (sel, n) => Array.from(document.querySelectorAll(sel)).slice(0, n).map((li) => {
      const d = li.querySelector(':scope > div') || li; const c = d.cloneNode(true); c.querySelectorAll('.chipline').forEach((x) => x.remove()); return c.innerText.trim();
    });
    return {
      upto: txt('#upto'), synced: txt('#synced'), kpis,
      score: txt('.ring b'), parts: Array.from(document.querySelectorAll('.hero-parts li')).map((li) => [li.querySelector('span')?.innerText, li.querySelector('b')?.innerText]),
      attention: items('.ins.bad .ins-list li', 4), actions: items('.ins.act .ins-list li', 6),
    };
  });

  const shots = [];
  for (const [key, title] of PAGES) {
    await page.click(`.tab[data-page="${key}"]`);
    await page.mouse.move(2, 2);
    await page.evaluate(() => window.scrollTo(0, 0));
    await page.waitForTimeout(1200);
    const file = path.join(OUT, `${String(shots.length + 1).padStart(2, '0')}_${key}.jpg`);
    await page.screenshot({ path: file, fullPage: true, type: 'jpeg', quality: 80 });
    console.log('Screenshot', title, '->', path.basename(file));
    shots.push({ key, title, file, cid: `page_${key}@miticket` });
  }

  // Full Excel report (no filters applied) from the dashboard's own download
  await page.click('.tab[data-page="tickets"]');
  await page.click('#dlBtn');
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 120000 }), page.click('#dlFiltered')]);
  const xlsx = path.join(OUT, `Xiaomi_VM_Ticket_Report_${stamp}.xlsx`);
  await dl.saveAs(xlsx);
  console.log('Excel ->', path.basename(xlsx));

  await browser.close();
  return { summary, shots, xlsx };
}

async function buildPdf(shots, file) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.HelveticaBold);
  for (const s of shots) {
    const img = await pdf.embedJpg(fs.readFileSync(s.file));
    const w = 842, scale = w / img.width, h = img.height * scale; // A4-landscape width, full height
    const p = pdf.addPage([w, h + 28]);
    p.drawRectangle({ x: 0, y: h, width: w, height: 28, color: rgb(1, 0.41, 0) });
    p.drawText(`${s.title}  ·  ${today}`, { x: 12, y: h + 9, size: 11, font, color: rgb(1, 1, 1) });
    p.drawImage(img, { x: 0, y: 0, width: w, height: h });
  }
  fs.writeFileSync(file, await pdf.save());
  console.log('PDF ->', path.basename(file));
}

function buildHtml({ summary, shots }, imgSrc) {
  const kpiCells = summary.kpis.map((k) => `<td style="padding:10px 12px;border:1px solid #eee;border-left:4px solid #ff6900;background:#fff;vertical-align:top;width:20%">
      <div style="font:600 11px Arial;color:#666">${esc(k.t)}</div><div style="font:800 20px Arial;color:#191919;margin-top:4px">${esc(k.v)}</div></td>`);
  const rows = [kpiCells.slice(0, 5), kpiCells.slice(5, 10)].filter((r) => r.length).map((r) => `<tr>${r.join('')}</tr>`).join('');
  const list = (arr) => arr.map((t) => `<li style="margin:4px 0">${esc(t)}</li>`).join('');
  const sections = shots.map((s) => `
    <tr><td style="padding:22px 0 8px"><table width="100%" cellpadding="0" cellspacing="0"><tr>
      <td style="font:800 17px Arial;color:#191919;border-left:4px solid #ff6900;padding-left:10px">${esc(s.title)}</td>
      <td align="right"><a href="${esc(BASE)}/#page=${s.key}" style="font:600 12px Arial;color:#e85d00;text-decoration:none">Open live page →</a></td></tr></table></td></tr>
    <tr><td><img src="${imgSrc(s)}" alt="${esc(s.title)}" width="1000" style="width:100%;max-width:1000px;height:auto;border:1px solid #e5e7eb;border-radius:6px;display:block"></td></tr>`).join('');
  return `<!DOCTYPE html><html><body style="margin:0;background:#f3f4f6">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#f3f4f6"><tr><td align="center" style="padding:20px 10px">
<table width="1000" cellpadding="0" cellspacing="0" style="max-width:1000px;width:100%">
  <tr><td style="background:#16181d;border-radius:10px 10px 0 0;padding:18px 22px">
    <div style="font:800 20px Arial;color:#fff">Xiaomi VM Ticket Dashboard · Daily Report</div>
    <div style="font:13px Arial;color:#b9bec7;margin-top:4px">${esc(today)} · Data updated upto <b style="color:#34d399">${esc(summary.upto)}</b> · Synced ${esc(summary.synced)}</div>
  </td></tr>
  <tr><td style="background:#ff6900;height:4px;font-size:0;line-height:0">&nbsp;</td></tr>
  <tr><td style="background:#fff;padding:18px 22px;font:14px Arial;color:#191919">
    Hi all,<br><br>Please find today's VM ticket, TAT and inventory status below. The full data (Excel) and a PDF of all dashboard pages are attached.
    ${summary.score ? `<p style="margin:14px 0 6px;font:700 14px Arial">Program health score: <span style="color:#e85d00">${esc(summary.score)}/100</span>
      <span style="font:12px Arial;color:#666">(${summary.parts.map(([n, v]) => `${esc(n)} ${esc(v)}`).join(' · ')})</span></p>` : ''}
    <table width="100%" cellpadding="0" cellspacing="6" style="margin-top:8px">${rows}</table>
    ${summary.attention.length ? `<p style="margin:16px 0 4px;font:700 14px Arial;color:#b42324">Needs attention</p><ul style="margin:0;padding-left:20px;font:13px Arial">${list(summary.attention)}</ul>` : ''}
    ${summary.actions.length ? `<p style="margin:14px 0 4px;font:700 14px Arial;color:#e85d00">Top actions</p><ol style="margin:0;padding-left:20px;font:13px Arial">${list(summary.actions)}</ol>` : ''}
    <p style="margin:16px 0 0"><a href="${esc(BASE)}" style="display:inline-block;background:#ff6900;color:#fff;font:700 13px Arial;padding:10px 18px;border-radius:6px;text-decoration:none">Open live dashboard</a></p>
  </td></tr>
  <tr><td style="background:#fff;padding:0 22px 22px"><table width="100%" cellpadding="0" cellspacing="0">${sections}</table></td></tr>
  <tr><td style="padding:14px;text-align:center;font:11px Arial;color:#999">Automated daily email · Xiaomi VM Program · generated ${esc(istTime())} IST</td></tr>
</table></td></tr></table></body></html>`;
}

async function main() {
  const cap = await capture();
  const pdfFile = path.join(OUT, `Xiaomi_VM_Dashboard_${stamp}.pdf`);
  await buildPdf(cap.shots, pdfFile);
  const subject = `Xiaomi VM Ticket Dashboard – Daily Report – ${today} (data upto ${cap.summary.upto})`;
  // Local preview of the email
  fs.writeFileSync(path.join(OUT, 'email-preview.html'), buildHtml(cap, (s) => path.basename(s.file)));
  if (DRY) { console.log('Dry run: email not sent. Files are in', OUT); console.log('Subject:', subject); return; }

  const to = (env.MAIL_TO || '').split(/[,;]/).map((x) => x.trim()).filter(Boolean);
  if (!to.length) throw new Error('MAIL_TO is not set.');
  const { default: nodemailer } = await import('nodemailer');
  const port = Number(env.SMTP_PORT || 587);
  const transporter = nodemailer.createTransport({
    host: env.SMTP_HOST, port, secure: port === 465, requireTLS: port !== 465,
    auth: { user: env.SMTP_USER, pass: env.SMTP_PASS },
  });
  const info = await transporter.sendMail({
    from: env.MAIL_FROM || env.SMTP_USER,
    to, cc: (env.MAIL_CC || '').split(/[,;]/).map((x) => x.trim()).filter(Boolean),
    subject,
    html: buildHtml(cap, (s) => 'cid:' + s.cid),
    attachments: [
      ...cap.shots.map((s) => ({ filename: path.basename(s.file), path: s.file, cid: s.cid, contentDisposition: 'inline' })),
      { filename: path.basename(cap.xlsx), path: cap.xlsx },
      { filename: path.basename(pdfFile), path: pdfFile },
    ],
  });
  console.log('Email sent:', info.messageId, 'to', to.join(', '));
}

main().catch((e) => { console.error(e); process.exit(1); });
