// Vercel serverless function: /api/chat
// Optional Claude-powered answers for the dashboard's "Ask the dashboard" panel.
// Turned on by setting ANTHROPIC_API_KEY in Vercel (Settings -> Environment Variables).
// Without it, GET returns { enabled: false } and the page uses its built-in analyst.
// The browser sends a compact summary of the filtered data; nothing is stored.
const SYSTEM = `You are the analyst inside the Xiaomi India Visual Merchandising (VM) ticket dashboard run by Channelplay.
VMs raise tickets for display products at stores; ZRMs approve them; VMs execute (deploy) them; AOMs approve the execution.
Answer only from the JSON data provided with each question. Do not invent numbers; if the data does not cover something, say so.
Be concise and practical: start with the direct answer, then short bullet points with specific names and numbers,
and end with 1-3 concrete recommended actions when the question is about performance or improvement.
Use plain English that a field operations manager understands. Use Indian number formatting (e.g. 1,23,456 is fine, or 123,456).`;

export default async function handler(req, res) {
  const key = process.env.ANTHROPIC_API_KEY;
  res.setHeader('Cache-Control', 'no-store');
  if (req.method === 'GET') { res.status(200).json({ enabled: !!key }); return; }
  if (req.method !== 'POST') { res.status(405).json({ error: 'Use POST' }); return; }
  if (!key) { res.status(501).json({ error: 'no_key' }); return; }
  try {
    let body = req.body;
    if (typeof body === 'string') body = JSON.parse(body || '{}');
    body = body || {};
    const question = String(body.question || '').slice(0, 1500).trim();
    if (!question) { res.status(400).json({ error: 'Empty question' }); return; }
    const context = JSON.stringify(body.context || {}).slice(0, 80000);
    const history = (Array.isArray(body.history) ? body.history : []).slice(-6)
      .map((h) => ({ role: h.role === 'assistant' ? 'assistant' : 'user', content: String(h.content || '').slice(0, 4000) }))
      .filter((h) => h.content);
    while (history.length && history[0].role !== 'user') history.shift();
    const messages = [...history, { role: 'user', content: `Dashboard data (JSON, already filtered as the user sees it):\n${context}\n\nQuestion: ${question}` }];
    const r = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01', 'content-type': 'application/json' },
      body: JSON.stringify({ model: process.env.ANTHROPIC_MODEL || 'claude-sonnet-5-5', max_tokens: 1200, system: SYSTEM, messages }),
    });
    const j = await r.json();
    if (!r.ok) { res.status(502).json({ error: (j && j.error && j.error.message) || `Claude API returned ${r.status}` }); return; }
    const answer = (j.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('\n').trim();
    res.status(200).json({ answer: answer || 'No answer returned.', model: j.model });
  } catch (e) {
    res.status(500).json({ error: String((e && e.message) || e) });
  }
}
