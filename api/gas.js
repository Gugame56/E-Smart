const VALID_FN_NAME = /^[A-Za-z_$][A-Za-z0-9_$]*$/;

/**
 * Reads and parses the JSON body from either Vercel's pre-parsed req.body or a raw Node stream.
 */
async function readJsonBody(req) {
  if (req.body !== undefined && req.body !== null) {
    if (typeof req.body === 'string') {
      return req.body ? JSON.parse(req.body) : {};
    }
    return req.body;
  }
  const chunks = [];
  for await (const chunk of req) {
    chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
  }
  const raw = Buffer.concat(chunks).toString('utf8').trim();
  return raw ? JSON.parse(raw) : {};
}

/**
 * Vercel Serverless Function that proxies RPC calls from the frontend to Google Apps Script doPost().
 */
export default async function handler(req, res) {
  if (req.method === 'OPTIONS') {
    res.status(204).end();
    return;
  }

  if (req.method !== 'POST') {
    res.status(405).json({ ok: false, error: 'Method not allowed. Use POST.' });
    return;
  }

  const webappUrl = (process.env.GAS_WEBAPP_URL || '').trim();
  const apiSecret = (process.env.GAS_API_SECRET || '').trim();

  if (!webappUrl) {
    res.status(500).json({
      ok: false,
      error: 'Missing GAS_WEBAPP_URL environment variable on Vercel.'
    });
    return;
  }

  let body;
  try {
    body = await readJsonBody(req);
  } catch (err) {
    res.status(400).json({ ok: false, error: 'Invalid JSON request body.' });
    return;
  }

  const fn = typeof body.fn === 'string' ? body.fn.trim() : '';
  const args = Array.isArray(body.args) ? body.args : [];

  if (!fn || !VALID_FN_NAME.test(fn)) {
    res.status(400).json({ ok: false, error: 'Invalid or missing function name.' });
    return;
  }

  try {
    const upstream = await fetch(webappUrl, {
      method: 'POST',
      redirect: 'follow',
      headers: {
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        fn,
        args,
        secret: apiSecret
      })
    });

    const rawText = await upstream.text();
    let parsed;
    try {
      parsed = JSON.parse(rawText);
    } catch {
      const preview = rawText.slice(0, 180).replace(/\s+/g, ' ');
      res.status(502).json({
        ok: false,
        error: `Apps Script returned non-JSON response (HTTP ${upstream.status}). Check that Web App is deployed with access "Anyone" and includes RpcBridge.js.`,
        detail: preview
      });
      return;
    }

    if (!parsed || parsed.ok === false) {
      res.status(500).json({
        ok: false,
        error: (parsed && parsed.error) || 'Apps Script execution failed.'
      });
      return;
    }

    res.status(200).json({
      ok: true,
      result: parsed.result === undefined ? null : parsed.result
    });
  } catch (err) {
    res.status(502).json({
      ok: false,
      error: err instanceof Error ? err.message : 'Failed to reach Google Apps Script Web App.'
    });
  }
}
