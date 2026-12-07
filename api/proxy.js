// Vercel serverless function — proxy para Google Apps Script
// bodyParser: false para recibir el body raw sin que Vercel lo parsee

const GAS_URL = 'https://script.google.com/macros/s/AKfycbzqeI2oSvDp-nzRZFCyDGznVBJ_ILR8vmadR9zZA0DdAtFbrwkpzDzVjZh4pxq-OPXU/exec';

function getRawBody(req) {
  return new Promise((resolve, reject) => {
    let data = '';
    req.on('data', chunk => { data += chunk; });
    req.on('end', () => resolve(data));
    req.on('error', reject);
  });
}

async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') return res.status(200).end();

  try {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 25000);

    let gasRes;
    if (req.method === 'GET') {
      const qs = new URLSearchParams(req.query).toString();
      gasRes = await fetch(`${GAS_URL}${qs ? '?' + qs : ''}`, {
        redirect: 'follow',
        signal: controller.signal
      });
    } else {
      const rawBody = await getRawBody(req);
      gasRes = await fetch(GAS_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: rawBody,
        redirect: 'follow',
        signal: controller.signal
      });
    }
    clearTimeout(timeout);
    const text = await gasRes.text();
    res.setHeader('Content-Type', 'application/json');
    return res.status(200).send(text);
  } catch (e) {
    const msg = e.name === 'AbortError' ? 'Timeout esperando Apps Script' : e.message;
    return res.status(500).json({ ok: false, error: msg });
  }
}

handler.config = { api: { bodyParser: false } };
module.exports = handler;
