// Vercel serverless function — proxy para Google Apps Script
const GAS_URL = 'https://script.google.com/macros/s/AKfycbzqeI2oSvDp-nzRZFCyDGznVBJ_ILR8vmadR9zZA0DdAtFbrwkpzDzVjZh4pxq-OPXU/exec';

module.exports = async function handler(req, res) {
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
      // Vercel puede pasar body ya parseado como objeto, o como string — manejar ambos casos
      const bodyStr = typeof req.body === 'string' ? req.body : JSON.stringify(req.body);
      // Si body está vacío, leer el raw body del stream
      if (!req.body || bodyStr === '{}' || bodyStr === 'null') {
        return res.status(400).json({ ok: false, error: 'Body vacío: ' + JSON.stringify(req.body) });
      }
      gasRes = await fetch(GAS_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: bodyStr,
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
};
