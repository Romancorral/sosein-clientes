// Vercel serverless function — proxy para Google Apps Script
// Evita el problema de CORS/redirect de Safari con Apps Script

const GAS_URL = 'https://script.google.com/macros/s/AKfycbzqeI2oSvDp-nzRZFCyDGznVBJ_ILR8vmadR9zZA0DdAtFbrwkpzDzVjZh4pxq-OPXU/exec';

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  try {
    let gasRes;
    if (req.method === 'GET') {
      const qs = new URLSearchParams(req.query).toString();
      gasRes = await fetch(`${GAS_URL}${qs ? '?' + qs : ''}`, { redirect: 'follow' });
    } else {
      gasRes = await fetch(GAS_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(req.body),
        redirect: 'follow'
      });
    }
    const text = await gasRes.text();
    res.setHeader('Content-Type', 'application/json');
    return res.status(200).send(text);
  } catch (e) {
    return res.status(500).json({ ok: false, error: e.message });
  }
};
