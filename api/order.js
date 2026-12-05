// Vercel Serverless Function — يرسل نسخة من كل طلب «الدفع عند الاستلام» (COD) إلى واتساب صاحب المشروع.
// تلغرام يتكفّل به بوت Google Sheet. طلبات CCP/Drive يصلها واتساب مع الوصل عبر /api/receipt.
// متغيّرات البيئة (موجودة أصلاً لـ receipt.js): WA_TOKEN, WA_PHONE_ID, OWNER_PHONE
// ملاحظة: واتساب يقبل رسالة نصية حرّة فقط خلال 24 ساعة من آخر رسالة أرسلتها أنت إلى رقم الأعمال.
const { hostAllowed, clientIp, allow } = require('../lib/guard');

const WA_TOKEN = process.env.WA_TOKEN;
const PHONE_ID = process.env.WA_PHONE_ID;
const OWNER = String(process.env.OWNER_PHONE || '').replace(/\D/g, '');
const V = 'v21.0';

const clean = (v, n = 120) => (typeof v === 'string' ? v.replace(/[\r\u0000-\u001f\u007f]+/g, ' ').trim().slice(0, n) : '');
function money(v) {
  const n = Number(v);
  return isFinite(n) && n >= 0 && n <= 1000000 ? Math.round(n) : null;
}
const seen = new Map(); // منع التكرار (أفضل جهد)

module.exports = async (req, res) => {
  if (req.method !== 'POST') return res.status(405).json({ ok: false });
  if (!hostAllowed(req)) return res.status(403).json({ ok: false });
  if (!allow('order:' + clientIp(req), 20, 10 * 60 * 1000)) return res.status(429).json({ ok: false });
  if (!WA_TOKEN || !PHONE_ID || !OWNER) return res.status(500).json({ ok: false });

  let b = req.body;
  if (typeof b === 'string') { try { b = JSON.parse(b); } catch (e) { b = {}; } }
  b = b && typeof b === 'object' ? b : {};

  const orderId = clean(b.orderId, 30);
  if (!/^HN-\d{6}-[A-Z2-9]{4}$/.test(orderId)) return res.status(400).json({ ok: false, error: 'bad order id' });
  if (clean(b.paymentMethod, 40) !== 'الدفع عند الاستلام') return res.status(200).json({ ok: true, skipped: true });
  const total = money(b.total);
  if (total === null) return res.status(400).json({ ok: false, error: 'bad amount' });
  if (seen.has(orderId)) return res.status(200).json({ ok: true, dup: true });
  seen.set(orderId, Date.now());
  if (seen.size > 500) seen.delete(seen.keys().next().value);

  const d = new Date();
  const p2 = (n) => String(n).padStart(2, '0');
  const al = new Date(d.getTime() + (d.getTimezoneOffset() + 60) * 60000); // الجزائر UTC+1
  const when = al.getFullYear() + '-' + p2(al.getMonth() + 1) + '-' + p2(al.getDate()) + ' ' + p2(al.getHours()) + ':' + p2(al.getMinutes());
  const body = [
    '🛍 طلب جديد: ' + orderId,
    '📅 التاريخ: ' + when,
    '👤 الزبون: ' + clean(b.fullName, 80),
    '📞 الهاتف: ' + clean(b.phone, 20),
    '📍 الولاية: ' + clean(b.wilaya, 40),
    '📍 البلدية: ' + clean(b.commune, 60),
    '📦 المنتج: ' + clean(b.product, 120),
    '💵 الإجمالي النهائي شامل التوصيل: ' + total + ' DA',
  ].join('\n');

  try {
    const r = await fetch(`https://graph.facebook.com/${V}/${PHONE_ID}/messages`, {
      method: 'POST',
      headers: { Authorization: 'Bearer ' + WA_TOKEN, 'Content-Type': 'application/json' },
      body: JSON.stringify({ messaging_product: 'whatsapp', to: OWNER, type: 'text', text: { body } }),
    });
    if (!r.ok) {
      const j = await r.json().catch(() => ({}));
      console.error('order: wa send failed', r.status, j.error && j.error.message);
      seen.delete(orderId);
      return res.status(502).json({ ok: false });
    }
    return res.status(200).json({ ok: true });
  } catch (e) {
    console.error('order: upstream error');
    seen.delete(orderId);
    return res.status(502).json({ ok: false });
  }
};
