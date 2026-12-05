// Vercel Serverless Function — يرسل إشعار تلغرام فوري عند كل طلب «الدفع عند الاستلام» (COD).
// طلبات بريدي موب / CCP تصل مع الوصل عبر /api/receipt، فلا تُرسَل هنا حتى لا تتكرّر.
// متغيّرات البيئة (نفس المستعملة في receipt.js، لا تضع المفاتيح داخل الملف أبداً):
//   TG_TOKEN    = رمز بوت تلغرام من @BotFather
//   TG_CHAT_ID  = معرّف محادثتك مع البوت
const { hostAllowed, clientIp, allow } = require('../lib/guard');

const TG_TOKEN = process.env.TG_TOKEN;
const TG_CHAT = String(process.env.TG_CHAT_ID || '').trim();

const clean = (v, n = 120) => (typeof v === 'string' ? v.replace(/[\r\u0000-\u001f\u007f]+/g, ' ').trim().slice(0, n) : '');
function money(v) {
  const n = Number(v);
  return isFinite(n) && n >= 0 && n <= 1000000 ? Math.round(n) : null;
}

// منع التكرار (أفضل جهد داخل نفس النسخة): نفس رقم الطلب لا يُرسَل مرتين
const seen = new Map();

module.exports = async (req, res) => {
  if (req.method !== 'POST') return res.status(405).json({ ok: false });
  if (!hostAllowed(req)) return res.status(403).json({ ok: false });
  if (!allow('order:' + clientIp(req), 20, 10 * 60 * 1000)) return res.status(429).json({ ok: false });
  if (!TG_TOKEN || !TG_CHAT) return res.status(500).json({ ok: false });

  let b = req.body;
  if (typeof b === 'string') { try { b = JSON.parse(b); } catch (e) { b = {}; } }
  b = b && typeof b === 'object' ? b : {};

  const orderId = clean(b.orderId, 30);
  if (!/^HN-\d{6}-[A-Z2-9]{4}$/.test(orderId)) return res.status(400).json({ ok: false, error: 'bad order id' });
  if (clean(b.paymentMethod, 40) !== 'الدفع عند الاستلام') return res.status(200).json({ ok: true, skipped: true });
  const total = money(b.total), price = money(b.price), shipping = money(b.shipping);
  if (total === null) return res.status(400).json({ ok: false, error: 'bad amount' });
  if (seen.has(orderId)) return res.status(200).json({ ok: true, dup: true });
  seen.set(orderId, Date.now());
  if (seen.size > 500) seen.delete(seen.keys().next().value);

  const text = [
    '🛒 طلب جديد (الدفع عند الاستلام)',
    'رقم الطلب: ' + orderId,
    'الاسم: ' + clean(b.fullName, 80),
    'الهاتف: ' + clean(b.phone, 20),
    'الطلب: ' + clean(b.items, 300),
    'الولاية: ' + clean(b.wilaya, 40) + ' - ' + clean(b.commune, 60),
    'التوصيل: ' + clean(b.delivery, 30) + ' (' + clean(b.deliveryCompany, 30) + ')',
    price !== null ? 'سعر الدورات: ' + price + ' دج' : '',
    shipping !== null ? 'التوصيل: ' + shipping + ' دج' : '',
    'المجموع عند الاستلام: ' + total + ' دج',
  ].filter(Boolean).join('\n');

  try {
    const r = await fetch('https://api.telegram.org/bot' + TG_TOKEN + '/sendMessage', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ chat_id: TG_CHAT, text: text.slice(0, 4000) }),
    });
    if (!r.ok) { seen.delete(orderId); return res.status(502).json({ ok: false }); }
    return res.status(200).json({ ok: true });
  } catch (e) {
    seen.delete(orderId);
    return res.status(502).json({ ok: false });
  }
};
