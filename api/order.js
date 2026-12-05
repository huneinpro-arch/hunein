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

  const d = new Date();
  const p2 = (n) => String(n).padStart(2, '0');
  const algiers = new Date(d.getTime() + (d.getTimezoneOffset() + 60) * 60000); // الجزائر UTC+1 بلا توقيت صيفي
  const when = p2(algiers.getDate()) + '-' + p2(algiers.getMonth() + 1) + '-' + algiers.getFullYear() + ' ' + p2(algiers.getHours()) + ':' + p2(algiers.getMinutes());
  const phone = clean(b.phone, 20);
  const text = [
    '🛍 طلب جديد: ' + orderId,
    '📅 التاريخ: ' + when,
    '👤 الزبون: ' + clean(b.fullName, 80),
    '📍 الولاية: ' + clean(b.wilaya, 40),
    '📍 البلدية: ' + clean(b.commune, 60),
    '📞 الهاتف: ' + phone,
    '💰 الإجمالي شامل التوصيل: ' + total + ' دج',
  ].join('\n');
  const wa = '213' + phone.replace(/\D/g, '').slice(-9);
  const keyboard = [
    [{ text: '✅ تأكيد', callback_data: 'st:c:' + orderId }, { text: '❌ إلغاء', callback_data: 'st:x:' + orderId }],
    [{ text: '📵 لا يرد', callback_data: 'st:n:' + orderId }],
    /^0[567]\d{8}$/.test(phone) ? [{ text: '🟢 واتساب الزبون', url: 'https://wa.me/' + wa }] : null,
  ].filter(Boolean);

  try {
    const r = await fetch('https://api.telegram.org/bot' + TG_TOKEN + '/sendMessage', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ chat_id: TG_CHAT, text, reply_markup: { inline_keyboard: keyboard } }),
    });
    if (!r.ok) { seen.delete(orderId); return res.status(502).json({ ok: false }); }
    return res.status(200).json({ ok: true });
  } catch (e) {
    seen.delete(orderId);
    return res.status(502).json({ ok: false });
  }
};
