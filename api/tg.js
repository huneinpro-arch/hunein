// Vercel Serverless Function — webhook بوت تلغرام: يعالج أزرار (تأكيد / إلغاء / لا يرد) تحت إشعار الطلب.
// يكتب الحالة على الرسالة نفسها ويُبقي الأزرار ليمكن تغييرها. لا يلمس الجدول.
// متغيّرات البيئة: TG_TOKEN, TG_CHAT_ID, TG_WEBHOOK_SECRET (نص عشوائي طويل، نفسه في setWebhook ← secret_token)
const TG_TOKEN = process.env.TG_TOKEN;
const TG_CHAT = String(process.env.TG_CHAT_ID || '').trim();
const SECRET = process.env.TG_WEBHOOK_SECRET;
const LABEL = { c: '✅ مؤكد', x: '❌ ملغى', n: '📵 لا يرد' };

const api = (m, body) => fetch('https://api.telegram.org/bot' + TG_TOKEN + '/' + m, {
  method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
});

module.exports = async (req, res) => {
  if (req.method !== 'POST') return res.status(405).end();
  if (!TG_TOKEN || !TG_CHAT || !SECRET) return res.status(500).end();
  if (req.headers['x-telegram-bot-api-secret-token'] !== SECRET) return res.status(403).end();
  let u = req.body;
  if (typeof u === 'string') { try { u = JSON.parse(u); } catch (e) { u = {}; } }
  const q = u && u.callback_query;
  if (!q || !q.message || String(q.message.chat && q.message.chat.id) !== TG_CHAT) return res.status(200).json({ ok: true });
  const m = /^st:([cxn]):(HN-\d{6}-[A-Z2-9]{4})$/.exec(String(q.data || ''));
  if (!m) { await api('answerCallbackQuery', { callback_query_id: q.id }); return res.status(200).json({ ok: true }); }
  const base = String(q.message.text || '').split('\n').filter((l) => !l.startsWith('الحالة:')).join('\n');
  try {
    await Promise.all([
      api('answerCallbackQuery', { callback_query_id: q.id, text: LABEL[m[1]] }),
      api('editMessageText', {
        chat_id: q.message.chat.id, message_id: q.message.message_id,
        text: base + '\nالحالة: ' + LABEL[m[1]],
        reply_markup: q.message.reply_markup || { inline_keyboard: [] },
      }),
    ]);
  } catch (e) { /* تلغرام يعيد المحاولة تلقائياً عند الفشل */ }
  return res.status(200).json({ ok: true });
};
