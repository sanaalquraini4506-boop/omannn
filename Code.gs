/**
 * قاعدة بيانات منصة «إرثُ عُمان الخالد» على Google Sheets
 * تحفظ مؤشرات الاستخدام وبطاقات «رسالة إلى عُمان» من كل الزوّار دون تسجيل دخول.
 *
 * التركيب:
 * 1) أنشئ جدول بيانات Google جديدًا، ثم: الإضافات ← Apps Script.
 * 2) احذف ما في المحرر والصق هذا الملف كاملًا، ثم احفظ.
 * 3) نشر ← نشر جديد ← النوع: تطبيق ويب.
 *    التنفيذ باسم: أنا — من يمكنه الوصول: أي شخص.
 * 4) انسخ «رابط تطبيق الويب» (ينتهي بـ /exec) وضعه في ملف index.html
 *    في السطر:  const ERTH_API = '';
 *
 * الإشراف: لإخفاء بطاقة غير لائقة اكتب «نعم» في عمود «مخفية» في ورقة البطاقات.
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();
const KEY_RE = /^(gov:)?[a-z]{2,20}$/;
const TOPICS = ['الخريطة والمحافظات','مواقع التراث العالمي','التراث المادي','التراث غير المادي','الشخصيات العُمانية','رؤية عُمان 2040'];
const ROLES = ['طالب/ة','معلم/ة','ولي أمر','زائر/ة'];
const STYLES = ['s-parch','s-red','s-sage'];

function sheet_(name, head) {
  let s = SS.getSheetByName(name);
  if (!s) { s = SS.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); s.setRightToLeft(true); }
  return s;
}
const visitsSheet_ = () => sheet_('المؤشرات', ['الوقت', 'الجهاز', 'النوع', 'المورد', 'القيمة']);
const cardsSheet_ = () => sheet_('البطاقات', ['الوقت', 'المعرّف', 'الاسم', 'الصفة', 'المجالات', 'النجوم', 'أدهشني', 'الرسالة', 'الشكل', 'مخفية']);

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
const clip_ = (v, n) => String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').replace(/^[=+\-@]/, "'$&").slice(0, n);

function stats_() {
  const rows = visitsSheet_().getDataRange().getValues().slice(1);
  const st = { sessions: 0, opens: {}, attempts: 0, scores: [], visitors: 0 };
  const sids = {};
  rows.forEach(r => {
    const sid = r[1], t = r[2], k = r[3], v = r[4];
    if (sid) sids[sid] = 1;
    if (t === 'session') st.sessions++;
    else if (t === 'open' && KEY_RE.test(k)) st.opens[k] = (st.opens[k] || 0) + 1;
    else if (t === 'quiz') { st.attempts++; st.scores.push(Number(v) || 0); }
  });
  st.visitors = Object.keys(sids).length;
  st.scores = st.scores.slice(-300);
  return st;
}

function cards_() {
  const rows = cardsSheet_().getDataRange().getValues().slice(1);
  return rows.filter(r => String(r[9]).trim() !== 'نعم').slice(-300).map(r => ({
    ts: r[0] instanceof Date ? r[0].getTime() : Number(r[0]) || 0,
    id: String(r[1]), name: String(r[2]), role: String(r[3]),
    topics: String(r[4]).split('،').map(x => x.trim()).filter(x => TOPICS.indexOf(x) > -1),
    stars: Number(r[5]) || 0, wow: String(r[6]), msg: String(r[7]), style: String(r[8])
  }));
}

function doGet() {
  return out_({ stats: stats_(), cards: cards_() });
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad_json' }); }
  const sid = clip_(b.sid, 20) || 'anon';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (b.action === 'events' && Array.isArray(b.events)) {
      const now = new Date();
      const rows = b.events.slice(0, 50).map(ev => {
        if (ev.t === 'session') return [now, sid, 'session', '', ''];
        if (ev.t === 'open' && KEY_RE.test(ev.k)) return [now, sid, 'open', ev.k, ''];
        if (ev.t === 'quiz') return [now, sid, 'quiz', 'quiz', Math.max(0, Math.min(100, Math.round(Number(ev.v) || 0)))];
        return null;
      }).filter(Boolean);
      if (rows.length) { const s = visitsSheet_(); s.getRange(s.getLastRow() + 1, 1, rows.length, 5).setValues(rows); }
    }
    if (b.action === 'card' && b.card) {
      const c = b.card, msg = clip_(c.msg, 280).trim();
      if (msg) {
        cardsSheet_().appendRow([
          new Date(), 'c' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
          clip_(c.name, 40), ROLES.indexOf(c.role) > -1 ? c.role : 'زائر/ة',
          (Array.isArray(c.topics) ? c.topics : []).filter(t => TOPICS.indexOf(t) > -1).join('، '),
          Math.max(0, Math.min(5, Math.round(Number(c.stars) || 0))),
          clip_(c.wow, 140), msg, STYLES.indexOf(c.style) > -1 ? c.style : 's-parch', ''
        ]);
      }
    }
  } finally { lock.releaseLock(); }
  return out_({ ok: true, stats: stats_(), cards: cards_() });
}
