/**
 * Vento — طلبات التقييم (Judge.me)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Couriers.gs وباقي الملفات.
 *
 * كل يوم السكربت بيقرا تاب Orders في شيتات الشهر:
 *   - الأوردر اللي "حالة التسليم" بتاعته "تم الاستلام" (بوسطة أو مندوب) بس.
 *   - بيجيب المنتجات من عمود LINK، والإيميل من عمود EMIL، والاسم من "اسم العميل".
 *   - بيبعت لـ Judge.me يجدول إيميل طلب التقييم بعد ٣ أيام من الاستلام (REVIEW_DELAY_DAYS).
 *   - بيكتب الأوردر في تاب "طلبات التقييم" عشان مايتبعتش مرتين أبدًا.
 * اللي رفض أو رجّع أو استلم جزء مش بيتبعتله حاجة.
 *
 * محتاج في تاب Settings: JUDGEME_TOKEN (Private API token من Judge.me).
 *
 * التشغيل:
 *   1) rvSetup   مرة واحدة: بيعمل التاب والإعدادات وبيشغّل التايمر اليومي.
 *   2) rvTest    تجربة: بيبعت طلب تقييم لإيميلك انت بس (صاحب السكربت) على أول منتج.
 *   rvRun        هو اللي التايمر بيشغّله كل يوم (ممكن تشغّله بإيدك).
 */

const RV_TAB = 'طلبات التقييم';
const RV_HEAD = ['رقم الأوردر', 'العميل', 'الإيميل', 'المنتجات', 'تاريخ الاستلام', 'ميعاد الإيميل', 'الحالة', 'آخر تحديث'];
const RV_SHOP = 'fgcmyd-b6.myshopify.com';
const RV_STORE = 'https://ventostore.net';
const RV_API = 'https://judge.me/api/orders/send_manual_review_request';
const RV_MAX_PER_RUN = 80;

function rvToken_() { return String(getSetting_('JUDGEME_TOKEN') || '').trim(); }
function rvDelay_() { const v = Number(getSetting_('REVIEW_DELAY_DAYS')); return isNaN(v) || v < 0 ? 3 : v; }
function rvMaxAge_() { return Number(getSetting_('REVIEW_MAX_AGE_DAYS')) || 10; }
function rvH_(h) { return String(h || '').replace(/\s+/g, ' ').trim().toLowerCase(); }
function rvDMY_(d) { return Utilities.formatDate(d, TZ, 'dd/MM/yyyy'); }
function rvDay_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12); }

// ---------- كتالوج المنتجات (من صفحة المتجر العامة، من غير أي مفتاح) ----------
// مفتاح المطابقة: حروف وأرقام و# بس، عشان الاختلافات في المسافات والشرط والرموز
function rvKey_(t) { return String(t || '').toLowerCase().replace(/^\s*bundle\s*\|/, '').replace(/[^a-z0-9#]+/g, ''); }

function rvCatalog_() {
  const list = [], seen = {};
  for (let page = 1; page <= 10; page++) {
    const r = UrlFetchApp.fetch(RV_STORE + '/products.json?limit=250&page=' + page, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) break;
    const ps = (JSON.parse(r.getContentText()).products) || [];
    ps.forEach(p => {
      const k = rvKey_(p.title);
      if (k.length >= 6 && !seen[k]) { seen[k] = 1; list.push({ k: k, id: String(p.id), handle: p.handle, title: p.title }); }
    });
    if (ps.length < 250) break;
  }
  list.sort((x, y) => y.k.length - x.k.length);   // الأطول الأول عشان "Bag 10#" ماتتلخبطش مع "Bag 1#"
  return list;
}

// كل سطر في LINK: لو بيبدأ باسم منتج في المتجر (أو هو بداية اسم منتج واحد بس) يبقى منتج
function rvMatch_(line, cat) {
  const k = rvKey_(line.replace(/^[\s+#،,]+/, ''));
  if (k.length < 6) return null;
  for (let i = 0; i < cat.length; i++) if (k.indexOf(cat[i].k) === 0) return cat[i];
  const part = cat.filter(p => p.k.indexOf(k) === 0);
  return part.length ? part[part.length - 1] : null;
}

function rvParseLink_(text, cat) {
  const s = String(text || '');
  const m = /\/orders\/(\d+)/.exec(s) || /draft_orders\/(\d+)/.exec(s);
  const prods = [], seen = {};
  s.split(/[\r\n]+/).forEach(line => {
    if (/admin\.shopify\.com/.test(line)) return;
    const p = rvMatch_(line, cat);
    if (p && !seen[p.id]) { seen[p.id] = 1; prods.push(p); }
  });
  return { orderId: m ? m[1] : '', prods: prods };
}

// "12/3/2026" في عمود آخر تحديث بوسطة = شهر/يوم/سنة
function rvDate_(v) {
  if (v instanceof Date && !isNaN(v)) return rvDay_(v);
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(v || '').trim());
  return m ? new Date(+m[3], +m[1] - 1, +m[2], 12) : null;
}

// "December 4, 2026" أو Date في عمود تاريخ عمل الأوردر
function rvOrderDate_(v) {
  if (v instanceof Date && !isNaN(v)) return rvDay_(v);
  const d = new Date(String(v || '').trim());
  return isNaN(d) ? null : rvDay_(d);
}

// ---------- قراءة تاب Orders ----------
function rvOrders_() {
  const out = [];
  monthFiles_().forEach(f => {
    const ss = SpreadsheetApp.openById(f.getId());
    const sh = ss.getSheetByName('Orders');
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getDataRange().getValues();
    const head = vals[0].map(rvH_);
    const col = names => head.findIndex(h => names.some(n => h === n || h.indexOf(n) === 0));
    const c = {
      status: col(['حالة التسليم']), name: col(['اسم العميل']), email: col(['emil', 'email', 'الإيميل']),
      link: col(['link']), bosta: col(['حالة بوسطة']), bostaAt: col(['آخر تحديث بوسطة']),
      date: col(['تاريخ عمل الاوردر', 'تاريخ عمل الأوردر'])
    };
    if (c.status < 0 || c.link < 0 || c.email < 0) { log_('reviews', '', 'أعمدة ناقصة في ' + ss.getName()); return; }
    for (let r = 1; r < vals.length; r++) {
      const row = vals[r];
      if (String(row[c.status] || '').trim() !== 'تم الاستلام') continue;
      out.push({
        file: ss.getName(), row: row,
        name: c.name >= 0 ? String(row[c.name] || '').replace(/\s+/g, ' ').trim() : '',
        email: rvFixEmail_(row[c.email]),
        bostaSt: c.bosta >= 0 ? String(row[c.bosta] || '').trim() : '',
        link: row[c.link],
        at: c.bosta >= 0 && String(row[c.bosta] || '').trim() === 'Delivered' && c.bostaAt >= 0 ? rvDate_(row[c.bostaAt]) : null,
        ordered: c.date >= 0 ? rvOrderDate_(row[c.date]) : null
      });
    }
  });
  return out;
}

// أخطاء الكتابة المتكررة في الشيت: .comm و yhoo و agmil ...
function rvFixEmail_(v) {
  return String(v || '').trim().replace(/\s+/g, '').toLowerCase()
    .replace(/\.(com|net|org|edu)\1*m+$/, '.$1').replace(/\.eduu$/, '.edu')
    .replace(/@(gmial|gmai|gamil|agmil|gmail)\.(co|con|cm|om)$/, '@gmail.com')
    .replace(/@(yhoo|yaho|yahooo)\./, '@yahoo.')
    .replace(/@(hotmial|hotmal)\./, '@hotmail.');
}

// ---------- تاب طلبات التقييم ----------
function rvSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(RV_TAB);
  if (!sh) {
    sh = ss.insertSheet(RV_TAB);
    sh.getRange(1, 1, 1, RV_HEAD.length).setValues([RV_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}
function rvDone_(sh) {
  const n = sh.getLastRow() - 1, done = {};
  if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach(r => { if (r[0]) done[String(r[0])] = 1; });
  return done;
}

// ---------- الإرسال لـ Judge.me ----------
function rvSend_(token, o, p, at, when) {
  const r = UrlFetchApp.fetch(RV_API, {
    method: 'post', muteHttpExceptions: true,
    payload: {
      api_token: token, shop_domain: RV_SHOP,
      reviewer_name: o.name || 'عميل VÉNTO', reviewer_email: o.email,
      shopify_product_id: p.id, product_handle: p.handle,
      fulfilled_at: rvDMY_(at), processed_at: rvDMY_(when), quantity: 1
    }
  });
  const code = r.getResponseCode();
  return { ok: code >= 200 && code < 300, code: code, body: r.getContentText().slice(0, 200) };
}

// ---------- التشغيل اليومي ----------
function rvRun() { try { return rvRun_(); } catch (e) { log_('reviews', '', String(e.message || e)); } }

function rvRun_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { busy: true };
  try {
    const token = rvToken_();
    if (!token) { log_('reviews', '', 'JUDGEME_TOKEN مش موجود في Settings'); return { error: 'no token' }; }
    const sh = rvSheet_(), done = rvDone_(sh), cat = rvCatalog_();
    const today = rvDay_(new Date()), delay = rvDelay_(), maxAge = rvMaxAge_();
    const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    const rows = [];
    let sent = 0;
    rvOrders_().forEach(o => {
      if (rows.length >= RV_MAX_PER_RUN) return;
      const x = rvParseLink_(o.link, cat);
      if (!x.orderId || done[x.orderId]) return;
      done[x.orderId] = 1;
      // من غير تاريخ بوسطة (مندوب): تاريخ الأوردر + يومين، ومش بعد النهارده
      let at = o.at;
      if (!at && o.ordered) at = new Date(Math.min(today.getTime(), o.ordered.getTime() + 2 * DAY));
      if (!at) at = today;
      const names = x.prods.map(p => p.title).join(' + ');
      const base = [x.orderId, o.name, o.email, names, Utilities.formatDate(at, TZ, 'yyyy-MM-dd')];
      // لو بوسطة كاتبة حالة تانية غير Delivered (مرتجع مثلاً) مانبعتش
      if (o.bostaSt && o.bostaSt !== 'Delivered') { rows.push(base.concat(['', 'بوسطة مش كاتبة Delivered (' + o.bostaSt + ')', stamp])); return; }
      if ((today - at) / DAY > maxAge) { rows.push(base.concat(['', 'قديم، اتسلم قبل تشغيل الخاصية', stamp])); return; }
      if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,6}$/i.test(o.email)) { rows.push(base.concat(['', o.email ? 'الإيميل شكله غلط' : 'مفيش إيميل', stamp])); return; }
      if (!x.prods.length) { rows.push(base.concat(['', 'مش لاقي المنتج في المتجر', stamp])); return; }
      const when = new Date(at.getTime() + delay * DAY);
      const res = x.prods.map(p => rvSend_(token, o, p, at, when));
      const bad = res.filter(r => !r.ok);
      if (!bad.length) sent++;
      rows.push(base.concat([Utilities.formatDate(when, TZ, 'yyyy-MM-dd'),
        bad.length ? 'خطأ من Judge.me ' + bad[0].code + ': ' + bad[0].body : 'اتجدول في Judge.me ✅', stamp]));
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, RV_HEAD.length).setValues(rows);
    return { ok: true, added: rows.length, sent: sent };
  } finally { lock.releaseLock(); }
}

// ---------- تجربة على إيميلك انت ----------
function rvTest() {
  const token = rvToken_();
  if (!token) throw new Error('حط JUDGEME_TOKEN في تاب Settings الأول');
  const me = Session.getEffectiveUser().getEmail();
  const cat = rvCatalog_();
  if (!cat.length) throw new Error('مش قادر أقرا منتجات المتجر');
  const p = cat[0], now = rvDay_(new Date());
  const r = rvSend_(token, { name: 'تجربة VÉNTO', email: me }, p, now, now);
  const msg = (r.ok ? '✅ اتبعت. هيوصلك إيميل من Judge.me على ' + me + ' خلال حوالي ١٠ دقايق، على منتج: ' + p.title
                    : '❌ Judge.me رد بـ ' + r.code + ': ' + r.body);
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

// ---------- الإعداد مرة واحدة ----------
function rvSetup() {
  rvSheet_();
  const st = SpreadsheetApp.getActive().getSheetByName(CTRL_SETTINGS);
  if (st) {
    [['REVIEW_DELAY_DAYS', 3, 'طلب التقييم يتبعت بعد كام يوم من الاستلام'],
     ['REVIEW_MAX_AGE_DAYS', 10, 'الأوردرات اللي اتسلمت من أكتر من كده مش بيتبعتلها (أول تشغيل)']
    ].forEach(d => { if (getSetting_(d[0]) === null) st.appendRow(d); });
  }
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'rvRun').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rvRun').timeBased().everyDays(1).atHour(11).inTimezone(TZ).create();
  return 'تمام: التاب اتعمل والتايمر هيشتغل كل يوم الساعة ١١ الصبح';
}
