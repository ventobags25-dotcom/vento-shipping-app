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

// ======================================================================
// كوبون شكر للي يكتب تقييم
// كل ساعة بيقرا التقييمات الجديدة من Judge.me، وأي عميل كتب تقييم بعد تشغيل
// الخاصية بيوصله إيميل شكر فيه كود الخصم (مرة واحدة لكل إيميل)، أياً كان التقييم.
// الإعداد: REVIEW_COUPON_CODE في Settings، وبعدين شغّل rvCouponSetup مرة واحدة.
// ======================================================================
const RV_CTAB = 'كوبونات التقييم';
const RV_CHEAD = ['الإيميل', 'العميل', 'المنتج', 'التقييم', 'تاريخ التقييم', 'الحالة', 'آخر تحديث'];
const RV_RAPI = 'https://api.judge.me/api/v1/reviews';

function rvCouponSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(RV_CTAB);
  if (!sh) {
    sh = ss.insertSheet(RV_CTAB);
    sh.getRange(1, 1, 1, RV_CHEAD.length).setValues([RV_CHEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}

function rvReviews_(token, since) {
  const out = [];
  for (let page = 1; page <= 5; page++) {
    const r = UrlFetchApp.fetch(RV_RAPI + '?shop_domain=' + RV_SHOP + '&per_page=100&page=' + page,
      { headers: { 'X-Api-Token': token }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Judge.me رد بـ ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 150));
    const list = (JSON.parse(r.getContentText()).reviews) || [];
    list.forEach(v => out.push(v));
    if (list.length < 100) break;
    if (list.every(v => new Date(v.created_at) < since)) break;
  }
  return out;
}

// الإيميل مبني بجداول وألوان ثابتة، ومقفول على الوضع الفاتح عشان الآيفون والجيميل
// في الوضع الليلي مايقلبوش الألوان ويخفوا اللوجو والكود والزرار
function rvCouponHtml_(name, product, code, until) {
  const G = '#B8975A', K = '#111111';
  const hi = name ? 'Hi ' + name + ',' : 'Hi,';
  const td = (bg, st, html) => '<tr><td align="center" bgcolor="' + bg + '" style="background:' + bg + ';' + st + '">' + html + '</td></tr>';
  return '<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8">' +
    '<meta name="color-scheme" content="light only"><meta name="supported-color-schemes" content="light only">' +
    '<style>:root{color-scheme:light only;supported-color-schemes:light only}' +
    '[data-ogsc] .dk,[data-ogsb] .dk{background:' + K + ' !important;color:#ffffff !important}</style></head>' +
    '<body style="margin:0;padding:0;background:#f2f0ec" bgcolor="#f2f0ec">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#f2f0ec" style="background:#f2f0ec"><tr><td align="center" style="padding:28px 0">' +
    '<table role="presentation" width="480" cellpadding="0" cellspacing="0" style="width:100%;max-width:480px;font-family:Tahoma,Arial,sans-serif">' +
      td(K, 'padding:30px 20px 24px', '<div class="dk" style="font-family:Georgia,serif;font-size:32px;letter-spacing:10px;color:#ffffff">VÉNTO</div>' +
        '<div style="width:40px;height:1px;background:' + G + ';margin:14px auto 10px;font-size:0;line-height:0">&nbsp;</div>' +
        '<div dir="ltr" style="font-size:10px;letter-spacing:4px;color:' + G + '">LUXURY BAGS · EGYPT</div>') +
      td('#ffffff', 'padding:40px 28px 34px;color:#1a1a1a;font-size:15px;line-height:2;direction:rtl',
        '<div dir="ltr" style="font-size:11px;letter-spacing:5px;color:' + G + ';margin-bottom:14px">THANK YOU</div>' +
        '<div dir="ltr" style="font-family:Georgia,serif;font-size:26px;margin-bottom:12px;color:#1a1a1a">' + hi + '</div>' +
        'شكراً إنك كتبت رأيك' +
        (product ? '<div dir="ltr" style="font-weight:bold;font-size:14px;margin:2px 0">' + product + '</div>' : '<br>') +
        '<span style="color:#666666">رأيك بيفرق معانا ومع كل اللي بيشتري بعدك.</span>' +
        '<div style="height:1px;background:#eeeeee;margin:30px 0;font-size:0;line-height:0">&nbsp;</div>' +
        '<div>هدية مننا: خصم <b>١٠٪</b> على أوردرك الجاي</div>' +
        '<table role="presentation" align="center" cellpadding="0" cellspacing="0" style="margin:18px auto 6px;border:1px solid ' + G + '"><tr><td style="padding:6px">' +
          '<table role="presentation" cellpadding="0" cellspacing="0"><tr><td class="dk" bgcolor="' + K + '" dir="ltr" style="background:' + K + ';color:#ffffff;font-family:Georgia,serif;font-size:24px;letter-spacing:6px;padding:14px 34px">' + code + '</td></tr></table>' +
        '</td></tr></table>' +
        '<div style="font-size:12px;color:#999999">اكتب الكود في صفحة الدفع' + (until ? ' • صالح لحد ' + until : '') + '</div>' +
        '<table role="presentation" align="center" cellpadding="0" cellspacing="0" style="margin-top:28px"><tr><td class="dk" bgcolor="' + K + '" style="background:' + K + '">' +
          '<a href="' + RV_STORE + '" dir="ltr" style="display:inline-block;color:#ffffff;text-decoration:none;padding:15px 46px;font-size:12px;letter-spacing:4px">SHOP NOW</a>' +
        '</td></tr></table>') +
      td('#ffffff', 'border-top:1px solid #eeeeee;color:#999999;font-size:11px;padding:18px;line-height:1.8',
        'ضمان ٦٠ يوم • الدفع عند الاستلام • المعاينة قبل الدفع<br>' +
        '<a href="' + RV_STORE + '" style="color:' + G + ';text-decoration:none;letter-spacing:2px">ventostore.net</a>') +
    '</table></td></tr></table></body></html>';
}

function rvCoupons() { try { return rvCoupons_(); } catch (e) { log_('reviews', '', 'كوبونات: ' + String(e.message || e)); } }

function rvCoupons_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { busy: true };
  try {
    const token = rvToken_(), code = String(getSetting_('REVIEW_COUPON_CODE') || '').trim();
    const sinceV = getSetting_('REVIEW_COUPON_SINCE');
    if (!token || !code || !sinceV) return { error: 'ناقص JUDGEME_TOKEN أو REVIEW_COUPON_CODE أو REVIEW_COUPON_SINCE' };
    const since = new Date(sinceV);
    const untilV = getSetting_('REVIEW_COUPON_UNTIL');
    const until = untilV ? new Date(untilV) : null;
    if (until && new Date() > until) return { stopped: 'الكود خلص' };
    const untilTxt = until ? Utilities.formatDate(until, TZ, 'd/M/yyyy') : '';
    const sh = rvCouponSheet_(), done = {};
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
      .forEach(r => { if (r[0]) done[String(r[0]).trim().toLowerCase()] = 1; });
    const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    const rows = [];
    rvReviews_(token, since)
      .filter(v => !v.imported && new Date(v.created_at) >= since)
      .sort((a, b) => new Date(a.created_at) - new Date(b.created_at))
      .forEach(v => {
        const rv = v.reviewer || {}, email = rvFixEmail_(rv.email);
        if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,6}$/i.test(email) || done[email]) return;
        done[email] = 1;
        const name = String(rv.name || '').trim().split(/\s+/)[0] || '';
        const when = Utilities.formatDate(new Date(v.created_at), TZ, 'yyyy-MM-dd HH:mm');
        let status = 'اتبعتله الكود ✅';
        try {
          GmailApp.sendEmail(email, 'شكراً على رأيك، خصم ١٠٪ ليك من VÉNTO',
            'شكراً إنك كتبت رأيك. ده كود خصم ١٠٪ على أوردرك الجاي: ' + code + '\n' + RV_STORE,
            { name: 'VÉNTO', htmlBody: rvCouponHtml_(name, v.product_title, code, untilTxt) });
        } catch (e) { status = 'خطأ في الإرسال: ' + String(e.message || e).slice(0, 120); }
        rows.push([email, rv.name || '', v.product_title || '', v.rating || '', when, status, stamp]);
      });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, RV_CHEAD.length).setValues(rows);
    return { ok: true, sent: rows.length };
  } finally { lock.releaseLock(); }
}

// تجربة: يبعتلك انت الإيميل عشان تشوف شكله
function rvCouponTest() {
  const me = Session.getEffectiveUser().getEmail();
  const code = String(getSetting_('REVIEW_COUPON_CODE') || 'VENTO10').trim();
  const u = getSetting_('REVIEW_COUPON_UNTIL'), ut = u ? Utilities.formatDate(new Date(u), TZ, 'd/M/yyyy') : '';
  GmailApp.sendEmail(me, 'شكراً على رأيك، خصم ١٠٪ ليك من VÉNTO', 'كود الخصم: ' + code,
    { name: 'VÉNTO', htmlBody: rvCouponHtml_('Sara', 'Himawari Backpack', code, ut) });
  return 'اتبعت على ' + me;
}

function rvCouponSetup() {
  rvCouponSheet_();
  const st = SpreadsheetApp.getActive().getSheetByName(CTRL_SETTINGS);
  if (st && getSetting_('REVIEW_COUPON_SINCE') === null)
    st.appendRow(['REVIEW_COUPON_SINCE', Utilities.formatDate(new Date(), 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'"), 'الكوبون بيتبعت للتقييمات اللي بعد الميعاد ده بس']);
  if (st && getSetting_('REVIEW_COUPON_CODE') === null)
    st.appendRow(['REVIEW_COUPON_CODE', 'VENTO10', 'كود الخصم اللي بيتبعت للي يكتب تقييم']);
  if (st && getSetting_('REVIEW_COUPON_UNTIL') === null)
    st.appendRow(['REVIEW_COUPON_UNTIL', '2027-01-16T23:59:00+02:00', 'آخر ميعاد للكود، بعده الإيميلات بتقف (غيّره لو مدّيت الكود في شوبيفاي)']);
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'rvCoupons').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rvCoupons').timeBased().everyHours(1).create();
  return 'تمام: الكوبونات هتتبعت كل ساعة';
}
