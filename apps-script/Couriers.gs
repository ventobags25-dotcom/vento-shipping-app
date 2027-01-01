/**
 * Vento — المناديب الخاصين (توصيل مكتب)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs و Auth.gs و Security.gs و Returns.gs و Alerts.gs و Money.gs.
 *
 * شركة المناديب عاملين شيت "طرود Vento" وإحنا عندنا صلاحية مشاهدة بس.
 * كل ١٠ دقايق السكربت بيقرا الشيت ده (من غير ما يعدّل فيه حاجة) وبيعمل:
 *   1) حالة التسليم في تاب Orders في شيت الشهر لوحدها (زي بوسطة):
 *        جاري التسليم / مع المندوب          → مع المندوب
 *        تم التوصيل / تم التسليم / تم التوريد → تم الاستلام
 *        مرتجع (أو المرتجع اتسلم لنا)        → رفض الاستلام + حالة المرتجع
 *      الربط برقم الموبايل + تاريخ الأوردر. اللي مش واضح بيروح لتاب "مراجعة المناديب" ومش بيتكتب.
 *   2) فلوس المناديب: كل توريد اتحصّل فيه كام، واللي المدير استلمه فعلًا، والفرق.
 *   3) تنبيهات لخدمة العملاء: طرد متأخر عند المندوب، أو طرد اترفض.
 *   4) المرتجعات اللي المندوب رجّعها بتظهر في كارت المرتجعات في المخزن.
 *
 * ملاحظة: شيت المناديب ساعات بيكتب "تم التوريد" على طرد رجع. عشان كده المرتجع بيتعرف من
 * عمود "تم استلام المرتجع" و"تاريخ تسليم المرتجع"، والمبلغ اللي اتحصّل بيفرّق بين رفض كامل واستلام جزء.
 *
 * التشغيل: من قائمة 📦 Bosta ← 🛵 تشغيل مزامنة المناديب (مرة واحدة).
 */

const CUR_SHEET_DEFAULT = '1pfcPJo-tCChnoq2BUrAs36Ctcmq1yzdZGn0fe5lEXLo';
const CUR_TAB = 'شيت الطرود';
const CUR_REVIEW_TAB = 'مراجعة المناديب';
const CUR_REVIEW_HEAD = ['كود الطرد', 'العميل', 'الموبايل', 'تاريخ القبول', 'المندوب', 'الحالة عندهم', 'ليه محتاج مراجعة', 'آخر تحديث'];
const CUR_RCV_TAB = 'توريدات المناديب';
const CUR_RCV_HEAD = ['تاريخ التوريد', 'اللي استلمته فعلًا', 'ملاحظة', 'بواسطة', 'الوقت'];
const CUR_COLS = ['المندوب', 'حالة المندوب'];   // عمودين بيضافوا في آخر تاب Orders
const CUR_DONE = ['تم التوصيل', 'تم التسليم', 'تم التوريد'];
const CUR_OPEN = ['جاري التسليم', 'مع المندوب', ''];
const CUR_SHIP_MAX = 200;
// لو الخانة فيها كلمة من دول يبقى نفس المعنى، فمش بنغيّرها (عشان مانبوظش كتابة التيم أو القائمة)
const CUR_SAME = {};
CUR_SAME[L.delivered] = ['تم الاستلام', 'تم التسليم'];
CUR_SAME[L.refused] = ['رفض'];
CUR_SAME[L.withCourier] = ['مع المندوب'];
CUR_SAME[L.retOnWay] = ['ف الطريق', 'في الطريق', 'راجع للمخزن', 'خلال يومين'];
CUR_SAME[L.retDone] = ['تم الاسترجاع', 'وصل المخزن'];   // أي مبلغ اتحصّل لحد كده مع مرتجع = العميل دفع الشحن بس (رفض كامل)

function curSheetId_() { return String(getSetting_('COURIER_SHEET_ID') || CUR_SHEET_DEFAULT).trim(); }
function curLateDays_() { return Number(getSetting_('COURIER_LATE_DAYS')) || 2; }
function curFee_() { const v = getSetting_('COURIER_FEE'); return v === '' || v === null || v === undefined ? null : num_(v); }
function curR2_(n) { return Math.round(n * 100) / 100; }

// التاريخ في شيت المناديب: 2026-10-6 أو 08-10-2026 أو Date
function curD_(v) {
  if (v instanceof Date && !isNaN(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate(), 12);
  const s = String(v || '').trim();
  let m = /^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/.exec(s);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], 12);
  m = /^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/.exec(s);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], 12);
  return null;
}
function curYMD_(v) { const d = curD_(v); return d ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : ''; }

// تاريخ الأوردر في تاب Orders: "December 4, 2026" أو Date أو 12/4/2026
function curOD_(v) {
  if (v instanceof Date && !isNaN(v)) return [v];
  const s = String(v || '').trim();
  if (!s) return [];
  if (/[A-Za-z]/.test(s)) { const d = new Date(s); return isNaN(d) ? [] : [d]; }
  return dates_(s);
}

// ---------- قراءة شيت المناديب ----------
function curRead_() {
  const ss = SpreadsheetApp.openById(curSheetId_());
  const sh = ss.getSheetByName(CUR_TAB) || ss.getSheets()[0];
  const v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  const head = v[0].map(norm_);
  const col = (name, def) => { const i = head.findIndex(h => h.indexOf(norm_(name)) !== -1); return i === -1 ? def : i; };
  const C = {
    code: col('الكود', 0), acc: col('تاريخ القبول', 1), dlv: col('تاريخ التسليم', 2), name: col('المستلم', 4), phone: col('رقم المستلم', 5),
    gov: col('المحافظة', 6), area: col('المنطقة', 7), cod: col('مبلغ التحصيل', 9), retFee: col('مبلغ المرتجع', 10), st: col('الحالة', 11),
    cur: col('المندوب', 12), exec: col('تاريخ التنفيذ', 13), sup: col('تاريخ التوريد', 14), retAt: col('تاريخ تسليم المرتجع', 15),
    retGot: col('تم استلام المرتجع', 16), note: col('ملاحظات', 17), actual: col('المبلغ الفعلي', 18)
  };
  // "رقم المستلم" فيه كلمة "المستلم" برضه، فاسم العميل لازم يبقى العمود اللي اسمه "المستلم" بالظبط
  const exact = head.findIndex(h => h === norm_('المستلم'));
  if (exact !== -1) C.name = exact;
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i], g = k => r[C[k]];
    const code = String(g('code') == null ? '' : g('code')).trim();
    if (!code && !g('phone')) continue;
    const rec = {
      row: i + 1, code: code, acc: curYMD_(g('acc')), dlv: curYMD_(g('dlv')), name: String(g('name') || '').trim(), phone: phone_(g('phone')),
      gov: String(g('gov') || '').trim(), area: String(g('area') || '').trim(), cod: num_(g('cod')), retFee: num_(g('retFee')),
      st: String(g('st') || '').trim(), cur: String(g('cur') || '').trim(), exec: curYMD_(g('exec')), sup: curYMD_(g('sup')),
      retAt: curYMD_(g('retAt')), retGot: norm_(g('retGot')).indexOf('نعم') !== -1, note: String(g('note') || '').trim(), actual: num_(g('actual'))
    };
    curKind_(rec);
    out.push(rec);
  }
  return out;
}

// نوع الطرد من حالته عندهم + المرتجع + المبلغ
function curKind_(x) {
  const st = x.st, exch = /استبدال|تبديل/.test(x.note);
  const got = x.retGot || !!x.retAt || st === 'مرتجع مع الراسل';
  const isRet = st.indexOf('مرتجع') === 0 || got;
  const done = CUR_DONE.indexOf(st) !== -1;
  x.got = got; x.isRet = isRet;
  x.label = ''; x.retLabel = ''; x.reason = ''; x.why = '';
  const retL = got ? L.retDone : L.retOnWay;
  if (exch && (done || isRet)) { x.kind = 'exchange'; x.label = L.delivered; x.reason = 'استبدال'; x.retLabel = isRet ? retL : ''; return x; }
  if (exch) { x.kind = 'open'; x.label = L.withCourier; return x; }
  if (isRet) {
    if (x.cod <= CUR_SHIP_MAX) { x.kind = 'refused'; x.label = L.refused; x.retLabel = retL; x.reason = curReason_(x.note) || 'العميل رفض الاستلام'; return x; }
    if (st === 'مرتجع مدفوع' || (x.actual && x.cod < x.actual - 1)) { x.kind = 'partial'; x.label = L.delivered; x.retLabel = retL; x.reason = 'استلم جزء ورجّع جزء'; return x; }
    x.kind = 'review'; x.why = 'فيه مرتجع بس المبلغ اتحصّل كامل'; return x;
  }
  if (done) {
    if (x.actual && x.cod < x.actual - 1) { x.kind = 'review'; x.why = 'اتحصّل ' + x.cod + ' بس الأوردر ' + x.actual + ' ومفيش مرتجع'; return x; }
    x.kind = 'delivered'; x.label = L.delivered; return x;
  }
  if (CUR_OPEN.indexOf(st) !== -1) { x.kind = 'open'; x.label = L.withCourier; return x; }
  x.kind = 'review'; x.why = 'حالة جديدة عندهم: ' + st; return x;
}

// سبب الرفض من ملاحظاتهم من غير "كان المبلغ الفعلي ..."
function curReason_(note) {
  return String(note || '').split(/\s+-\s+|\n/).map(s => s.trim())
    .filter(s => s && !/المبل?غ\s*الفعل|^[\d\s,.]+$/.test(s)).join(' - ').slice(0, 120);
}

// ---------- الربط بتاب Orders ----------
function curLinkCol_(o) {
  const head = o.sh.getRange(1, 1, 1, o.sh.getLastColumn()).getValues()[0];
  const i = head.findIndex(h => norm_(h) === 'link');
  return i === -1 ? 0 : i + 1;
}

// المنتجات من عمود LINK (رابط شوبيفاي + اسم المنتج + SKU) بنفس شكل وصف البوليصة: "... 2# SKU 0228# + ..."
function curDesc_(text) {
  const flat = String(text || '').replace(/https?:\/\/\S+/g, ' ').replace(/[\r\n\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim();
  const items = [], re = /(.*?)SKU\s*:?\s*([A-Za-z0-9][A-Za-z0-9#\-]*)/gi;
  let m;
  while ((m = re.exec(flat))) { const t = (m[1].replace(/^[\s+،,]+/, '') + ' SKU ' + m[2]).replace(/\s{2,}/g, ' ').trim(); if (t) items.push(t); }
  return items.join(' + ');
}

function curMatch_(files, recs) {
  const cut = monthStart_(-1).getTime() - 5 * DAY;
  const idx = {};
  files.forEach(o => {
    const c = o.cols;
    o.data.forEach((row, r) => {
      // نفس الرقم في الموبايل والموبايل التاني: الصف يتحسب مرة واحدة بس (كان بيبان كأنه أوردرين)
      [...new Set([phone_(row[c.phone - 1]), c.phone2 ? phone_(row[c.phone2 - 1]) : ''].filter(Boolean))].forEach(p => { (idx[p] = idx[p] || []).push({ o: o, r: r }); });
    });
  });
  const used = new Set(), review = [];
  recs.forEach(x => {
    x.hit = null;
    const acc = curD_(x.acc);
    if (!acc || acc.getTime() < cut) return;            // قديم: برّه شيتات الشهر ده واللي قبله
    const rv = x.kind !== 'review';   // طرد محتاج مراجعة أصلًا: سببه بيتكتب مرة واحدة بس
    if (!x.phone) { if (rv) review.push([x, 'مفيش رقم موبايل']); return; }
    const cands = [];
    (idx[x.phone] || []).forEach(h => {
      const key = h.o.name + ':' + h.r;
      if (used.has(key)) return;
      const c = h.o.cols, row = h.o.data[h.r];
      let best = null;
      const ods = curOD_(row[c.date - 1]);
      ods.forEach(od => { const g = (acc.getTime() - od.getTime()) / DAY; if (g >= -1.5 && g <= 15 && (best === null || Math.abs(g) < Math.abs(best))) best = g; });
      // تاريخ الأوردر فاضي في الشيت: بيتربط بالموبايل لو الطرد اتقبل في نفس شهر الشيت، بس بأولوية أقل من أي أوردر بتاريخ
      if (best === null && !ods.length) {
        const m = String(h.o.name || '').split('-');
        if (m.length === 3) {
          const ms = new Date(+m[2], +m[1] - 1, 1).getTime(), me = new Date(+m[2], +m[1], 1).getTime();
          if (acc.getTime() >= ms - 5 * DAY && acc.getTime() < me + 5 * DAY) best = 4;
        }
      }
      if (best === null) return;
      const office = isOffice_(h.o, row) ? 0 : 1.5;
      const total = c.total ? num_(row[c.total - 1]) : 0;
      const money = !x.actual || !total ? 1 : Math.abs(total - x.actual) <= 1 ? 0 : 3;
      cands.push({ h: h, key: key, score: Math.max(0, best) + office + money });
    });
    cands.sort((a, b) => a.score - b.score);
    if (!cands.length) { if (rv && !x.sup) review.push([x, 'مش لاقي الأوردر في تاب Orders بنفس الموبايل']); return; }
    if (cands.length > 1 && Math.abs(cands[1].score - cands[0].score) < 0.5) { if (rv) review.push([x, 'فيه أكتر من أوردر بنفس الموبايل في نفس الأيام']); return; }
    used.add(cands[0].key);
    x.hit = cands[0].h;
  });
  return review;
}

// ---------- المزامنة ----------
// بيشتغل كل ١٠ دقايق: لو شيت المناديب ماتغيرش بيخلص في ثانية، ولو تحديث بوسطة وقع بسبب الزحمة بيجيبه على طول
const CUR_EVERY_MIN = 10;      // كل كام دقيقة نشيك على شيت المناديب
const CUR_FULL_MIN = 30;       // حتى لو شيت المناديب ماتغيرش: نراجع كله كل نص ساعة (عشان الأوردرات اللي اتضافت بعد الطرد)
function curSyncRun() {
  try { curEnsureTrigger_(); } catch (e) { log_('couriers', '', 'Trigger: ' + (e.message || e)); }
  try { curCatchBosta_(); } catch (e) { log_('sync', '', 'Catch-up: ' + (e.message || e)); }
  try { curSync_(false); } catch (e) { log_('couriers', '', String(e.message || e)); }
  try { if (typeof relinkRun_ === 'function') relinkRun_(); } catch (e) { log_('relink', '', String(e.message || e)); }   // Relink.gs
}

// أول مرة بعد التحديث: يغيّر ميعاد المزامنة من كل ٣٠ دقيقة لكل ١٠ لوحده (من غير ما حد يشغّل حاجة)
function curEnsureTrigger_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('CUR_EVERY') === String(CUR_EVERY_MIN)) return;
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'curSyncRun').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('curSyncRun').timeBased().everyMinutes(CUR_EVERY_MIN).create();
  props.setProperty('CUR_EVERY', String(CUR_EVERY_MIN));
  log_('couriers', '', 'المزامنة بقت كل ' + CUR_EVERY_MIN + ' دقايق');
}

// لو رسالة من بوسطة وقعت (السيستم كان مشغول: Lock timeout) نجيب التحديثات من بوسطة على طول بدل ما نستنى نص ساعة
function curCatchBosta_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CTRL_LOG);
  if (!sh || sh.getLastRow() < 2) return;
  const props = PropertiesService.getScriptProperties();
  const last = Number(props.getProperty('BOSTA_CATCH_AT')) || 0;
  const n = Math.min(80, sh.getLastRow() - 1);
  const rows = sh.getRange(sh.getLastRow() - n + 1, 1, n, 4).getValues();
  const missed = rows.some(r => r[0] instanceof Date && r[0].getTime() > last && String(r[1]) === 'webhook' && /Lock timeout/i.test(String(r[3])));
  if (!missed) return;
  props.setProperty('BOSTA_CATCH_AT', String(Date.now()));
  log_('sync', '', 'فيه تحديث من بوسطة وقع، بنجيبه دلوقتي');
  syncRecent();
}

function curSync_(force) {
  const props = PropertiesService.getScriptProperties();
  const recs = curRead_();
  // بصمة شيت المناديب: لو زي آخر مرة ومعداش نص ساعة على آخر مراجعة كاملة، مفيش حاجة نعملها
  const sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(recs), Utilities.Charset.UTF_8));
  const fullAt = Number(props.getProperty('CUR_SYNC_AT')) || 0;
  if (force !== false) force = true;
  if (!force && sig === props.getProperty('CUR_SIG') && Date.now() - fullAt < CUR_FULL_MIN * 60 * 1000) return { same: true };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { busy: true };
  try {
    const files = monthFiles_().map(f => loadOrders_(SpreadsheetApp.openById(f.getId()))).filter(Boolean);
    const review = curMatch_(files, recs);
    recs.forEach(x => { if (x.kind === 'review' && !x.sup && curD_(x.acc) && curD_(x.acc).getTime() >= monthStart_(-1).getTime() - 5 * DAY) review.push([x, x.why]); });
    let wrote = 0;
    files.forEach(o => {
      const c = o.cols, extra = curExtraCols_(o), link = curLinkCol_(o);
      const n = o.data.length;
      const ex = n ? o.sh.getRange(2, extra[0], n, 2).getValues() : [];
      const exOrig = JSON.stringify(ex);
      const links = link && n ? o.sh.getRange(2, link, n, 1).getValues() : [];
      recs.forEach(x => {
        if (!x.hit || x.hit.o !== o) return;
        const r = x.hit.r, row = o.data[r];
        x.desc = links[r] ? curDesc_(links[r][0]) : '';
        x.order = o.name + ' صف ' + (r + 2);
        ex[r][0] = x.cur; ex[r][1] = x.st || 'لسه';
        if (x.kind === 'review') return;
        // رجع من المندوب واتشحن تاني ببوسطة: بوسطة هي اللي بتحدد حالة التسليم من هنا ورايح
        if (x.isRet && c.tn && c.bstate && String(row[c.tn - 1] || '').trim() && (typeof bostaActive_ !== 'function' || bostaActive_(row[c.bstate - 1]))) return;
        const set = (col, label) => {
          if (!col || !label) return;
          const cur = row[col - 1], nc = norm_(cur);
          if (nc && (CUR_SAME[label] || [label]).some(w => nc.indexOf(norm_(w)) !== -1)) return;   // نفس المعنى (زي "مع المندوب *مكتب*")
          const v = variant_(o, col, label);
          if (v === null || norm_(v) === norm_(cur)) return;
          row[col - 1] = v; o.changed.add(r); wrote++;
        };
        set(c.deliv, x.label);
        if (x.retLabel) set(c.ret, x.retLabel);
        if (x.reason && c.reason && isEmpty_(row[c.reason - 1])) { row[c.reason - 1] = x.reason; o.changed.add(r); }
      });
      if (n && JSON.stringify(ex) !== exOrig) o.sh.getRange(2, extra[0], n, 2).setValues(ex);
    });
    flushCtx_({ files: files });
    curWriteReview_(review);
    const st = curState_(recs, review);
    curStatePut_(st);
    props.setProperty('CUR_SYNC_AT', String(Date.now()));
    props.setProperty('CUR_SIG', sig);
    try { markDashDirty_(); } catch (e) {}
    return { recs: recs.length, matched: recs.filter(x => x.hit).length, wrote: wrote, review: review.length };
  } finally { lock.releaseLock(); }
}

// عمودين "المندوب" و"حالة المندوب" في آخر تاب Orders (لو مش موجودين بيتعملوا)
function curExtraCols_(o) {
  const sh = o.sh, last = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, last).getValues()[0].map(norm_);
  const out = [];
  let next = last + 1;
  CUR_COLS.forEach(name => {
    let i = head.indexOf(norm_(name));
    if (i === -1) {
      if (next > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), 1);
      sh.getRange(1, next).setValue(name).setFontWeight('bold').setBackground('#c7d2fe');
      i = next - 1; next++;
    }
    out.push(i + 1);
  });
  if (out[1] !== out[0] + 1) throw new Error('عمودين المندوب وحالة المندوب لازم يبقوا جنب بعض في ' + o.name);
  return out;
}

function curWriteReview_(review) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CUR_REVIEW_TAB);
  if (!sh) {
    sh = ss.insertSheet(CUR_REVIEW_TAB);
    sh.setFrozenRows(1); sh.setRightToLeft(true);
    try { protectOwnerOnly_(sh, CUR_REVIEW_TAB + ': بيتملى من السكربت'); } catch (e) {}
  }
  sh.clearContents();
  sh.getRange(1, 1, 1, CUR_REVIEW_HEAD.length).setValues([CUR_REVIEW_HEAD]).setFontWeight('bold').setBackground('#111827').setFontColor('#fff');
  if (!review.length) return;
  const now = new Date();
  const rows = review.map(([x, why]) => [x.code, x.name, x.phone ? '0' + x.phone : '', x.acc, x.cur, x.st, why, now]);
  sh.getRange(2, 1, rows.length, 3).setNumberFormat('@');
  sh.getRange(2, 1, rows.length, CUR_REVIEW_HEAD.length).setValues(rows);
}

// ---------- الحالة المتخزنة (للتطبيق والتنبيهات والمرتجعات) ----------
function curState_(recs, review) {
  const today = Date.now(), late = curLateDays_();
  const lite = x => ({ code: x.code, name: x.name, phone: x.phone ? '0' + x.phone : '', gov: x.gov, area: x.area, cur: x.cur, st: x.st || 'لسه', kind: x.kind,
    acc: x.acc, exec: x.exec, sup: x.sup, cod: x.cod, actual: x.actual, note: x.note.slice(0, 120), reason: x.reason, got: x.got, retAt: x.retAt, desc: x.desc || '' });
  const st = { at: new Date().toISOString(), late: [], refused: [], rets: [], review: review.slice(0, 60).map(([x, why]) => Object.assign(lite(x), { why: why })) };
  recs.forEach(x => {
    const acc = curD_(x.acc);
    if (x.kind === 'open' && acc && today - acc.getTime() >= late * DAY) st.late.push(Object.assign(lite(x), { age: Math.floor((today - acc.getTime()) / DAY) }));
    const ex = curD_(x.exec || x.dlv || x.acc);
    if ((x.kind === 'refused' || x.kind === 'partial') && ex && today - ex.getTime() <= 3 * DAY) st.refused.push(lite(x));
    // المرتجعات: اللي لسه مع المندوب، واللي المناديب قالوا سلّموها آخر ٣٠ يوم (المخزن بيدوّر عليها بالاسم أو الموبايل)
    const rd = curD_(x.retAt || x.exec || x.acc);
    if ((x.kind === 'refused' || x.kind === 'partial' || x.kind === 'exchange') && x.isRet && acc && today - acc.getTime() <= 60 * DAY && (!x.got || (rd && today - rd.getTime() <= 30 * DAY))) st.rets.push(lite(x));
  });
  st.late.sort((a, b) => b.age - a.age);
  st.money = curMoney_(recs);
  return st;
}

function curStatePut_(st) {
  const s = JSON.stringify(st);
  try { CacheService.getScriptCache().put('CUR_STATE', s, 21600); } catch (e) {}
  // نسخة احتياطية في Drive-free مكان: خصائص السكربت مقسومة
  const p = PropertiesService.getScriptProperties(), parts = [];
  for (let i = 0; i < s.length; i += 8000) parts.push(s.slice(i, i + 8000));
  const old = Number(p.getProperty('CUR_STATE_N')) || 0;
  const obj = { CUR_STATE_N: String(parts.length) };
  parts.forEach((x, i) => { obj['CUR_STATE_' + i] = x; });
  p.setProperties(obj);
  for (let i = parts.length; i < old; i++) p.deleteProperty('CUR_STATE_' + i);
}

function curStateGet_() {
  try { const s = CacheService.getScriptCache().get('CUR_STATE'); if (s) return JSON.parse(s); } catch (e) {}
  const p = PropertiesService.getScriptProperties(), n = Number(p.getProperty('CUR_STATE_N')) || 0;
  if (!n) return null;
  let s = '';
  for (let i = 0; i < n; i++) s += p.getProperty('CUR_STATE_' + i) || '';
  try { return JSON.parse(s); } catch (e) { return null; }
}

// ---------- الفلوس ----------
function curReceived_() {
  const sh = cashSheet_(CUR_RCV_TAB, CUR_RCV_HEAD), out = {};
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, CUR_RCV_HEAD.length).getValues().forEach(r => {
    const id = r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0]).trim(); if (!id) return;
    out[id] = { amount: r[1] === '' ? null : num_(r[1]), note: String(r[2] || ''), by: String(r[3] || ''), at: r[4] instanceof Date ? r[4].toISOString() : '' };
  });
  return out;
}

function curMoney_(recs) {
  const fee = curFee_(), rcv = curReceived_();
  const g = {}, holding = {}, out = { n: 0, value: 0 };
  recs.forEach(x => {
    if (x.sup) {
      const o = g[x.sup] = g[x.sup] || { date: x.sup, n: 0, del: 0, ret: 0, part: 0, cod: 0 };
      o.n++; o.cod += x.cod;
      if (x.kind === 'refused') o.ret++; else if (x.kind === 'partial') { o.part++; o.del++; } else o.del++;
      return;
    }
    if (x.kind === 'open') { out.n++; out.value += x.actual || x.cod; return; }
    // اتسلم للعميل (أو رجع والعميل دفع الشحن) ولسه ما اتوردش
    if (x.cod > 0 && x.kind !== 'review') {
      const k = x.cur || 'مش معروف';
      const h = holding[k] = holding[k] || { cur: k, n: 0, cod: 0, oldest: x.exec || x.acc };
      h.n++; h.cod += x.cod; if ((x.exec || x.acc) < h.oldest) h.oldest = x.exec || x.acc;
    }
  });
  const batches = Object.keys(g).map(k => {
    const o = g[k];
    o.cod = curR2_(o.cod);
    o.fees = fee === null ? null : curR2_(o.n * fee);
    o.net = fee === null ? o.cod : curR2_(o.cod - o.fees);
    const rc = rcv[k];
    o.received = rc && rc.amount !== null ? rc.amount : null;
    o.diff = o.received === null ? null : curR2_(o.received - o.net);
    o.note = rc ? rc.note : ''; o.by = rc ? rc.by : '';
    return o;
  }).sort((a, b) => b.date.localeCompare(a.date));
  const hold = Object.keys(holding).map(k => { holding[k].cod = curR2_(holding[k].cod); return holding[k]; }).sort((a, b) => b.cod - a.cod);
  return {
    fee: fee, batches: batches, holding: hold, holdTotal: curR2_(hold.reduce((s, h) => s + h.cod, 0)), holdN: hold.reduce((s, h) => s + h.n, 0),
    out: { n: out.n, value: curR2_(out.value) },
    missing: fee === null ? 0 : curR2_(batches.filter(b => b.diff !== null && b.diff < -1).reduce((s, b) => s + b.diff, 0))
  };
}

// ---------- الراوتات ----------
// GET ?api=couriers              → الملخص (للمدير)
// GET ?api=couriers&date=2026-12-07 → طرود توريد واحد (أو &date=hold و&date=out و&date=review)
// GET ?api=couriers&sync=1       → يقرا شيت المناديب دلوقتي
function curGet_(e, key) {
  const u = userOf_(key);
  if (!u || u.role !== 'admin') throw new Error('unauthorized');
  const p = e.parameter || {};
  if (p.sync) { const s = curSync_(); auditOnce_(u, 'تحديث المناديب', '', 5); const st = curStateGet_() || {}; return Object.assign({ sync: s }, curPublic_(st)); }
  if (p.date) {
    const d = String(p.date), recs = curRead_();
    let list;
    if (d === 'hold') list = recs.filter(x => !x.sup && x.kind !== 'open' && x.kind !== 'review' && x.cod > 0);
    else if (d === 'out') list = recs.filter(x => !x.sup && x.kind === 'open');
    else if (d === 'review') { const st = curStateGet_() || {}; return { date: d, list: st.review || [] }; }
    else list = recs.filter(x => x.sup === d);
    auditOnce_(u, 'فتح توريد مناديب', d, 5);
    return { date: d, list: list.map(x => ({ code: x.code, name: x.name, gov: x.gov, area: x.area, cur: x.cur, st: x.st || 'لسه', kind: x.kind, acc: x.acc, exec: x.exec, cod: x.cod, actual: x.actual, note: x.note.slice(0, 120) })) };
  }
  auditOnce_(u, 'فتح فلوس المناديب', '', 30);
  let st = curStateGet_();
  if (!st) { curSync_(); st = curStateGet_() || {}; }
  return curPublic_(st);
}

function curPublic_(st) {
  const at = Number(PropertiesService.getScriptProperties().getProperty('CUR_SYNC_AT')) || 0;
  return Object.assign({ at: at ? new Date(at).toISOString() : '', reviewN: (st.review || []).length }, st.money || { batches: [], holding: [] });
}

// POST ?api=couriers  { key, op:'received', date, amount, note }
function curPost_(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) { return { error: 'bad request' }; }
  setReq_(e, body);
  const u = userOf_(body.key);
  if (!u || u.role !== 'admin') return { error: 'unauthorized' };
  if (body.op !== 'received') return { error: 'bad op' };
  const id = String(body.date || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(id)) return { error: 'تاريخ التوريد مش مظبوط' };
  const amt = body.amount === '' || body.amount === null || body.amount === undefined ? '' : Number(body.amount);
  if (amt !== '' && !isFinite(amt)) return { error: 'المبلغ لازم يبقى رقم' };
  const sh = cashSheet_(CUR_RCV_TAB, CUR_RCV_HEAD);
  const n = Math.max(sh.getLastRow() - 1, 0);
  const ids = n ? sh.getRange(2, 1, n, 1).getValues().map(r => r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0]).trim()) : [];
  const row = [id, amt, String(body.note || '').slice(0, 300), u.name, new Date()];
  const i = ids.indexOf(id), at = i === -1 ? sh.getLastRow() + 1 : i + 2;
  sh.getRange(at, 1).setNumberFormat('@');
  sh.getRange(at, 1, 1, row.length).setValues([row]);
  // نحدّث الفلوس في الحالة المتخزنة من غير ما نقرا شيت المناديب تاني
  const st = curStateGet_();
  let b = null;
  if (st && st.money) {
    b = st.money.batches.find(x => x.date === id);
    if (b) {
      b.received = amt === '' ? null : amt; b.diff = b.received === null ? null : curR2_(b.received - b.net);
      b.note = row[2]; b.by = u.name;
      st.money.missing = st.money.fee === null ? 0 : curR2_(st.money.batches.filter(x => x.diff !== null && x.diff < -1).reduce((s, x) => s + x.diff, 0));
      curStatePut_(st);
    }
  }
  audit_(u, 'تسجيل توريد مناديب', id + ' · استلمت ' + (amt === '' ? '(اتمسح)' : amt) + (b ? ' · اتحصّل ' + b.cod + (b.diff !== null ? ' · فرق ' + b.diff : '') : ''));
  if (b && b.fees !== null && b.diff !== null && b.diff < -1) {
    try { notifyOwner_('🛵 فرق في توريد المناديب ' + id, 'المفروض توصلك ' + b.net + ' ج (اتحصّل ' + b.cod + ' − مصاريف ' + b.fees + ')، واستلمت ' + amt + ' ج. الفرق ' + b.diff + ' ج.'); } catch (err) {}
  }
  return Object.assign({ ok: true }, curPublic_(st || {}));
}

// ---------- من القائمة ----------
function curSettings_() {
  const st = SpreadsheetApp.getActive().getSheetByName(CTRL_SETTINGS);
  if (!st) return;
  [['COURIER_SHEET_ID', CUR_SHEET_DEFAULT, 'ID شيت المناديب (طرود Vento)'],
   ['COURIER_FEE', '', 'مصاريف المندوب على الطرد الواحد (لو اتكتبت بيحسب المفروض يوصلك كام ويبعت إيميل لو ناقص)'],
   ['COURIER_LATE_DAYS', 2, 'بعد كام يوم الطرد يعتبر متأخر عند المندوب']
  ].forEach(d => { if (getSetting_(d[0]) === null) st.appendRow(d); });
}

function curSetup() {
  curSettings_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'curSyncRun').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('curSyncRun').timeBased().everyMinutes(CUR_EVERY_MIN).create();
  PropertiesService.getScriptProperties().setProperty('CUR_EVERY', String(CUR_EVERY_MIN));
  const r = curSync_();
  try { audit_({ name: 'صاحب الشيت', role: 'admin', uname: '' }, 'تشغيل مزامنة المناديب', 'كل ١٠ دقايق'); } catch (e) {}
  curSyncAlert_(r, '✅ مزامنة المناديب اشتغلت، وهتتحدث كل ١٠ دقايق.');
}

function curSyncNow() { curSyncAlert_(curSync_(), '✅ اتحدّث من شيت المناديب.'); }

function curSyncAlert_(r, title) {
  if (r.busy) { SpreadsheetApp.getUi().alert('فيه تحديث شغال دلوقتي، جرب كمان دقيقة.'); return; }
  const st = curStateGet_() || {}, m = st.money || {};
  SpreadsheetApp.getUi().alert(title + '\n\n' +
    '• طرود في شيت المناديب: ' + r.recs + '\n' +
    '• اتربطوا بأوردرات الشهر ده واللي قبله: ' + r.matched + '\n' +
    '• حالات اتكتبت دلوقتي: ' + r.wrote + '\n' +
    '• محتاجين مراجعة (تاب "' + CUR_REVIEW_TAB + '"): ' + r.review + '\n\n' +
    'فلوس مع المناديب ولسه ما اتوردتش: ' + (m.holdTotal || 0) + ' ج (' + (m.holdN || 0) + ' طرد)\n' +
    'طرود متأخرة عند المندوب: ' + (st.late || []).length);
}

// ---------- للمرتجعات (Returns.gs) ----------
// المرتجع اللي المندوب سلّمه بيظهر في "مرتجعات وصلت" (من أول ما النسخة دي اتشغلت وطالع بس)،
// واللي لسه مع المندوب بيظهر في "جاية في الطريق".
function curReturns_() {
  const st = curStateGet_();
  if (!st || !st.rets) return { arrived: [], coming: [] };
  const p = PropertiesService.getScriptProperties();
  const first = p.getProperty('CUR_RET_SEEN') === null;
  const seen = first ? {} : JSON.parse(p.getProperty('CUR_RET_SEEN') || '{}');
  let dirty = first;
  const from = retFrom_(), now = Date.now(), arrived = [], coming = [];
  const type = x => x.kind === 'partial' ? 'مرتجع جزء · مندوب' : x.kind === 'exchange' ? 'استبدال · مندوب' : 'مرتجع · مندوب';
  st.rets.forEach(x => {
    const tn = 'CUR' + x.code;
    if (x.got && !(tn in seen)) { seen[tn] = first ? 0 : now; dirty = true; }
    // كل مرتجع مندوب مفتوح بيروح للتطبيق: العامل بيدوّر عليه بالاسم أو الموبايل ويستلمه لما يوصل فعلاً
    const r = { tn: tn, type: type(x), customer: x.name, phone: x.phone || '', acc: x.acc || '', cur: x.cur || '',
      state: (x.st || '') + (x.cur ? ' · ' + x.cur : ''), desc: x.desc, count: 0, got: !!x.got,
      gotAt: x.got && seen[tn] ? new Date(seen[tn]).toISOString() : '', retAt: x.retAt || '' };
    (x.got ? arrived : coming).push(r);
  });
  if (dirty) {
    const keep = {}; Object.keys(seen).slice(-400).forEach(k => { keep[k] = seen[k]; });
    p.setProperty('CUR_RET_SEEN', JSON.stringify(keep));
  }
  return { arrived: arrived, coming: coming };
}
