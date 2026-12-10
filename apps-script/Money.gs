/**
 * Vento — تحويلات بوسطة (مراجعة الفلوس)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs و Auth.gs و Security.gs و Returns.gs و Alerts.gs.
 *
 * بوسطة بتحول الفلوس كل أسبوع (تحويل اسمه زي MONCOD07DEC26)، وبتكتب على كل شحنة هي في أنهي تحويل.
 * صافي كل شحنة = اللي اتحصّل + الدفع الأونلاين (Flash) + فليكس من المرفوض + الديبوزت − مصاريف بوسطة
 * (اتراجعت على ٥ كشوفات بوسطة يوم ١٠ ديسمبر: ٢٦٣ شحنة مطابقين لآخر قرش)
 *
 * • تاب "تحويلات بوسطة": شحنة في كل صف (السكربت بيملاه لوحده كل ساعتين، ماتعدلش فيه).
 * • تاب "التحويلات المستلمة": اللي المدير كتب إنه نزله فعلًا في كل تحويل.
 * • التطبيق (للمدير بس): كارت فيه كل تحويل، والمفروض ينزل كام، واللي نزل فعلًا، والفرق.
 */

const CASH_TAB = 'تحويلات بوسطة';
const CASH_HEAD = ['البوليصة', 'التحويل', 'ميعاد التحويل', 'النوع', 'الحالة', 'العميل', 'المحافظة', 'اتقفلت', 'اتحصّل', 'أونلاين', 'فليكس', 'ديبوزت', 'مصاريف بوسطة', 'الصافي', 'آخر تحديث'];
const CASH_RCV_TAB = 'التحويلات المستلمة';
const CASH_RCV_HEAD = ['التحويل', 'اللي نزل فعلًا', 'ملاحظة', 'بواسطة', 'الوقت'];
const CASH_STATES = ['45', '46'];
const CASH_MON = { JAN: 0, FEB: 1, MAR: 2, APR: 3, MAY: 4, JUN: 5, JUL: 6, AUG: 7, SEP: 8, OCT: 9, NOV: 10, DEC: 11 };

function cashSheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#111827').setFontColor('#fff');
  sh.setFrozenRows(1); sh.setRightToLeft(true);
  sh.getRange('A:C').setNumberFormat('@');
  try { protectOwnerOnly_(sh, name + ': بيتملى من السكربت'); } catch (e) {}
  return sh;
}

// MONCOD07DEC26 → 2026-12-07
function cashDate_(id) {
  const m = /^[A-Z]{3}COD(\d{2})([A-Z]{3})(\d{2})$/.exec(String(id || ''));
  if (!m || CASH_MON[m[2]] === undefined) return '';
  return Utilities.formatDate(new Date(2000 + Number(m[3]), CASH_MON[m[2]], Number(m[1]), 12), TZ, 'yyyy-MM-dd');
}

function cashNum_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function cashR2_(n) { return Math.round(n * 100) / 100; }

// صافي شحنة واحدة من تفاصيلها عند بوسطة
function cashOf_(d) {
  const cc = (d && d.wallet && d.wallet.cashCycle) || null;
  if (!cc) return null;
  const pi = d.paymentInfo || {};
  const r = {
    cod: cashNum_(cc.cod),
    online: pi.capturedStatus === 'SUCCEEDED' ? cashNum_(pi.amount) : 0,
    flex: cashNum_(cc.flex_ship_amount),
    dep: cashNum_(cc.deposit_amount),
    fees: cashNum_(cc.bosta_fees)
  };
  r.net = cashR2_(r.cod + r.online + r.flex + r.dep - r.fees);
  return r;
}

// بيجيب تفاصيل كذا شحنة مع بعض (أسرع بكتير من واحدة واحدة)
function cashFetchAll_(tns) {
  const key = String(getSetting_('BOSTA_API_KEY') || '').trim();
  const out = {};
  for (let i = 0; i < tns.length; i += 20) {
    const part = tns.slice(i, i + 20);
    const res = UrlFetchApp.fetchAll(part.map(tn => ({ url: API + '/deliveries/business/' + tn, headers: { Authorization: key }, muteHttpExceptions: true })));
    res.forEach((r, j) => {
      if (r.getResponseCode() !== 200) return;
      try { const j2 = JSON.parse(r.getContentText()); out[part[j]] = j2.data || j2; } catch (e) {}
    });
    Utilities.sleep(300);
  }
  return out;
}

// بيحدّث تاب "تحويلات بوسطة": الشحنات اللي اتحولت بتتجاب مرة واحدة، واللي لسه مستنية بتتحدث كل مرة
function cashSync_(budgetMs) {
  const t0 = Date.now(), budget = budgetMs || 240000;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { busy: true };
  try {
    const sh = cashSheet_(CASH_TAB, CASH_HEAD);
    const n = Math.max(sh.getLastRow() - 1, 0);
    const rows = n ? sh.getRange(2, 1, n, CASH_HEAD.length).getValues() : [];
    const idx = {};
    rows.forEach((r, i) => { idx[String(r[0])] = i; });

    const list = bostaSearch_(CASH_STATES, 60);
    const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    const need = [], meta = {};
    list.forEach(x => {
      const tn = String(x.trackingNumber || ''); if (!tn) return;
      const ci = x.cashoutInfo || {};
      const batch = ci.oracleTransactionId || '';
      const exp = ci.expectedCashoutDate ? Utilities.formatDate(new Date(ci.expectedCashoutDate), TZ, 'yyyy-MM-dd') : '';
      if (!batch && !exp) return;   // مرتجعات قديمة من غير تحويل
      meta[tn] = { x: x, batch: batch, exp: batch ? (cashDate_(batch) || exp) : exp };
      const i = idx[tn];
      if (i === undefined) need.push(tn);
      else if (!rows[i][1] || String(rows[i][1]) !== batch) need.push(tn);   // لسه مستنية أو اتحولت دلوقتي
    });

    let done = 0;
    const day = v => v ? Utilities.formatDate(new Date(v), TZ, 'yyyy-MM-dd') : '';
    for (let i = 0; i < need.length && Date.now() - t0 < budget; i += 60) {
      const part = need.slice(i, i + 60), det = cashFetchAll_(part);
      part.forEach(tn => {
        const d = det[tn]; if (!d) return;
        const c = cashOf_(d); if (!c) return;
        const m = meta[tn], x = m.x, st = x.state || {};
        const row = [tn, m.batch, m.exp, BOSTA_TYPE_AR[x.type && x.type.value] || '', BOSTA_STATE_AR[st.code] || st.value || '',
          ((x.receiver && (x.receiver.fullName || x.receiver.firstName)) || '').replace(/["\s]+/g, ' ').trim(),
          (x.dropOffAddress && x.dropOffAddress.city && x.dropOffAddress.city.nameAr) || '',
          day(st.deliveryTime || st.returnedToBusiness || x.updatedAt),
          c.cod, c.online, c.flex, c.dep, c.fees, c.net, new Date()];
        if (idx[tn] === undefined) { idx[tn] = rows.length; rows.push(row); } else rows[idx[tn]] = row;
        done++;
      });
    }
    if (rows.length) {
      rows.sort((a, b) => String(b[2]).localeCompare(String(a[2])) || String(a[0]).localeCompare(String(b[0])));
      sh.getRange(2, 1, rows.length, 3).setNumberFormat('@');   // قبل الكتابة عشان التاريخ والأرقام يفضلوا نص
      sh.getRange(2, 1, rows.length, 3).setValues(rows.map(r => [String(r[0]), String(r[1]), r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'yyyy-MM-dd') : String(r[2])]));
      sh.getRange(2, 4, rows.length, CASH_HEAD.length - 3).setValues(rows.map(r => r.slice(3)));
    }
    PropertiesService.getScriptProperties().setProperty('CASH_SYNC_AT', String(Date.now()));
    try { CacheService.getScriptCache().remove('CASH_SUM'); } catch (e) {}
    return { updated: done, left: Math.max(0, need.length - done), total: rows.length, today: today };
  } finally { lock.releaseLock(); }
}

function cashReceived_() {
  const sh = cashSheet_(CASH_RCV_TAB, CASH_RCV_HEAD), out = {};
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, CASH_RCV_HEAD.length).getValues().forEach(r => {
    const id = String(r[0]).trim(); if (!id) return;
    out[id] = { amount: r[1] === '' ? null : cashNum_(r[1]), note: String(r[2] || ''), by: String(r[3] || ''), at: r[4] instanceof Date ? r[4].toISOString() : '' };
  });
  return out;
}

function cashRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CASH_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, CASH_HEAD.length).getValues().map(r => ({
    tn: String(r[0]), batch: String(r[1] || ''), exp: r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'yyyy-MM-dd') : String(r[2] || ''),
    type: String(r[3] || ''), state: String(r[4] || ''), customer: String(r[5] || ''), city: String(r[6] || ''),
    closed: r[7] instanceof Date ? Utilities.formatDate(r[7], TZ, 'yyyy-MM-dd') : String(r[7] || ''),
    cod: cashNum_(r[8]), online: cashNum_(r[9]), flex: cashNum_(r[10]), dep: cashNum_(r[11]), fees: cashNum_(r[12]), net: cashNum_(r[13])
  }));
}

// ملخص كل التحويلات للتطبيق
function cashSummary_() {
  const rows = cashRows_(), rcv = cashReceived_();
  const g = {}, pend = {};
  const add = (o, r) => {
    o.n++; o.cod += r.cod; o.online += r.online; o.flex += r.flex; o.dep += r.dep; o.fees += r.fees; o.net += r.net;
    if (r.state === 'اتسلمت') o.del++; else o.ret++;
  };
  const blank = () => ({ n: 0, del: 0, ret: 0, cod: 0, online: 0, flex: 0, dep: 0, fees: 0, net: 0 });
  rows.forEach(r => {
    if (r.batch) { const o = g[r.batch] = g[r.batch] || Object.assign(blank(), { id: r.batch, date: cashDate_(r.batch) || r.exp }); add(o, r); }
    else { const k = r.exp || ''; const o = pend[k] = pend[k] || Object.assign(blank(), { date: k }); add(o, r); }
  });
  const fix = o => { ['cod', 'online', 'flex', 'dep', 'fees', 'net'].forEach(k => { o[k] = cashR2_(o[k]); }); return o; };
  const batches = Object.keys(g).map(k => {
    const o = fix(g[k]), rc = rcv[k];
    o.received = rc && rc.amount !== null ? rc.amount : null;
    o.diff = o.received === null ? null : cashR2_(o.received - o.net);
    o.note = rc ? rc.note : ''; o.by = rc ? rc.by : '';
    return o;
  }).sort((a, b) => String(b.date).localeCompare(String(a.date)));
  const pending = Object.keys(pend).map(k => fix(pend[k])).sort((a, b) => String(a.date).localeCompare(String(b.date)));
  const at = Number(PropertiesService.getScriptProperties().getProperty('CASH_SYNC_AT')) || 0;
  return {
    at: at ? new Date(at).toISOString() : '',
    pending: pending, pendingTotal: cashR2_(pending.reduce((s, o) => s + o.net, 0)),
    batches: batches,
    missing: batches.filter(b => b.diff !== null && b.diff < -1).reduce((s, b) => s + b.diff, 0)
  };
}

// ---------- الراوتات ----------
// GET ?api=cash            → الملخص
// GET ?api=cash&id=MONCOD… → شحنات تحويل واحد (أو &id=pending:2026-12-14)
// GET ?api=cash&sync=1     → يحدّث من بوسطة الأول (دقيقة بالكتير)
function cashGet_(e, key) {
  const u = userOf_(key);
  if (!u || u.role !== 'admin') throw new Error('unauthorized');
  const p = e.parameter || {};
  if (p.sync) { const s = cashSync_(60000); auditOnce_(u, 'تحديث تحويلات بوسطة', '', 5); const out = cashSummary_(); out.sync = s; return out; }
  if (p.id) {
    const id = String(p.id);
    const pend = /^pending:/.test(id) ? id.slice(8) : null;
    const list = cashRows_().filter(r => pend !== null ? (!r.batch && r.exp === pend) : r.batch === id);
    auditOnce_(u, 'فتح تحويل بوسطة', id, 5);
    return { id: id, list: list };
  }
  auditOnce_(u, 'فتح تحويلات بوسطة', '', 30);
  return cashSummary_();
}

// POST ?api=cash  { key, op:'received', id, amount, note }
function cashPost_(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) { return { error: 'bad request' }; }
  setReq_(e, body);
  const u = userOf_(body.key);
  if (!u || u.role !== 'admin') return { error: 'unauthorized' };
  if (body.op !== 'received') return { error: 'bad op' };
  const id = String(body.id || '').trim();
  if (!/^[A-Z]{3}COD\d{2}[A-Z]{3}\d{2}$/.test(id)) return { error: 'رقم التحويل مش مظبوط' };
  const amt = body.amount === '' || body.amount === null || body.amount === undefined ? '' : Number(body.amount);
  if (amt !== '' && !isFinite(amt)) return { error: 'المبلغ لازم يبقى رقم' };
  const sh = cashSheet_(CASH_RCV_TAB, CASH_RCV_HEAD);
  const n = Math.max(sh.getLastRow() - 1, 0);
  const ids = n ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
  const row = [id, amt, String(body.note || '').slice(0, 300), u.name, new Date()];
  const i = ids.indexOf(id);
  const at = i === -1 ? sh.getLastRow() + 1 : i + 2;
  sh.getRange(at, 1).setNumberFormat('@');
  sh.getRange(at, 1, 1, row.length).setValues([row]);
  const sum = cashSummary_(), b = sum.batches.find(x => x.id === id);
  audit_(u, 'تسجيل تحويل بوسطة', id + ' · نزل ' + (amt === '' ? '(اتمسح)' : amt) + (b ? ' · المفروض ' + b.net + (b.diff ? ' · فرق ' + b.diff : ' · مظبوط') : ''));
  if (b && b.diff !== null && b.diff < -1) {
    try { notifyOwner_('💰 فرق في تحويل بوسطة ' + id, 'المفروض ينزل ' + b.net + ' ج، ونزل ' + amt + ' ج. الفرق ' + b.diff + ' ج.\nراجع الشحنات من التطبيق وكلم بوسطة.'); } catch (err) {}
  }
  return Object.assign({ ok: true }, sum);
}

// من القائمة: أول مرة بيجيب كل التحويلات القديمة (ممكن ياخد كام دقيقة)
function cashSyncNow() {
  const r = cashSync_(330000);
  const s = cashSummary_();
  SpreadsheetApp.getUi().alert((r.busy ? 'فيه تحديث شغال دلوقتي، جرب كمان دقيقة.' : '✅ اتحدّث ' + r.updated + ' شحنة' + (r.left ? '، وفاضل ' + r.left + ' هيكملوا لوحدهم في التحديث الجاي' : '') + '.') +
    '\n\nعدد التحويلات: ' + s.batches.length + '\nليك عند بوسطة دلوقتي (لسه ما اتحولش): ' + s.pendingTotal + ' ج');
}
