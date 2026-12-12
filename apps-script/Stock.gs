/**
 * Vento × Bosta — المخزن (الأكواد بالألوان)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs في نفس مشروع Apps Script بتاع "Bosta Control".
 * بيقرا ويكتب في شيت منفصل اسمه "Vento · المخزن" (مش شيت الشهر).
 *
 * الصلاحيات (من تاب "المستخدمين" زي باقي التطبيق):
 *   مدير        → يشوف، يسجل وارد/صادر/جرد، يضيف أكواد، ويغير حد التنبيه
 *   مخزن        → يشوف الكميات بس
 *   خدمة عملاء  → يشوف الكميات بس
 *
 * التطبيق بيكلم السكريبت كده:
 *   GET  <WEBAPP_URL>?api=stock&key=<كود الشخص>            → البيانات
 *   POST <WEBAPP_URL>?api=stock   body: {key, op, ...}      → تسجيل حركة / إضافة أكواد / حد التنبيه
 *   POST <WEBAPP_URL>?api=stock   body: {key, op:'compList'|'compensate', ...}
 *        → الأوردرات الضايعة اللي بوسطة عوّضت عليها (تاب "التعويضات"، للمدير بس)
 */

const STOCK_FILE_DEFAULT = '1oxHgEGF1ThkB7rYZt--XwB1o3lxChf1zQn2ckUs__PI';
const ST_CODES = 'الأكواد', ST_MOVES = 'الحركة', ST_PAL = 'الألوان', ST_COMP = 'التعويضات';
const ST_TYPES = ['وارد', 'صادر', 'جرد'];
// ألوان AOLONG و Himawari مكتوبة برقم الشباك (1# أو 04#) ومش محتاجة تبقا في صفحة الألوان
const ST_NUM_COLOR = /^\d+#$/;

function stockSS_() {
  const id = String(getSetting_('STOCK_FILE_ID') || '').trim() || STOCK_FILE_DEFAULT;
  return SpreadsheetApp.openById(id);
}

// الكود + اللون = صنف واحد (مثلاً: 2403 Black)
function stKey_(code, color) { return String(code).trim() + ' ' + String(color).trim(); }

function stockCan_(u, what) {
  if (!u) return false;
  if (what === 'view') return true;
  if (what === 'move') return u.role === 'admin';   // التسجيل للمدير بس
  if (what === 'codes') return u.role === 'admin';
  return false;
}

// كل البيانات اللي التطبيق محتاجها، والرصيد بيتحسب هنا بنفس طريقة الشيت:
// آخر "جرد" للكود ده + الوارد − الصادر اللي بعده
function stockRead_(ss) {
  const pal = {}, palList = [];
  const ps = ss.getSheetByName(ST_PAL);
  if (ps && ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, 2).getDisplayValues().forEach(r => {
    const n = String(r[0]).trim(); if (!n) return;
    pal[n] = { hex: String(r[1]).trim() };
    palList.push({ name: n, hex: pal[n].hex });
  });

  const items = [], byV = {};
  const cs = ss.getSheetByName(ST_CODES);
  if (cs && cs.getLastRow() > 1) cs.getRange(2, 1, cs.getLastRow() - 1, 5).getDisplayValues().forEach((r, i) => {
    const code = String(r[0]).trim(); if (!code) return;
    const color = String(r[2]).trim(), p = pal[color] || {};
    const v = stKey_(code, color);
    const it = { row: i + 2, code: code, name: String(r[1]).trim(), color: color, hex: p.hex || '', v: v, min: Number(r[3]) || 0, qty: 0, brand: String(r[4]).trim() };
    items.push(it); byV[v] = it;
  });

  const moves = [];
  const ms = ss.getSheetByName(ST_MOVES);
  if (ms && ms.getLastRow() > 1) {
    const vals = ms.getRange(2, 1, ms.getLastRow() - 1, 8).getValues();
    const bal = {};
    vals.forEach(r => {
      const code = String(r[1]).trim(), t = String(r[3]).trim(), q = Number(r[4]) || 0;
      if (!code || ST_TYPES.indexOf(t) === -1) return;
      const v = stKey_(code, r[2]);
      bal[v] = t === 'جرد' ? q : (bal[v] || 0) + (t === 'وارد' ? q : -q);
      moves.push({ at: r[0] instanceof Date ? r[0].toISOString() : '', v: v, type: t, qty: q, after: bal[v], by: String(r[6] || ''), note: String(r[7] || '') });
    });
    Object.keys(bal).forEach(v => { if (byV[v]) byV[v].qty = bal[v]; });
  }
  return { palette: palList, items: items, byV: byV, moves: moves };
}

// تاب "التعويضات": رقم البوليصة | التاريخ | مين | القيمة | العميل
// أي أوردر هنا بيختفي من "ضايعة عند بوسطة" في التطبيق، ولو اتمسح سطره بيرجع يظهر
function compSheet_(ss) {
  let sh = ss.getSheetByName(ST_COMP);
  if (!sh) {
    sh = ss.insertSheet(ST_COMP);
    sh.getRange(1, 1, 1, 5).setValues([['رقم البوليصة', 'التاريخ', 'مين', 'القيمة', 'العميل']]).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
// كل سطور العمود الأول بالترتيب (حتى الفاضية) عشان رقم السطر يفضل صح وقت المسح
function compRows_(ss) {
  const sh = ss.getSheetByName(ST_COMP);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => String(r[0]).trim());
}
function compList_(ss) { return compRows_(ss).filter(String); }

function stockData_(key, quiet) {
  const u = userOf_(key);
  if (!u) throw new Error('unauthorized');
  if (!quiet) auditOnce_(u, 'فتح المخزن', '', 30);
  const ss = stockSS_(), d = stockRead_(ss);
  return {
    returns: returnsFor_(u, ss, d),   // المرتجعات اللي وصلت ومحتاجة استلام (Returns.gs) — للمخزن والمدير، وخدمة العملاء يشوفوا الجاي بس
    user: u,
    can: { move: stockCan_(u, 'move'), codes: stockCan_(u, 'codes') },
    palette: d.palette,
    items: d.items,
    moves: d.moves.slice(-300).reverse(),
    updatedAt: new Date().toISOString()
  };
}

function stockPost_(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) { return { error: 'bad request' }; }
  setReq_(e, body);
  const u = userOf_(body.key);
  if (!u) return { error: 'unauthorized' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: 'السيستم مشغول، جرب تاني كمان ثواني' };
  try {
    const ss = stockSS_();
    if (body.op === 'compList' || body.op === 'compensate') {
      if (u.role !== 'admin') return { error: 'التعويضات للمدير بس' };
      if (body.op === 'compensate') {
        const tn = String(body.tn || '').trim();
        if (!tn) return { error: 'رقم البوليصة ناقص' };
        const sh = compSheet_(ss), have = compRows_(ss);
        if (body.on && have.indexOf(tn) === -1) {
          sh.appendRow(["'" + tn, new Date(), u.name, Number(body.value) || 0, String(body.customer || '').slice(0, 100)]);
        }
        if (!body.on) {
          for (let i = have.length - 1; i >= 0; i--) if (have[i] === tn) sh.deleteRow(i + 2);
        }
      }
      return { ok: true, compensated: compList_(ss) };
    }
    if (body.op === 'move') {
      if (!stockCan_(u, 'move')) return { error: 'مش مسموح لك تسجل حركة' };
      const d = stockRead_(ss);
      const it = d.byV[String(body.v || '').trim()];
      const type = String(body.type || ''), qty = Math.floor(Number(body.qty));
      if (!it) return { error: 'الكود ده مش موجود في الشيت' };
      if (ST_TYPES.indexOf(type) === -1) return { error: 'نوع الحركة غلط' };
      if (!(qty >= 0) || (type !== 'جرد' && qty === 0)) return { error: 'اكتب كمية صحيحة' };
      const after = type === 'جرد' ? qty : it.qty + (type === 'وارد' ? qty : -qty);
      if (after < 0) return { error: 'الكمية أكبر من الرصيد (' + it.qty + ')' };
      const note = String(body.note || '').slice(0, 200);
      ss.getSheetByName(ST_MOVES).appendRow([new Date(), it.code, it.color, type, qty, after, u.name, note]);
      audit_(u, 'حركة مخزن: ' + type, it.v + ' · الكمية ' + qty + ' · الرصيد قبل ' + it.qty + ' وبعد ' + after + (note ? ' · ' + note : ''));
      return Object.assign(stockData_(body.key, true), { ok: true, done: { v: it.v, after: after } });
    }
    if (body.op === 'returnConfirm') {
      const r = returnConfirm_(u, ss, body);
      if (r.error) return r;
      try { CacheService.getScriptCache().remove('RET_BOSTA'); } catch (e) {}
      return Object.assign(stockData_(body.key, true), r);
    }
    if (body.op === 'addCodes') {
      if (!stockCan_(u, 'codes')) return { error: 'إضافة الأكواد للمدير بس' };
      const d = stockRead_(ss);
      const names = {}; d.palette.forEach(p => names[p.name] = p);
      const have = {}; d.items.forEach(it => have[it.code + '|' + it.color] = 1);
      const rows = [], skipped = [];
      (Array.isArray(body.items) ? body.items : []).slice(0, 300).forEach(x => {
        const code = String(x.code || '').trim(), color = String(x.color || '').trim();
        if (!code || !color) return;
        if (!names[color] && !ST_NUM_COLOR.test(color)) { skipped.push(code + ' ' + color + ' (لون مش في صفحة الألوان)'); return; }
        if (have[code + '|' + color]) { skipped.push(code + ' ' + color + ' (موجود)'); return; }
        have[code + '|' + color] = 1;
        rows.push([code, String(x.name || '').trim(), color, Math.max(0, Math.floor(Number(x.min))) || 5, String(x.brand || '').trim()]);
      });
      if (rows.length) {
        const sh = ss.getSheetByName(ST_CODES);
        const start = Math.max(sh.getLastRow(), 1) + 1;
        sh.getRange(start, 1, rows.length, 1).setNumberFormat('@');
        sh.getRange(start, 1, rows.length, 5).setValues(rows);
      }
      if (rows.length || skipped.length) audit_(u, 'إضافة أكواد', 'اتضاف ' + rows.length + ': ' + rows.map(r => r[0] + ' ' + r[2]).join('، ').slice(0, 300) + (skipped.length ? ' · اتساب ' + skipped.length : ''));
      return Object.assign(stockData_(body.key, true), { ok: true, added: rows.length, skipped: skipped });
    }
    if (body.op === 'setMin') {
      if (!stockCan_(u, 'codes')) return { error: 'تغيير حد التنبيه للمدير بس' };
      const min = Math.floor(Number(body.min));
      if (!(min >= 0)) return { error: 'اكتب رقم صحيح' };
      const d = stockRead_(ss);
      const v = String(body.v || '').trim(), code = String(body.code || '').trim();
      const hit = d.items.filter(it => v ? it.v === v : (code && it.code === code));
      if (!hit.length) return { error: 'الكود ده مش موجود في الشيت' };
      const sh = ss.getSheetByName(ST_CODES);
      hit.forEach(it => sh.getRange(it.row, 4).setValue(min));
      audit_(u, 'تغيير حد التنبيه', hit.map(it => it.v + ' من ' + it.min).join('، ').slice(0, 300) + ' → ' + min);
      return Object.assign(stockData_(body.key, true), { ok: true, changed: hit.length });
    }
    return { error: 'unknown op' };
  } catch (err) {
    log_('stock', '', 'Error: ' + err);
    return { error: String(err.message || err) };
  } finally {
    lock.releaseLock();
  }
}

// من القائمة: تجربة إن السكريبت شايف شيت المخزن
function testStock() {
  const ui = SpreadsheetApp.getUi();
  try {
    const d = stockRead_(stockSS_());
    ui.alert('✅ شيت المخزن شغال.\n\nأكواد بالألوان: ' + d.items.length + '\nحركات: ' + d.moves.length + '\nألوان: ' + d.palette.length);
  } catch (e) { ui.alert('❌ ' + e.message); }
}
