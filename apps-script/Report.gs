/**
 * Vento — تقرير الشحن والمرتجعات (شهر ديسمبر 2026)
 * ------------------------------------------------------------------
 * ملف جديد جنب Couriers.gs و Relink.gs. بيعمل شيت تقرير لوحده ويحدّثه كل ساعتين.
 * أول مرة: شغّل reportNow من المحرر، هيعمل الشيت ويقولك اللينك.
 *
 * مصدر كل رقم (من غير تخمين):
 *   • الأوردرات: تاب Orders في شيت الشهر (1-12-2026)، صف = أوردر.
 *   • بوسطة: تاب «Bosta Data» (نسخة من كل شحنات بوسطة بحالتها) برقم البوليصة اللي في الصف.
 *     بوليصة اتطبعت ولسه بوسطة ما استلمتهاش، أو اتلغت/اتمسحت = مش شحنة بوسطة (غالباً الطرد مع المندوب).
 *   • المناديب: «شيت الطرود» بتاع شركة المناديب، مربوط بالأوردر بالموبايل والتاريخ (نفس ربط Couriers.gs).
 *   • المرتجع وصل؟ بوسطة: الحالة «Returned to business». المندوب: «تم استلام المرتجع = نعم» أو تاريخ تسليم المرتجع.
 *   • المخزن أكّد؟ تاب «المرتجعات» في شيت المخزن (اللي بيتسجل من أبلكيشن المخزن).
 */

const REP_MONTH = '1-12-2026';
const REP_TITLE = 'تقرير الشحن والمرتجعات · ديسمبر 2026';
const REP_EVERY_H = 2;

function reportNow() {
  const r = reportRun();
  console.log('التقرير: ' + r.url + ' · أوردرات ' + r.rows + ' · اتشحن ' + r.shipped + ' · اتسلم ' + r.delivered + ' · اترفض ' + r.refused + ' · مرتجع لسه ماوصلش ' + r.retWait);
  try { SpreadsheetApp.getUi().alert('✅ اتحدّث التقرير\n\n' + r.url + '\n\nاتشحن: ' + r.shipped + ' · اتسلم: ' + r.delivered + ' · اترفض: ' + r.refused + ' · مرتجع لسه ماوصلش: ' + r.retWait); } catch (e) {}
  return r;
}

function reportRun() {
  repEnsureTrigger_();
  // قراية بس (مش بيكتب في شيتات الأوردرات)، فمش محتاج يستنى المزامنة التانية تخلص
  const files = monthFiles_().map(f => loadOrders_(SpreadsheetApp.openById(f.getId()))).filter(Boolean);
  const recs = curRead_();
  curMatch_(files, recs);
  const o = files.find(f => f.name === REP_MONTH);
  if (!o) throw new Error('مش لاقي شيت ' + REP_MONTH);
  const bd = loadBData_();
  let done = {};
  try { done = retDone_(stockSS_()).done || {}; } catch (e) { log_('report', '', 'المرتجعات المتأكدة: ' + (e.message || e)); }

  const c = o.cols, ex = curExtraCols_(o);
  const byRow = {};
  recs.forEach(x => { if (x.hit && x.hit.o === o) byRow[x.hit.r] = x; });

  const rows = [];
  o.data.forEach((row, r) => {
    if (!String(row[c.cust - 1] || '').trim() && !phone_(row[c.phone - 1])) return;   // صف فاضي
    rows.push(repClassify_(o, row, r, ex, bd, byRow[r], done));
  });
  return repWrite_(rows);
}

// ---------- تصنيف الأوردر ----------
function repClassify_(o, row, r, ex, bd, rec, done) {
  const c = o.cols, g = col => (col ? row[col - 1] : '');
  const deliv = String(g(c.deliv) || '').trim(), prep = String(g(c.prep) || '').trim();
  const reason = String(g(c.reason) || ''), ret = String(g(c.ret) || '');
  const tn = String(g(c.tn) || '').trim();
  const bi = tn ? bd.idx[tn] : undefined, b = bi === undefined ? null : bd.rows[bi];
  const bType = b ? String(b[1]) : '', bCode = b ? Number(b[2]) : 0, bState = b ? String(b[3]) : '';
  const bostaReal = !!b && (bType === 'Send' || bType === 'Return to Origin') && bostaActive_(bState);
  const out = {
    row: r + 2, date: g(c.date), name: String(g(c.cust) || '').split(/\r?\n/)[0].trim(), phone: phone_(g(c.phone)),
    src: String(row[6] || '').trim(), total: num_(g(c.total)), carrier: '', ref: '', status: '', ret: '', retAt: '', confirmed: '',
    origin: '', sheet: deliv, cod: 0, fees: '', note: '', group: ''
  };
  const all = deliv + ' ' + prep + ' ' + out.src;
  const cancelled = /الغاء|إلغاء|ملغ|اتلغ/.test(all);
  const partialHint = /جزء|جزئ/.test(reason + ' ' + ret);

  if (bostaReal) {
    out.carrier = 'بوسطة'; out.ref = tn; out.origin = bState; out.fees = b[10] === '' ? '' : num_(b[10]);
    if (rec && rec.isRet) out.note = 'رجع من المندوب واتشحن تاني ببوسطة';
    if (bType === 'Return to Origin' || bCode === 46) {
      out.group = 'refused'; out.status = 'اترفض';
      out.ret = bCode === 46 ? 'وصل' : 'لسه ماوصلش';
      out.retAt = bCode === 46 ? (b[6] || b[11]) : (b[11] || '');
      out.confirmed = done[tn] ? 'أيوه' : '';
    } else if (bCode === 45) {
      out.group = partialHint ? 'partial' : 'delivered'; out.status = partialHint ? 'اتسلم جزء' : 'اتسلم'; out.cod = num_(b[4]);
      if (partialHint) { out.ret = /استرجاع|وصل/.test(ret) ? 'وصل' : 'لسه ماوصلش'; out.confirmed = done[tn] ? 'أيوه' : ''; }
    } else if (bCode === 48 || bCode === 49) { out.group = 'carrierCancel'; out.status = 'اتلغى من بوسطة'; }
    else if (bCode === 100 || bCode === 101) { out.group = 'lost'; out.status = 'مفقود / تالف'; }
    else { out.group = 'transit'; out.status = bCode === 47 ? 'في الطريق (فيه مشكلة عند بوسطة)' : bCode === 41 ? 'في الطريق (خارج مع مندوب بوسطة)' : 'في الطريق'; }
  } else if (rec) {
    out.carrier = 'مندوب'; out.ref = 'CUR' + rec.code; out.origin = rec.st + (rec.cur ? ' · ' + rec.cur : '');
    const arrived = rec.got;
    if (rec.kind === 'delivered') { out.group = 'delivered'; out.status = 'اتسلم'; out.cod = rec.cod; }
    else if (rec.kind === 'partial') { out.group = 'partial'; out.status = 'اتسلم جزء'; out.cod = rec.cod; out.ret = arrived ? 'وصل' : 'لسه ماوصلش'; out.retAt = rec.retAt || ''; out.confirmed = done['CUR' + rec.code] ? 'أيوه' : ''; }
    else if (rec.kind === 'refused') { out.group = 'refused'; out.status = 'اترفض'; out.ret = arrived ? 'وصل' : 'لسه ماوصلش'; out.retAt = rec.retAt || rec.dlv || ''; out.confirmed = done['CUR' + rec.code] ? 'أيوه' : ''; out.cod = rec.cod; }
    else if (rec.kind === 'exchange') { out.group = 'delivered'; out.status = 'اتسلم (استبدال)'; out.cod = rec.cod; }
    else if (rec.kind === 'open') { out.group = 'transit'; out.status = 'مع المندوب'; }
    else { out.group = 'review'; out.status = 'محتاج مراجعة'; out.note = rec.why || ''; }
  } else if (String(row[ex[1] - 1] || '').trim()) {
    out.carrier = 'مندوب'; out.origin = String(row[ex[1] - 1]) + (row[ex[0] - 1] ? ' · ' + row[ex[0] - 1] : '');
    out.group = 'review'; out.status = 'محتاج مراجعة'; out.note = 'حالة المندوب مكتوبة في الشيت بس الطرد مش لاقيه في شيت المناديب';
  } else if (cancelled) {
    out.group = 'cancelled'; out.status = 'اتلغى قبل الشحن';
  } else {
    out.group = 'notShipped'; out.status = 'لسه ما اتشحنش';
    if (tn && b) { out.ref = tn; out.origin = bState; out.note = 'البوليصة اتطبعت ولسه بوسطة ما استلمتهاش'; }
    else if (tn) { out.ref = tn; out.note = 'رقم البوليصة مش موجود عند بوسطة'; }
    if (/تم\s*الاستلام|رفض/.test(deliv)) { out.group = 'review'; out.status = 'محتاج مراجعة'; out.note = 'الشيت مكتوب «' + deliv + '» ومفيش شحنة بوسطة ولا مندوب'; }
  }
  // الشيت مطابق لشركة الشحن؟
  const want = { delivered: /تم\s*الاستلام|تم\s*التسليم/, partial: /تم\s*الاستلام|جزء/, refused: /رفض|الغاء|مرتجع/, transit: /شركة\s*الشحن|مع\s*المندوب|مؤجل|الطريق/, carrierCancel: /الغاء|ملغ/, lost: /مفقود|تالف/ }[out.group];
  out.match = !want ? '' : !deliv ? 'الشيت فاضي' : want.test(deliv) ? '✓' : 'مختلف';
  return out;
}

// ---------- الكتابة ----------
function repSS_() {
  const p = PropertiesService.getScriptProperties(), k = 'REPORT_SS_' + REP_MONTH;
  let id = p.getProperty(k), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create(REP_TITLE); p.setProperty(k, ss.getId()); }
  return ss;
}

function repTab_(ss, name, i) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name, i); sh.setRightToLeft(true); }
  sh.clear(); sh.setFrozenRows(1);
  return sh;
}

function repWrite_(rows) {
  const ss = repSS_(), now = new Date();
  const fmtD = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'dd/MM/yyyy') : String(v || '');
  const count = (f, car) => rows.filter(x => f(x) && (!car || x.carrier === car)).length;
  const sum = (f, k, car) => rows.filter(x => f(x) && (!car || x.carrier === car)).reduce((s, x) => s + (Number(x[k]) || 0), 0);
  const G = g => x => x.group === g;
  const shipped = x => !!x.carrier;
  const closed = x => ['delivered', 'partial', 'refused', 'lost', 'carrierCancel'].indexOf(x.group) !== -1;
  const pct = (a, b) => b ? Math.round(1000 * a / b) / 10 + '%' : '—';

  // الملخص
  const S = [['', 'بوسطة', 'مندوب', 'الإجمالي']];
  const line = (label, f, k) => S.push([label].concat(['بوسطة', 'مندوب', ''].map(car => k ? Math.round(sum(f, k, car)) : count(f, car))));
  S.push(['آخر تحديث: ' + Utilities.formatDate(now, TZ, 'dd/MM/yyyy HH:mm'), '', '', '']);
  S.push(['كل الأوردرات في شيت ديسمبر', '', '', rows.length]);
  S.push(['اتلغى قبل الشحن', '', '', count(G('cancelled'))]);
  S.push(['لسه ما اتشحنش', '', '', count(G('notShipped'))]);
  S.push(['', '', '', '']);
  line('اتشحن', shipped);
  line('  اتسلم', x => x.group === 'delivered');
  line('  اتسلم جزء ورجع جزء', G('partial'));
  line('  اترفض', G('refused'));
  line('    المرتجع وصل', x => x.group === 'refused' && x.ret === 'وصل');
  line('    المرتجع لسه ماوصلش', x => x.group === 'refused' && x.ret !== 'وصل');
  line('  لسه في الطريق / مع المندوب', G('transit'));
  line('  اتلغى من شركة الشحن', G('carrierCancel'));
  line('  مفقود / تالف', G('lost'));
  line('  محتاج مراجعة', x => x.group === 'review' && !!x.carrier);
  S.push(['', '', '', '']);
  const rate = car => { const d = count(x => x.group === 'delivered' || x.group === 'partial', car), cl = count(closed, car); return pct(d, cl); };
  const rrate = car => { const d = count(G('refused'), car), cl = count(closed, car); return pct(d, cl); };
  S.push(['نسبة الاستلام (من اللي اتقفل)', rate('بوسطة'), rate('مندوب'), rate('')]);
  S.push(['نسبة الرفض (من اللي اتقفل)', rrate('بوسطة'), rrate('مندوب'), rrate('')]);
  S.push(['', '', '', '']);
  line('التحصيل من اللي اتسلم (ج)', x => x.group === 'delivered' || x.group === 'partial', 'cod');
  line('قيمة المرتجعات اللي لسه ماوصلتش (ج)', x => x.ret === 'لسه ماوصلش', 'total');
  line('مصاريف بوسطة (ج)', x => x.carrier === 'بوسطة', 'fees');
  S.push(['', '', '', '']);
  S.push(['مرتجعات وصلت والمخزن لسه ما أكّدش استلامها', '', '', count(x => x.ret === 'وصل' && !x.confirmed)]);
  S.push(['الأوردرات اللي حالة التسليم في الشيت مختلفة عن شركة الشحن', '', '', count(x => x.match === 'مختلف')]);

  let sh = repTab_(ss, 'الملخص', 0);
  sh.getRange(1, 1, S.length, 4).setValues(S);
  sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#111827').setFontColor('#fff');
  sh.setColumnWidth(1, 330); [2, 3, 4].forEach(i => sh.setColumnWidth(i, 110));
  sh.getRange(2, 1).setFontColor('#6b7280');

  const H = ['صف الشيت', 'التاريخ', 'العميل', 'الموبايل', 'المصدر', 'شركة الشحن', 'البوليصة / كود المندوب', 'الحالة', 'المرتجع', 'تاريخ المرتجع', 'المخزن أكّد', 'الحالة عند شركة الشحن', 'حالة التسليم في الشيت', 'الشيت مطابق؟', 'إجمالي الأوردر', 'التحصيل', 'مصاريف بوسطة', 'ملاحظة'];
  const toRow = x => [x.row, fmtD(x.date), x.name, x.phone ? '0' + x.phone : '', x.src, x.carrier || '—', x.ref, x.status, x.ret, fmtD(x.retAt), x.confirmed, x.origin, x.sheet, x.match, x.total, x.cod || '', x.fees, x.note];
  const tab = (name, i, list) => {
    const t = repTab_(ss, name, i), v = [H].concat(list.map(toRow));
    t.getRange(1, 1, v.length, H.length).setValues(v);
    t.getRange(1, 1, 1, H.length).setFontWeight('bold').setBackground('#111827').setFontColor('#fff').setWrap(true);
    t.getRange(1, 4, v.length, 1).setNumberFormat('@');
    if (v.length > 1) { try { t.getRange(1, 1, v.length, H.length).createFilter(); } catch (e) {} }
  };
  tab('كل الأوردرات', 1, rows);
  tab('مرتجعات لسه ماوصلتش', 2, rows.filter(x => x.ret === 'لسه ماوصلش'));
  tab('مرتجعات وصلت', 3, rows.filter(x => x.ret === 'وصل'));
  tab('لسه في الطريق', 4, rows.filter(x => x.group === 'transit'));
  tab('محتاج مراجعة', 5, rows.filter(x => x.group === 'review' || x.match === 'مختلف'));
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  log_('report', '', 'اتحدّث: ' + rows.length + ' أوردر · ' + ss.getUrl());
  return {
    url: ss.getUrl(), rows: rows.length, shipped: count(shipped), delivered: count(x => x.group === 'delivered' || x.group === 'partial'),
    refused: count(G('refused')), retWait: count(x => x.group === 'refused' && x.ret !== 'وصل')
  };
}

// تحديث لوحده كل ساعتين (أول مرة reportNow بيعمله)
function repEnsureTrigger_() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('REPORT_EVERY') === String(REP_EVERY_H)) return;
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'reportRun').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('reportRun').timeBased().everyHours(REP_EVERY_H).create();
  p.setProperty('REPORT_EVERY', String(REP_EVERY_H));
}
