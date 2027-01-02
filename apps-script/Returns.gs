/**
 * Vento — استلام المرتجعات في المخزن
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs و Auth.gs و Security.gs.
 *
 * • لما بوسطة تسجّل إن المرتجع "رجع للبيزنس"، بيظهر في التطبيق (تاب المخزن) في كارت "مرتجعات وصلت".
 * • عامل المخزن (أو المدير) يفتحه، يعلّم القطع اللي وصلت سليمة، ويدوس "استلمت".
 *   → كل قطعة سليمة بتتسجل "وارد" في الحركة بملاحظة "مرتجع <البوليصة>" وتدخل الرصيد.
 *   → القطع اللي ما وصلتش أو تالفة ما بتدخلش، وبتتكتب في تاب "المرتجعات" عشان المدير يراجعها.
 * • القطعة اللي السيستم مش متأكد من كودها أو لونها (ملتزمين بالكود): العامل ما يقدرش يدخلها،
 *   والمدير بس يختار الكود واللون الصح.
 * • المرتجعات اللي لسه في الطريق بتظهر تحت "جاية في الطريق" للعلم بس.
 * • خدمة العملاء بيشوفوا "جاية في الطريق" بس (مشاهدة من غير تعديل).
 * • مرتجعات المناديب الخاصين (Couriers.gs) بتظهر في نفس الكارت برقم زي CUR569.
 *
 * الخصم من المخزن لسه من البوليصة زي ما هو (مش أوتوماتيك).
 */

const RET_TAB = 'المرتجعات';
const RET_HEAD = ['البوليصة', 'النوع', 'العميل', 'رجعت لبوسطة', 'الحالة', 'اللي دخل المخزن', 'اللي ما دخلش', 'ملاحظة', 'استلمها', 'وقت الاستلام'];
const RET_OPEN_STATES = ['10', '11', '20', '21', '22', '23', '24', '25', '30', '40', '41', '42', '43', '44', '47'];
const RET_TYPES = { 'Return to Origin': 'مرتجع', 'Customer Return Pickup': 'استرجاع من العميل', 'Exchange': 'استبدال' };

function retCan_(u) { return !!u && (u.role === 'admin' || u.role === 'wh'); }

// بيعرض بس المرتجعات اللي رجعت لبوسطة من أول ما النسخة دي اتشغلت وطالع (القديم كله مش بيظهر)
function retFrom_() {
  const p = PropertiesService.getScriptProperties();
  let v = Number(p.getProperty('RETURNS_FROM2'));
  if (!v) { v = Date.now(); p.setProperty('RETURNS_FROM2', String(v)); }
  return v;
}

function retSheet_(ss) {
  let sh = ss.getSheetByName(RET_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(RET_TAB);
  sh.getRange(1, 1, 1, RET_HEAD.length).setValues([RET_HEAD]).setFontWeight('bold').setBackground('#111827').setFontColor('#fff');
  sh.setFrozenRows(1); sh.setRightToLeft(true);
  sh.getRange('A:A').setNumberFormat('@');
  try { protectOwnerOnly_(sh, 'المرتجعات: بتتسجل من التطبيق'); } catch (e) {}
  return sh;
}

function retDone_(ss) {
  const sh = retSheet_(ss), done = {}, recent = [];
  if (sh.getLastRow() < 2) return { done: done, recent: recent };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, RET_HEAD.length).getValues();
  // done[البوليصة] = بيانات الاستلام (مين واستلم إمتى ودخل إيه) عشان التطبيق يوريها
  rows.forEach(r => { const k = String(r[0]).trim(); if (k) done[k] = { status: r[4], inn: r[5], out: r[6], by: r[8], at: r[9] instanceof Date ? r[9].toISOString() : '' }; });
  rows.slice(-30).reverse().forEach(r => recent.push({
    tn: String(r[0]), type: r[1], customer: r[2], status: r[4], inn: r[5], out: r[6], note: r[7], by: r[8],
    at: r[9] instanceof Date ? r[9].toISOString() : ''
  }));
  return { done: done, recent: recent };
}

// ---------- قراءة القطع من وصف الأوردر ----------
function retColorNum_(c) { const m = /^0*(\d+)#$/.exec(String(c || '').trim()); return m ? m[1] : null; }

function retParse_(desc, byCode) {
  const parts = String(desc || '').split(/\s\+\s/).map(s => s.trim()).filter(Boolean);
  return parts.map(part => {
    const line = { text: part, v: '', code: '', color: '', why: '' };
    const m = /SKU\s*[:#]?\s*([A-Za-z0-9]+(?:-[A-Za-z0-9]+)?)/i.exec(part);
    if (!m) { line.why = 'مفيش كود في الوصف'; return line; }
    const code = m[1].toUpperCase();
    line.code = code;
    const list = byCode[code];
    if (!list) { line.why = 'الكود ' + code + ' مش موجود في المخزن'; return line; }
    const before = part.slice(0, m.index), nums = before.match(/(\d+)\s*#/g);
    let hit;
    if (nums) {
      const n = String(Number(nums[nums.length - 1].replace(/\D/g, '')));
      hit = list.filter(it => retColorNum_(it.color) === n);
    } else {
      const low = part.toLowerCase();
      hit = list.filter(it => !retColorNum_(it.color) && new RegExp('(^|[^a-z])' + it.color.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '([^a-z]|$)').test(low));
      if (hit.length > 1) { const L = Math.max.apply(null, hit.map(h => h.color.length)); hit = hit.filter(h => h.color.length === L); }
    }
    if (hit.length === 1) { line.v = hit[0].v; line.color = hit[0].color; }
    else line.why = 'اللون مش واضح للكود ' + code;
    return line;
  });
}

// ---------- القائمة من بوسطة (متخزنة ٣ دقايق) ----------
function retBosta_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('RET_BOSTA');
  if (hit) return JSON.parse(hit);
  const from = retFrom_();
  const desc = x => ((x.specs && x.specs.packageDetails && x.specs.packageDetails.description) || '').trim();
  const cnt = x => (x.specs && x.specs.packageDetails && x.specs.packageDetails.itemsCount) || 0;
  const name = x => ((x.receiver && (x.receiver.fullName || x.receiver.firstName)) || '').replace(/["\s]+/g, ' ').trim();

  // وقت رجوعه الحقيقي (بوسطة بتغيّر updatedAt على المرتجعات القديمة كل شوية، فكانت بتبان كأنها وصلت النهارده)
  const backAt = x => { const s = x.state || {}, t = new Date(s.returnedToBusiness || s.deliveryTime || x.updatedAt || x.createdAt).getTime(); return isNaN(t) ? 0 : t; };
  const arrived = [];
  bostaSearch_(['46'], 2).forEach(x => {
    const t = x.type && x.type.value;
    if (!RET_TYPES[t] || backAt(x) < from) return;
    let d = desc(x), n = cnt(x);
    if (t === 'Customer Return Pickup') {
      const det = getDelivery_(x.trackingNumber) || {}, rs = det.returnSpecs && det.returnSpecs.packageDetails;
      if (rs) { d = (rs.description || '').trim(); n = rs.itemsCount || n; }
    }
    if (t === 'Exchange') { const m = /المرتجع\s*([^)]*)\)/.exec(d); d = m ? m[1].trim() : ''; n = 1; }
    arrived.push({ tn: String(x.trackingNumber), type: RET_TYPES[t], customer: name(x), at: new Date(backAt(x)).toISOString(), desc: d, count: n });
  });

  const coming = [];
  bostaSearch_(RET_OPEN_STATES, 2).forEach(x => {
    const t = x.type && x.type.value;
    if (t !== 'Return to Origin' && t !== 'Customer Return Pickup') return;
    const sc = String(x.state && x.state.code), today = sc === '41';   // 41: المندوب طالع بيه ليك (اللي جاي بكود الـ OTP)
    const g = retStage_(x);
    coming.push({ tn: String(x.trackingNumber), type: RET_TYPES[t], customer: name(x), state: today ? 'خارج ليك النهارده مع المندوب' : g.label, desc: desc(x), count: cnt(x), today: today,
      stage: g.stage, hub: g.hub, why: retWhy_(x), since: retSince_(x) });
  });
  coming.sort((a, b) => a.stage - b.stage);
  const out = { arrived: arrived, coming: coming };
  try { cache.put('RET_BOSTA', JSON.stringify(out), 180); } catch (e) {}
  return out;
}

// المرتجع فين بالظبط عند بوسطة (الرقم الأصغر = أقرب لك)
function retStage_(x) {
  const s = x.state || {}, c = Number(s.code);
  const hub = (s.receivedAtWarehouse && s.receivedAtWarehouse.warehouse && (s.receivedAtWarehouse.warehouse.nameAr || s.receivedAtWarehouse.warehouse.name)) || '';
  if (c === 41) return { stage: 1, hub: hub, label: 'خارج ليك النهارده مع المندوب' };
  if (c >= 40 && c <= 44) return { stage: 2, hub: hub, label: 'خارج ليك مع مندوب بوسطة' };
  if (c === 24 || c === 25) return { stage: 3, hub: hub, label: 'وصل مخزن بوسطة' + (hub ? ' · ' + hub : '') };
  if (c === 30) return { stage: 4, hub: hub, label: 'بيتنقل بين فروع بوسطة' + (hub ? ' · من ' + hub : '') };
  if (c === 20) return { stage: 5, hub: hub, label: 'متجهز للرجوع عند بوسطة' };
  if (c === 47) return { stage: 6, hub: hub, label: 'فيه مشكلة عند بوسطة' };
  return { stage: 7, hub: hub, label: 'بوسطة لسه بتستلمه' };
}

// ليه رجع: آخر سبب إلغاء سجّله مندوب بوسطة
function retWhy_(x) {
  const ex = ((x.state && x.state.exception) || []).filter(e => /^Cancellation/i.test(e.reason || ''));
  const r = ex.length ? String(ex[ex.length - 1].reason || '') : '';
  if (!r) return '';
  if (/refuse/i.test(r)) return 'العميل رفض الاستلام';
  if (/product/i.test(r)) return 'مشكلة في المنتج';
  if (/address|location/i.test(r)) return 'مشكلة في العنوان';
  if (/phone|answer|reach/i.test(r)) return 'العميل مش بيرد';
  if (/business|shipper/i.test(r)) return 'إلغاء من عندك';
  return r.replace(/^Cancellation\s*-\s*/i, '').slice(0, 60);
}

// اتحوّل مرتجع من إمتى
function retSince_(x) {
  const s = x.state || {}, t = (s.canceled && s.canceled.time) || x.createdAt;
  const d = new Date(t);
  return isNaN(d.getTime()) ? '' : d.toISOString();
}

// مرتجعات المناديب الخاصين (Couriers.gs) — لو الملف مش موجود بترجع فاضية
function retCur_() {
  try { return typeof curReturns_ === 'function' ? curReturns_() : { arrived: [], coming: [] }; }
  catch (e) { log_('returns', '', 'المناديب: ' + (e.message || e)); return { arrived: [], coming: [] }; }
}

// اللي بيروح للتطبيق مع بيانات المخزن
function returnsFor_(u, ss, d) {
  const byCode = {};
  d.items.forEach(it => { (byCode[String(it.code).toUpperCase()] = byCode[String(it.code).toUpperCase()] || []).push(it); });
  // اللي جاي في الطريق: بنقرا القطع من الوصف عشان يبان إيه بالظبط اللي راجع (كود ولون)
  const withLines = list => list.map(r => Object.assign({}, r, { lines: retParse_(r.desc, byCode) }));
  if (u && u.role === 'cs') {   // خدمة العملاء: يشوفوا اللي جاي في الطريق بس، من غير أي تعديل
    try { return { viewOnly: true, coming: withLines(retBosta_().coming.concat(retCur_().coming)) }; }
    catch (e) { return { viewOnly: true, error: String(e.message || e) }; }
  }
  if (!retCan_(u)) return null;
  try {
    const b = retBosta_(), cu = retCur_(), dn = retDone_(ss);
    // اللي المندوب طالع بيه النهارده بيتحسب مع اللي وصل، عشان تقدر تدوس «استلمت» أول ما يسلّمه
    const today = b.coming.filter(r => r.today);
    b.arrived = b.arrived.concat(today); b.coming = b.coming.filter(r => !r.today);
    // مرتجعات المناديب مش بتظهر لوحدها: العامل بيدوّر بالاسم أو الموبايل على اللي وصل فعلاً ويستلمه
    // اللي اتستلم بيفضل يظهر في البحث متعلّم «اتستلم» (مين وإمتى) عشان العامل مايحتارش ومايستلمهوش تاني
    const cur = cu.arrived.concat(cu.coming).map(r => Object.assign({}, r, { lines: retParse_(r.desc, byCode), done: dn.done[r.tn] || null }));
    // المناديب قالوا سلّموه من أكتر من يومين ولسه مادخلش المخزن (للمدير)
    const curLate = u.role === 'admin' ? cur.filter(r => !r.done && r.got && r.gotAt && Date.now() - new Date(r.gotAt).getTime() >= 2 * DAY) : [];
    // المرتجعات اليومية بس: اللي جاي مع المندوب النهارده أو اللي وصل النهارده (القديم ما بيظهرش)
    const tday = retDay_(Date.now());
    const arrived = b.arrived.filter(r => !dn.done[r.tn] && (r.today || (r.at && retDay_(r.at) === tday))).map(r => {
      const lines = retParse_(r.desc, byCode);
      return Object.assign({}, r, { lines: lines, mismatch: r.count && r.count !== lines.length ? r.count : 0 });
    });
    let otp = null;
    try { otp = typeof returnOtp_ === 'function' ? returnOtp_() : null; } catch (e) {}
    return { arrived: arrived, coming: withLines(b.coming), cur: cur, curLate: curLate, recent: dn.recent, canResolve: u.role === 'admin', otp: otp };
  } catch (e) {
    log_('returns', '', String(e.message || e));
    return { error: String(e.message || e) };
  }
}

function retDay_(t) { return Utilities.formatDate(new Date(t), TZ, 'yyyy-MM-dd'); }

// إيميل المرتجعات اليومية: أول ما بوسطة تبعت كود المندوب، بيتبعت مرة واحدة باللي جاي النهارده وقطعه (من alertsRun)
function retTodayMail_(silent) {
  const o = typeof returnOtp_ === 'function' ? returnOtp_(true) : null;
  if (!o || !o.code || retDay_(o.at) !== retDay_(Date.now())) return null;
  const p = PropertiesService.getScriptProperties(), key = retDay_(o.at) + ':' + o.code;
  if (p.getProperty('RET_OTP_SENT') === key) return null;
  const ss = stockSS_(), r = returnsFor_({ role: 'admin', name: 'السيستم' }, ss, stockRead_(ss)) || {};
  const t = (r.arrived || []).filter(x => x.today);
  if (!t.length) return null;   // بوسطة لسه ما طلّعتهمش مع المندوب: نجرب التشييك الجاي
  p.setProperty('RET_OTP_SENT', key);
  if (silent) return null;
  const pcs = l => l.map(x => x.v || ('⚠️ ' + x.text)).join(' + ');
  return {
    title: '📦 مرتجعات جاية النهارده مع المندوب · الكود ' + o.code + ' (' + t.length + ')',
    head: ['البوليصة', 'النوع', 'العميل', 'القطع'],
    rows: t.map(x => ['<b>' + x.tn + '</b>', x.type, x.customer, pcs(x.lines)]),
    wa: '📦 مرتجعات النهارده (الكود ' + o.code + '):\n' + t.map(x => x.tn + ' · ' + pcs(x.lines)).join('\n')
  };
}

// ---------- تأكيد الاستلام ----------
// body: { tn, got: [true/false لكل سطر], pick: { رقم السطر: "كود لون" } (للمدير بس), note }
function returnConfirm_(u, ss, body) {
  if (!retCan_(u)) return { error: 'استلام المرتجعات للمخزن والمدير بس' };
  const tn = String(body.tn || '').trim();
  const d = stockRead_(ss), dn = retDone_(ss);
  if (dn.done[tn]) return { error: 'المرتجع ده اتسجل قبل كده' };
  const all = returnsFor_(u, ss, d) || {};
  const rec = (all.arrived || []).concat((all.cur || []).filter(x => !x.done)).find(x => x.tn === tn);
  if (!rec) return { error: 'المرتجع ده مش في قايمة المرتجعات المفتوحة' };
  const got = Array.isArray(body.got) ? body.got : [], pick = body.pick || {}, note = String(body.note || '').slice(0, 300);
  // المدير: مرتجع قديم اتستلم قبل السيستم → يختفي من غير ما يدخل المخزن تاني
  if (body.old) {
    if (u.role !== 'admin') return { error: 'ده للمدير بس' };
    retSheet_(ss).appendRow([tn, rec.type, rec.customer, rec.at ? new Date(rec.at) : '', 'اتستلم قبل كده', '', '', note || 'اتقفل من غير ما يدخل المخزن', u.name, new Date()]);
    audit_(u, 'قفل مرتجع قديم', tn + ' · من غير ما يدخل المخزن');
    return { ok: true, status: 'اتستلم قبل كده', added: 0 };
  }
  const inn = [], out = [], rows = [], bal = {};
  rec.lines.forEach((ln, i) => {
    let v = ln.v;
    if (!v && u.role === 'admin' && pick[i]) v = String(pick[i]).trim();
    const it = v && d.byV[v];
    if (got[i] && it) {
      bal[v] = (bal[v] == null ? it.qty : bal[v]) + 1;
      rows.push([new Date(), it.code, it.color, 'وارد', 1, bal[v], u.name, 'مرتجع ' + tn]);
      inn.push(it.v);
    } else out.push((it ? it.v : ln.text) + (got[i] ? ' (مش متعرف)' : ' (ما وصلتش/تالفة)'));
  });
  if (rows.length) {
    const ms = ss.getSheetByName(ST_MOVES), start = ms.getLastRow() + 1;
    ms.getRange(start, 2, rows.length, 1).setNumberFormat('@');
    ms.getRange(start, 1, rows.length, 8).setValues(rows);
  }
  const status = !out.length ? 'استلمت كامل' : inn.length ? 'استلمت ناقص' : 'ما دخلش حاجة', when = new Date();
  retSheet_(ss).appendRow([tn, rec.type, rec.customer, rec.at ? new Date(rec.at) : '', status, inn.join('، '), out.join('، '), note, u.name, when]);
  audit_(u, 'استلام مرتجع', tn + ' · ' + status + (inn.length ? ' · دخل: ' + inn.join('، ') : '') + (out.length ? ' · ما دخلش: ' + out.join('، ') : '') + (note ? ' · ' + note : ''));
  if (out.length) notifyOwner_('📦 Vento: مرتجع وصل ناقص أو فيه مشكلة', 'البوليصة: ' + tn + '\nاستلمه: ' + u.name + '\nما دخلش المخزن: ' + out.join('، ') + (note ? '\nملاحظة: ' + note : ''));
  // إيصال الاستلام اللي بيظهر للعامل بعد ما يدوس «استلمت»
  return { ok: true, status: status, added: inn.length,
    receipt: { tn: tn, type: rec.type, customer: rec.customer, phone: rec.phone || '', status: status, inn: inn, out: out, note: note, by: u.name, at: when.toISOString() } };
}
