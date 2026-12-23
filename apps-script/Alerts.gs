/**
 * Vento — التنبيهات (المرحلة الرابعة)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs و Auth.gs و Security.gs و Returns.gs.
 *
 * كل ساعة السكربت بيبص ويبعت إيميل (وواتساب لو متظبط) بالجديد بس، كل حاجة مرة واحدة:
 *   1) المخزون: أي لون رصيده نزل تحت حد التنبيه أو خلص.
 *   2) الشحنات الضايعة: أي شحنة بوسطة حطتها "ضايعة" أو "تالفة".
 *   3) المرتجعات المتأخرة: مرتجع بقاله أكتر من RETURN_STUCK_DAYS يوم (افتراضي 7) ولسه ما رجعش.
 *   4) المناديب الخاصين: طرد بقاله أكتر من COURIER_LATE_DAYS يوم (افتراضي 2) عند المندوب (Couriers.gs).
 *
 * نفس التنبيهات بتظهر على التطبيق للتيم (كل واحد حسب صلاحيته) من alertsData_.
 * ومع كل تشييك بيحدّث تحويلات بوسطة (Money.gs).
 *
 * التشغيل: من قائمة 📦 Bosta ← 🔔 تشغيل التنبيهات (مرة واحدة).
 */

const ALERT_LOST_CODES = [100, 101, 102, 103, 105];
const ALERT_CLOSED_CODES = [45, 46, 48, 49, 100, 101, 102, 103, 104, 105];

function alertsSetup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'alertsRun').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('alertsRun').timeBased().everyHours(1).create();
  // أول مرة: نسجّل الوضع الحالي من غير ما نبعت (عشان ما يجيلكش إيميل بكل القديم)
  const r = alertsRun(true);
  try { audit_({ name: 'صاحب الشيت', role: 'admin', uname: '' }, 'تشغيل التنبيهات', 'كل ساعة'); } catch (e) {}
  SpreadsheetApp.getUi().alert('✅ التنبيهات اشتغلت، وهتتشيك كل ساعة.\n\n' +
    'الوضع دلوقتي (مش هيتبعت عنه تنبيه، من هنا ورايح الجديد بس):\n' +
    '• مخزون ناقص أو خلص: ' + r.low + ' لون\n• شحنات ضايعة: ' + r.lost + '\n• مرتجعات متأخرة: ' + r.ret + '\n\n' +
    'الإيميلات بتروح لـ: ' + alertTo_().join('، '));
}

// الإيميلات: اللي في الإعدادات (ALERT_EMAILS)، ولو فاضية يبقى إيميل صاحب الشيت
function alertTo_() {
  let to = [];
  try { to = alertEmails_(); } catch (e) {}
  to = to.filter(Boolean);
  if (!to.length) { const o = ownerEmail_(); if (o) to = [o]; }
  return to;
}

// silent = true: بيسجّل اللي موجود بس من غير ما يبعت
function alertsRun(silent) {
  const props = PropertiesService.getScriptProperties();
  const out = { low: 0, lost: 0, ret: 0, sent: 0 };
  const sections = [], wa = [];

  // ---------- 1) المخزون ----------
  try {
    const d = stockRead_(stockSS_());
    const low = d.items.filter(it => it.qty <= 0 || (it.min && it.qty < it.min));
    out.low = low.length;
    const seen = JSON.parse(props.getProperty('ALERT_LOW') || '{}'), now = {};
    const fresh = [];
    low.forEach(it => {
      const st = it.qty <= 0 ? 'zero' : 'low';
      now[it.v] = st;
      if (seen[it.v] !== st) fresh.push(it);   // جديد، أو كان ناقص وبقى خلص
    });
    props.setProperty('ALERT_LOW', JSON.stringify(now));   // اللي اتملى تاني بيطلع لوحده
    if (fresh.length && !silent) {
      fresh.sort((a, b) => a.qty - b.qty);
      sections.push(alertTable_('📦 مخزون محتاج متابعة (' + fresh.length + ')', ['الكود', 'المنتج', 'اللون', 'الرصيد', 'حد التنبيه'],
        fresh.map(it => [it.code, it.name, it.color, it.qty <= 0 ? '<b style="color:#b91c1c">خلص</b>' : '<b style="color:#b45309">' + it.qty + '</b>', it.min || '—'])));
      wa.push('📦 مخزون: ' + fresh.slice(0, 8).map(it => it.v + ' (' + (it.qty <= 0 ? 'خلص' : it.qty) + ')').join('، ') + (fresh.length > 8 ? '…' : ''));
    }
  } catch (e) { log_('alerts', '', 'المخزون: ' + (e.message || e)); }

  // ---------- 2 و 3) بوسطة ----------
  try {
    const bd = loadBData_();
    const days = Number(getSetting_('RETURN_STUCK_DAYS')) || 7;
    const lost = [], ret = [];
    bd.rows.forEach(b => {
      const tn = String(b[0] || ''), type = String(b[1]), code = Number(b[2]);
      if (!tn) return;
      const row = { tn: tn, type: BOSTA_TYPE_AR[type] || type, state: String(b[3] || ''), customer: String(b[9] || ''), gov: String(b[7] || ''), cod: num_(b[4]) };
      if (ALERT_LOST_CODES.indexOf(code) !== -1) lost.push(row);
      else if ((type === 'Return to Origin' || type === 'Customer Return Pickup') && ALERT_CLOSED_CODES.indexOf(code) === -1) {
        const t0 = b[5] instanceof Date ? b[5].getTime() : 0;
        if (t0 && Date.now() - t0 >= days * DAY) { row.days = Math.floor((Date.now() - t0) / DAY); ret.push(row); }
      }
    });
    out.lost = lost.length; out.ret = ret.length;

    const lostSeen = new Set(JSON.parse(props.getProperty('ALERT_LOST') || '[]'));
    const lostNew = lost.filter(x => !lostSeen.has(x.tn));
    props.setProperty('ALERT_LOST', JSON.stringify(lost.map(x => x.tn)));
    if (lostNew.length && !silent) {
      sections.push(alertTable_('🚨 شحنات بوسطة حطتها ضايعة أو تالفة (' + lostNew.length + ')', ['البوليصة', 'النوع', 'العميل', 'المحافظة', 'المبلغ', ''],
        lostNew.map(x => ['<b>' + x.tn + '</b>', x.type, x.customer, x.gov, x.cod || '—', alertTrack_(x.tn)])));
      wa.push('🚨 ضايعة: ' + lostNew.map(x => x.tn).join('، ') + ' (اطلب تعويض من بوسطة)');
    }

    const retSeen = new Set(JSON.parse(props.getProperty('ALERT_RET') || '[]'));
    const retNew = ret.filter(x => !retSeen.has(x.tn));
    props.setProperty('ALERT_RET', JSON.stringify(ret.map(x => x.tn)));
    if (retNew.length && !silent) {
      retNew.sort((a, b) => b.days - a.days);
      sections.push(alertTable_('↩️ مرتجعات بقالها أكتر من ' + days + ' أيام ولسه ما رجعتش (' + retNew.length + ')', ['البوليصة', 'النوع', 'العميل', 'الحالة', 'بقالها', ''],
        retNew.map(x => ['<b>' + x.tn + '</b>', x.type, x.customer, x.state, '<b style="color:#b91c1c">' + x.days + ' يوم</b>', alertTrack_(x.tn)])));
      wa.push('↩️ مرتجعات متأخرة: ' + retNew.slice(0, 8).map(x => x.tn + ' (' + x.days + 'ي)').join('، ') + (retNew.length > 8 ? '…' : ''));
    }
  } catch (e) { log_('alerts', '', 'بوسطة: ' + (e.message || e)); }

  // ---------- 4) المناديب الخاصين (Couriers.gs): طرود متأخرة عند المندوب ----------
  try {
    const cs = typeof curStateGet_ === 'function' ? curStateGet_() : null;
    if (cs) {
      const late = cs.late || [];
      out.curLate = late.length;
      const seen = new Set(JSON.parse(props.getProperty('ALERT_CUR') || '[]'));
      const fresh = late.filter(x => !seen.has(x.code));
      props.setProperty('ALERT_CUR', JSON.stringify(late.map(x => x.code)));
      if (fresh.length && !silent) {
        sections.push(alertTable_('🛵 طرود متأخرة عند المناديب (' + fresh.length + ')', ['الكود', 'العميل', 'المنطقة', 'المندوب', 'الحالة', 'بقالها'],
          fresh.map(x => ['<b>' + x.code + '</b>', x.name, x.area || x.gov, x.cur, x.st, '<b style="color:#b91c1c">' + x.age + ' يوم</b>'])));
        wa.push('🛵 متأخرة عند المناديب: ' + fresh.slice(0, 8).map(x => x.name + ' (' + x.age + 'ي)').join('، ') + (fresh.length > 8 ? '…' : ''));
      }
      // طرود فيها مشكلة (مااتربطتش بأوردر أو حالتها مش واضحة): السيستم ماكتبش حالتها
      const rv = cs.review || [];
      const rvSeen = new Set(JSON.parse(props.getProperty('ALERT_CURRV') || '[]'));
      const rvNew = rv.filter(x => !rvSeen.has(x.code));
      props.setProperty('ALERT_CURRV', JSON.stringify(rv.map(x => x.code)));
      if (rvNew.length && !silent) {
        sections.push(alertTable_('⚠️ طرود مناديب محتاجة مراجعة (' + rvNew.length + ')', ['الكود', 'العميل', 'الموبايل', 'المندوب', 'الحالة عندهم', 'المشكلة'],
          rvNew.map(x => ['<b>' + x.code + '</b>', x.name, x.phone, x.cur, x.st, '<b style="color:#b45309">' + x.why + '</b>'])));
        wa.push('⚠️ طرود مناديب محتاجة مراجعة: ' + rvNew.slice(0, 8).map(x => x.name + ' (' + x.why + ')').join('، ') + (rvNew.length > 8 ? '…' : ''));
      }
    }
  } catch (e) { log_('alerts', '', 'المناديب: ' + (e.message || e)); }

  // ---------- 5) المرتجعات اليومية (Returns.gs): أول ما يوصل كود المندوب ----------
  try {
    const rt = typeof retTodayMail_ === 'function' ? retTodayMail_(silent) : null;
    if (rt) { sections.push(alertTable_(rt.title, rt.head, rt.rows)); wa.push(rt.wa); }
  } catch (e) { log_('alerts', '', 'المرتجعات: ' + (e.message || e)); }

  // تحويلات بوسطة: بتتحدث مع كل تشييك (Money.gs)
  try { if (typeof cashSync_ === 'function') cashSync_(150000); } catch (e) { log_('alerts', '', 'التحويلات: ' + (e.message || e)); }

  if (sections.length && !silent) {
    const to = alertTo_();
    if (to.length) {
      MailApp.sendEmail({ to: to.join(','), subject: '🔔 تنبيهات Vento · ' + Utilities.formatDate(new Date(), TZ, 'd/M HH:mm'),
        htmlBody: '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:14px">' + sections.join('') +
          '<p style="color:#6b7280;font-size:12px">كل حاجة بتتبعت مرة واحدة بس. اللي اتحل بيطلع من القايمة لوحده.</p></div>', name: 'Vento × Bosta' });
      out.sent = sections.length;
    }
    try { if (wa.length) sendWhatsApp_('🔔 تنبيهات Vento\n\n' + wa.join('\n\n')); } catch (e) {}
    log_('alerts', '', 'اتبعت: ' + wa.join(' | ').slice(0, 400));
  }
  return out;
}

function alertTable_(title, head, rows) {
  const td = 'padding:6px 10px;border-bottom:1px solid #eee';
  return '<h3 style="margin:18px 0 6px">' + title + '</h3><table style="border-collapse:collapse"><tr style="background:#f3f4f6">' +
    head.map(h => '<th style="padding:6px 10px;text-align:right">' + h + '</th>').join('') + '</tr>' +
    rows.map(r => '<tr>' + r.map(c => '<td style="' + td + '">' + c + '</td>').join('') + '</tr>').join('') + '</table>';
}

function alertTrack_(tn) { return '<a href="https://bosta.co/tracking-shipments?shipment-number=' + tn + '">تتبع</a>'; }

function alertsNow() {
  const r = alertsRun(false);
  SpreadsheetApp.getUi().alert(r.sent ? '✅ اتبعت إيميل بالجديد لـ: ' + alertTo_().join('، ') : '👌 مفيش حاجة جديدة من آخر مرة.\n\nالوضع دلوقتي: مخزون ناقص أو خلص ' + r.low + ' · ضايعة ' + r.lost + ' · مرتجعات متأخرة ' + r.ret);
}

// ---------- للتطبيق: التنبيهات اللي التيم يشوفها (كل واحد حسب صلاحيته) ----------
// GET ?api=alerts
function alertsData_(key) {
  // أبلكيشن مراجعة التيم بيستخدم نفس الراوت (?api=alerts&team=1) عشان مانلمسش Code.gs · Team.gs
  if (REQ_P && REQ_P.team && typeof teamData_ === 'function') return teamData_(key, REQ_P);
  // تفاصيل الأوردر في أبلكيشن الشحن: المنتجات اللي في البوليصة (?api=alerts&items=<رقم البوليصة>) · Items.gs
  if (REQ_P && REQ_P.items && typeof itemsData_ === 'function') return itemsData_(key, REQ_P.items);
  const u = userOf_(key);
  if (!u) throw new Error('unauthorized');
  const c = CacheService.getScriptCache(), ck = 'ALERTS_APP';
  let all = null;
  try { const s = c.get(ck); if (s) all = JSON.parse(s); } catch (e) {}
  if (!all) {
    all = { at: new Date().toISOString(), stock: [], lost: [], ret: [], days: Number(getSetting_('RETURN_STUCK_DAYS')) || 7 };
    try {
      stockRead_(stockSS_()).items.forEach(it => {
        if (it.qty <= 0 || (it.min && it.qty < it.min)) all.stock.push({ code: it.code, name: it.name, color: it.color, hex: it.hex, qty: it.qty, min: it.min, brand: it.brand });
      });
      all.stock.sort((a, b) => a.qty - b.qty || String(a.code).localeCompare(String(b.code)));
    } catch (e) { all.stockErr = String(e.message || e); }
    try {
      const bd = loadBData_(), cut = Date.now() - 90 * DAY;
      bd.rows.forEach(b => {
        const tn = String(b[0] || ''), type = String(b[1]), code = Number(b[2]);
        if (!tn) return;
        const t0 = b[5] instanceof Date ? b[5].getTime() : 0;
        const row = { tn: tn, type: BOSTA_TYPE_AR[type] || type, state: String(b[3] || ''), customer: String(b[9] || ''), gov: String(b[7] || ''), cod: num_(b[4]),
          created: t0 ? Utilities.formatDate(new Date(t0), TZ, 'yyyy-MM-dd') : '' };
        if (ALERT_LOST_CODES.indexOf(code) !== -1) { if (t0 >= cut) all.lost.push(row); }
        else if ((type === 'Return to Origin' || type === 'Customer Return Pickup') && ALERT_CLOSED_CODES.indexOf(code) === -1 && t0 && Date.now() - t0 >= all.days * DAY) {
          row.age = Math.floor((Date.now() - t0) / DAY); all.ret.push(row);
        }
      });
      all.ret.sort((a, b) => b.age - a.age);
      all.lost.sort((a, b) => String(b.created).localeCompare(String(a.created)));
    } catch (e) { all.bostaErr = String(e.message || e); }
    try { c.put(ck, JSON.stringify(all), 300); } catch (e) {}
  }
  const r = u.role;
  let cur = null;
  try { const cs = typeof curStateGet_ === 'function' ? curStateGet_() : null; if (cs) cur = { late: cs.late || [], refused: cs.refused || [], review: cs.review || [], days: Number(getSetting_('COURIER_LATE_DAYS')) || 2 }; } catch (e) {}
  return {
    cur: ['admin', 'cs'].indexOf(r) !== -1 && cur ? { late: resFilter_('curlate', cur.late, x => x.code), refused: resFilter_('curref', cur.refused, x => x.code), days: cur.days } : null,
    // طرود المناديب اللي السيستم ماقدرش يربطها بأوردر: للمدير وخدمة العملاء والمخزن (من غير فلوس)
    curReview: ['admin', 'cs', 'wh'].indexOf(r) !== -1 && cur ? cur.review.map(x => ({ code: x.code, name: x.name, phone: x.phone, area: x.area || x.gov, cur: x.cur, st: x.st, acc: x.acc, why: x.why })) : [],
    // طرود المناديب (آخر ٦٠ يوم) عشان تاب الأوردرات يعرض حالتهم ويلاقيهم بالبحث (من غير فلوس)
    parcels: alertsParcels_(),
    at: all.at, days: all.days,
    stock: ['admin', 'wh', 'cs'].indexOf(r) !== -1 ? all.stock : [],
    lost: ['admin', 'cs'].indexOf(r) !== -1 ? resFilter_('lost', all.lost, x => x.tn) : [],
    ret: ['admin', 'cs', 'wh'].indexOf(r) !== -1 ? resFilter_('ret', all.ret, x => x.tn) : [],
    err: [all.stockErr, all.bostaErr].filter(Boolean).join(' · ')
  };
}


// طرود شيت المناديب لتاب الأوردرات: الاسم والموبايل والحالة والمندوب والتواريخ (كاش ٥ دقايق)
function alertsParcels_() {
  const c = CacheService.getScriptCache();
  try { const s = c.get('CUR_PARCELS'); if (s) return JSON.parse(s); } catch (e) {}
  let out = [];
  try {
    const cut = Utilities.formatDate(new Date(Date.now() - 60 * 864e5), TZ, 'yyyy-MM-dd');
    out = curRead_().filter(x => (x.acc || '') >= cut).map(x => ({ code: x.code, name: x.name, phone: x.phone ? '0' + x.phone : '', gov: x.gov, area: x.area,
      st: x.st || 'لسه', kind: x.kind, cur: x.cur, acc: x.acc, dlv: x.dlv, exec: x.exec, label: x.label || '', reason: x.reason || '' }));
  } catch (e) { return []; }
  try { const s = JSON.stringify(out); if (s.length < 95000) c.put('CUR_PARCELS', s, 300); } catch (e) {}
  return out;
}
