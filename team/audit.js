// منطق المراجعة: بياخد بيانات شوبيفاي والشيتات ويطلّع الأخطاء. من غير أي اتصال، عشان نقدر نجربه لوحده.
(function (root) {
  const CAIRO = 2 * 3600e3, DAY = 864e5;
  const norm = s => String(s == null ? '' : s).replace(/[\s\u200f\u200e]+/g, '').toLowerCase();
  const txt = s => String(s == null ? '' : s).trim();
  // الأرقام العربي (٠١٢…) بتتحول لإنجليزي الأول
  const digits = s => String(s == null ? '' : s).replace(/[٠-٩]/g, c => c.charCodeAt(0) - 1632).replace(/[۰-۹]/g, c => c.charCodeAt(0) - 1776);
  const phone = s => { const d = digits(s).replace(/[^\d]/g, ''); return d.length >= 9 ? d.slice(-10) : ''; };
  const money = s => { const n = parseFloat(digits(s).replace(/[^\d.\-]/g, '')); return isFinite(n) ? n : null; };
  // تاريخ القاهرة كنص yyyy-mm-dd
  const cday = t => { const d = new Date(t + CAIRO); return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0'); };
  const parseDate = s => {
    s = txt(s); if (!s) return null;
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);           // 12/5/2026
    if (m) return Date.UTC(+m[3], +m[1] - 1, +m[2]) - CAIRO + 12 * 3600e3;
    const t = Date.parse(s + ' 12:00 UTC'); if (!isNaN(t)) return t - CAIRO;   // December 5, 2026
    const t2 = Date.parse(s); return isNaN(t2) ? null : t2;
  };

  // العميل طالب يستلم يوم معيّن: «الاستلام يوم 29 ديسمبر» / «تستلم يوم 26» / «يوم محدد». بيرجّع آخر اليوم ده، أو Infinity لو اليوم مش مكتوب
  const AR_M = { 'يناير': 1, 'فبراير': 2, 'مارس': 3, 'ابريل': 4, 'أبريل': 4, 'مايو': 5, 'يونيو': 6, 'يوليو': 7, 'اغسطس': 8, 'أغسطس': 8, 'سبتمبر': 9, 'اكتوبر': 10, 'أكتوبر': 10, 'نوفمبر': 11, 'ديسمبر': 12 };
  function wantDay_(st, note, orderAt) {
    const t = digits(note || ''), fixed = /يوم\s*محدد/.test(st || '');
    const m = t.match(/(?:تستلم|يستلم|الاستلام|استلام|التوصيل|توصيل|التسليم|تسليم)[^\n]{0,20}?يوم\s*(\d{1,2})(?:\s*\/\s*(\d{1,2})|\s*(يناير|فبراير|مارس|ابريل|أبريل|مايو|يونيو|يوليو|اغسطس|أغسطس|سبتمبر|اكتوبر|أكتوبر|نوفمبر|ديسمبر))?/);
    if (!m) return fixed ? Infinity : null;
    const base = new Date((orderAt || Date.now()) + CAIRO);
    let y = base.getUTCFullYear(), mo = m[2] ? +m[2] : m[3] ? AR_M[m[3]] : base.getUTCMonth() + 1;
    const d = +m[1];
    if (!m[2] && !m[3] && d < base.getUTCDate()) mo++;              // يوم أصغر من يوم الأوردر = الشهر الجاي
    if (mo < base.getUTCMonth() + 1 - 6) y++;
    return Date.UTC(y, mo - 1, d + 1) - CAIRO;                       // آخر اليوم ده
  }

  const COLS = {
    del: ['حالةالتسليم'], prep: ['حالهتجهيز', 'حالةتجهيز'], st: ['حالهالاوردر', 'حالةالاوردر', 'حالةالأوردر'],
    name: ['اسمالعميل'], phone: ['رقمالموبيل', 'رقمالموبايل'], total: ['اجماليالاوردر', 'إجماليالأوردر', 'اجمالي'],
    link: ['link'], date: ['تاريخعملالاوردر', 'تاريخ'], tn: ['رقمبوليصةبوسطة', 'رقمالبوليصة'], bosta: ['حالةبوسطة'],
    cur: ['المندوب'], curSt: ['حالةالمندوب'], note: ['ملاحظات'], cost: ['تكلفهالاوردر', 'تكلفةالاوردر'], reason: ['سببالرفض']
  };
  const FALLBACK = { note: 0, reason: 3, cost: 11, del: 4, prep: 5, st: 6, name: 7, phone: 9, total: 13, link: 14, date: 17, tn: 19, bosta: 20, cur: 27, curSt: 28 };
  function colMap(head) {
    const h = (head || []).map(norm), out = {};
    Object.keys(COLS).forEach(k => {
      let i = -1;
      for (const want of COLS[k]) { i = h.findIndex(x => x === want); if (i >= 0) break; }
      if (i < 0) for (const want of COLS[k]) { i = h.findIndex(x => x.startsWith(want)); if (i >= 0) break; }
      out[k] = i >= 0 ? i : FALLBACK[k];
    });
    return out;
  }

  function sourceOf(st, hasDraft) {
    if (/منه|منة/.test(st)) return 'menna';
    if (/ياسمين/.test(st)) return 'yasmine';
    if (/واتس/.test(st)) return 'whats';
    if (/ويب|web/i.test(st)) return 'web';
    return hasDraft ? 'social' : 'web';
  }
  const SRC = { web: 'ويب سايت', menna: 'سوشيال منه', yasmine: 'سوشيال ياسمين', whats: 'واتساب', social: 'سوشيال (مين مش مكتوب)' };

  // صفوف شيت شهر → أوردرات منظمة
  function parseSheet(values, label) {
    if (!values || !values.length) return [];
    const c = colMap(values[0]), rows = [];
    for (let i = 1; i < values.length; i++) {
      const r = values[i] || [], g = k => txt(r[c[k]]);
      if (!g('name') && !g('phone') && !g('link')) continue;
      const link = g('link'), ids = [], dids = [];
      for (const m of link.matchAll(/(draft_orders|orders)\/(\d+)/g)) (m[1] === 'orders' ? ids : dids).push(m[2]);
      const del = g('del'), prep = g('prep'), st = g('st'), all = del + ' ' + prep + ' ' + st;
      const tns = (g('tn').match(/\d{6,}/g) || []);
      rows.push({
        sheet: label, row: i + 1, name: g('name').split(/\r?\n/)[0], phone: phone(g('phone')), total: money(g('total')), cost: money(g('cost')), note: g('note'), reason: g('reason'),
        ids, dids, del, prep, st, date: parseDate(g('date')), tns, bosta: g('bosta'), cur: g('cur'), curSt: g('curSt'),
        src: sourceOf(st, dids.length > 0),
        cancelled: /الغاء|إلغاء|الغا|اتلغ/.test(all),
        refused: /رفض/.test(del),
        delivered: /تم\s*الاستلام|اتسلم/.test(del),
        postponed: /مؤجل/.test(del),
        noAnswer: /مغلق|لم\s*يرد|مردش/.test(st),
        partial: /جزء|جزئ/.test(g('reason') + ' ' + g('note') + ' ' + g('curSt')),
        exchange: /استبدال|تبديل|فرق\s*موديل|بدل/.test(g('reason') + ' ' + g('note')),
        office: /مكتب/.test(prep),
        outStock: /out\s*of\s*stock|خلص/i.test(prep),
        confirmed: /تاكيد|تأكيد/.test(st) || /منه|منة|ياسمين/.test(st),   // «واتساب» لوحده مصدر الأوردر مش تأكيد
        when: wantDay_(st, g('note'), parseDate(g('date')))
      });
    }
    return rows;
  }

  // data: { month:'2026-12', now, orders:[], drafts:[], sheets:{cur:[[..]],prev:[[..]],next:[[..]]}, social:[[..]], bosta:[[..]], graceH, shipDays }
  function audit(data) {
    const [y, m] = data.month.split('-').map(Number);
    const start = Date.UTC(y, m - 1, 1) - CAIRO, end = Date.UTC(y, m, 1) - CAIRO, now = data.now || Date.now();
    const graceMs = (data.graceH || 12) * 3600e3, shipMs = (data.shipDays || 2) * DAY;
    const cur = parseSheet(data.sheets.cur, 'cur'), others = [].concat(parseSheet(data.sheets.prev, 'prev'), parseSheet(data.sheets.next, 'next'));
    const every = cur.concat(others);
    const issues = [];
    const add = (sev, cat, o) => issues.push(Object.assign({ sev, cat }, o));
    const who = r => SRC[r.src] || 'ويب سايت';

    const ordById = {}, draftById = {}, draftByOrder = {};
    (data.orders || []).forEach(o => { ordById[o.id] = o; });
    (data.drafts || []).forEach(d => { draftById[d.id] = d; if (d.orderId) draftByOrder[d.orderId] = d; });

    // فهارس الشيتات
    const rowsByOrder = {}, rowsByDraft = {}, rowsByPhone = {}, rowsByTn = {};
    const nk0 = s => String(s || '').toLowerCase().replace(/[^\p{L}\s]/gu, ' ').trim().split(/\s+/).slice(0, 2).join(' ').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي');
    every.forEach(r => {
      // لينك لأوردر عميل تاني (الموبايل والاسم الاتنين مختلفين): مانربطوش بالأوردر ده
      const o = r.ids.map(id => ordById[id]).find(Boolean);
      if (o && r.phone && o.phone && r.phone !== o.phone && nk0(r.name) !== nk0(o.cust)) { r.wrongLink = o; r.ids = r.ids.filter(id => id !== o.id); }
      r.ids.forEach(id => (rowsByOrder[id] = rowsByOrder[id] || []).push(r));
      r.dids.forEach(id => (rowsByDraft[id] = rowsByDraft[id] || []).push(r));
      if (r.phone) (rowsByPhone[r.phone] = rowsByPhone[r.phone] || []).push(r);
      r.tns.forEach(t => (rowsByTn[t] = rowsByTn[t] || []).push(r));
    });
    // نفس لينك الأوردر في صفين لعميلين مختلفين (موبايل واسم مختلفين في الشيت نفسه)
    const otherCust = (a, b) => a.phone && b.phone && a.phone !== b.phone && nk0(a.name) !== nk0(b.name);
    const near = (ph, t) => (rowsByPhone[ph] || []).filter(r => !r.date || !t || Math.abs(r.date - t) < 6 * DAY);
    const nkey = s => String(s || '').toLowerCase().replace(/[^\p{L}\s]/gu, ' ').trim().split(/\s+/).slice(0, 2).join(' ').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي');
    const rowsByName = {};
    every.forEach(r => { const k = nkey(r.name); if (k) (rowsByName[k] = rowsByName[k] || []).push(r); });
    // صف من غير لينك بنفس المبلغ وفي نفس الأيام (لما شوبيفاي مايديناش اسم وموبايل)
    const nearAmount = (amt, t) => amt == null ? [] : every.filter(r => !r.ids.length && !r.dids.length && r.total != null && Math.abs(r.total - amt) <= 1 && r.date && t && Math.abs(r.date - t) < 3 * DAY);
    const nearName = (nm, t) => { const k = nkey(nm); return k && k.length > 3 ? (rowsByName[k] || []).filter(r => !r.date || !t || Math.abs(r.date - t) < 6 * DAY) : []; };
    const sameCust = (ph, nm) => { const r = (ph && rowsByPhone[ph] || [])[0] || (rowsByName[nkey(nm)] || [])[0]; return r ? ' · نفس العميل عنده صف ' + r.row + (r.sheet === 'cur' ? '' : ' في شيت الشهر التاني') + (r.date ? ' يوم ' + cday(r.date).slice(5).split('-').reverse().join('/') : '') + ' (لو ده استبدال أو أوردر جديد لازم يتسجل)' : ''; };
    // تاب «شيت المرتجع»: الاستبدالات والمرتجعات بتتسجل هناك (اسم العميل + الموبايل)
    const retPh = {}, retNm = {};
    (function () {
      const v = data.returns || []; if (!v.length) return;
      const h = v[0].map(norm), iN = h.findIndex(x => x.indexOf('اسمالعميل') === 0), iP = h.findIndex(x => x.indexOf('رقمهاتف') === 0), iT = h.findIndex(x => x.indexOf('نوعالطلب') === 0);
      v.slice(1).forEach((r, k) => { const x = { row: k + 2, name: txt(r[iN]), type: txt(r[iT]) }; const p = phone(r[iP]); if (p) retPh[p] = x; const nk = nkey(r[iN]); if (nk) retNm[nk] = x; });
    })();
    const inReturns = (ph, nm) => (ph && retPh[ph]) || retNm[nkey(nm)] || null;
    const noteOf = r => r.note ? ' · ملاحظة الشيت: ' + r.note.replace(/\s+/g, ' ').slice(0, 90) : '';

    // ١) أوردرات الويب سايت اللي مش في الشيت
    const inMonth = t => t >= start && t < end;
    (data.orders || []).forEach(o => {
      if (!inMonth(o.at) || o.src !== 'web' || o.cancelled) return;
      if (now - o.at < graceMs) return;
      if (rowsByOrder[o.id]) return;
      const byPh = (o.phone ? near(o.phone, o.at) : []).concat(nearName(o.cust, o.at), data.noPII ? nearAmount(o.total, o.at) : []);
      if (byPh.length) {
        const r = byPh[0];
        if (!r.ids.length && !r.dids.length) r.linkedBy = 1;
        if (!r.ids.length && !r.dids.length && !r.wrongLink) add('low', 'data', { who: who(r), row: r.row, sheet: r.sheet, ref: o.name, name: o.cust, phone: o.phone, at: o.at, link: o.url,
          title: 'الأوردر متسجل في الشيت من غير لينك', detail: 'لقيته ' + (data.noPII ? 'بنفس المبلغ والتاريخ' : 'بالموبايل أو الاسم') + ' في صف ' + r.row + ' بس عمود LINK فاضي' });
        return;
      }
      const ctxO = sameCust(o.phone, o.cust);
      add('high', 'missing', { who: 'ويب سايت', ref: o.name, name: o.cust, phone: o.phone, at: o.at, link: o.url, amount: o.total,
        title: 'أوردر على الويب سايت مش في الشيت', detail: (data.noPII ? 'مش لاقي لينكه في الشيت (شوبيفاي مش بيدّي اسم العميل وموبايله على الخطة دي، فبندوّر باللينك بس)' : 'مش لاقيه في الشيت لا باللينك ولا بالموبايل ولا بالاسم') + ctxO });
    });

    // ٢) درافتات السوشيال اللي مش في الشيت
    (data.drafts || []).forEach(d => {
      if (!inMonth(d.at) || now - d.at < graceMs) return;
      if (rowsByDraft[d.id] || (d.orderId && rowsByOrder[d.orderId])) return;
      const byPh = (d.phone ? near(d.phone, d.at) : []).concat(nearName(d.cust, d.at), data.noPII ? nearAmount(d.total, d.at) : []);
      if (byPh.length) {
        const r = byPh[0];
        if (!r.ids.length && !r.dids.length) r.linkedBy = 1;
        if (!r.ids.length && !r.dids.length) add('low', 'data', { who: who(r), row: r.row, sheet: r.sheet, ref: d.name, name: d.cust, phone: d.phone, at: d.at, link: d.url,
          title: 'الدرافت متسجل في الشيت من غير لينك', detail: 'لقيته ' + (data.noPII ? 'بنفس المبلغ والتاريخ' : 'بالموبايل أو الاسم') + ' في صف ' + r.row + ' بس عمود LINK فاضي' });
        return;
      }
      const rt = inReturns(d.phone, d.cust);
      if (rt) return;   // متسجل في «شيت المرتجع» (استبدال)
      const ctxD = sameCust(d.phone, d.cust);
      add('high', 'missing', { who: 'سوشيال', ref: d.name, name: d.cust || (data.noPII ? '' : 'من غير اسم'), phone: d.phone, at: d.at, link: d.url, amount: d.total,
        title: 'درافت سوشيال مش في الشيت', detail: data.noPII ? 'مش لاقي لينك الدرافت ده في الشيت' : d.phone || d.cust ? 'مش لاقيه في الشيت لا باللينك ولا بالموبايل ولا بالاسم' + ctxD : 'الدرافت من غير اسم ولا موبايل على شوبيفاي، فمش عارفين نطابقه' });
    });

    // ٤) شحنات بوسطة اللي مش في أي شيت
    (data.bosta || []).forEach(b => {
      const tn = txt(b[0]), type = txt(b[1]), at = parseDate(b[5]);
      if (!tn || !at || !inMonth(at) || /Customer Return/i.test(type)) return;
      if (rowsByTn[tn]) return;
      const pending = /pickup\s*requested/i.test(txt(b[3]));
      if (/exchange/i.test(type) && inReturns('', b[9])) return;   // الاستبدال متسجل في «شيت المرتجع»
      // لو العميل عنده كذا صف: الأولوية للصف اللي مفيهوش بوليصة، وبعدين الأقرب في التاريخ
      const twin = (rowsByName[nkey(b[9])] || []).filter(r => !r.date || Math.abs(r.date - at) < 8 * DAY)
        .sort((x, y) => (x.tns.length ? 1 : 0) - (y.tns.length ? 1 : 0) || Math.abs((x.date || at) - at) - Math.abs((y.date || at) - at))[0];
      if (twin) {
        // بوليصة مندوب اتطبعت واتمسحت، أو اتشحن ببوليصة تانية: مش غلطة
        if (pending && (twin.cur || twin.curSt || twin.office || twin.tns.length)) return;
        twin.bostaTn = tn;   // الصف ده اتشحن ببوسطة فعلاً حتى لو البوليصة مش مكتوبة
        add(pending ? 'low' : 'mid', 'data', { who: who(twin), row: twin.row, sheet: twin.sheet, ref: tn, name: twin.name, phone: twin.phone, at, link: 'https://business.bosta.co/orders/' + encodeURIComponent(tn),
          title: /exchange/i.test(type) ? 'استبدال على بوسطة مش متسجل في الشيت' : 'رقم البوليصة مش مكتوب في الشيت', detail: 'بوسطة فيها ' + (/exchange/i.test(type) ? 'شحنة استبدال ' : 'شحنة ') + tn + ' (' + txt(b[3]) + ') باسم العميل ده، والصف ' + (twin.tns.length ? 'مكتوب فيه بوليصة تانية' : 'عمود البوليصة فاضي') });
        return;
      }
      add(pending ? 'low' : 'high', 'bosta', { who: 'الشحن', ref: tn, name: txt(b[9]), at, amount: money(b[4]), link: 'https://business.bosta.co/orders/' + encodeURIComponent(tn),
        title: 'شحنة على بوسطة مش متسجلة في الشيت', detail: [type === 'Send' ? 'توصيل' : /exchange/i.test(type) ? 'استبدال' : type, txt(b[3]), b[4] && b[4] !== '0' ? 'تحصيل ' + b[4] : '', pending ? (/exchange/i.test(type) ? 'بوسطة لسه ما استلمتهاش' : 'لو دي بوليصة مندوب اتمسحت من بوسطة سيبها') : ''].filter(Boolean).join(' · ') });
    });

    // ٣) صفوف الشهر نفسه
    const seenOrder = {}, seenTn = {};
    cur.forEach(r => {
      const base = { who: who(r), row: r.row, sheet: 'cur', name: r.name, phone: r.phone, at: r.date };
      const o = r.ids.map(id => ordById[id]).find(Boolean);
      if (!r.wrongLink) r.ids.concat(r.dids).forEach(id => {
        const twin = (rowsByOrder[id] || []).concat(rowsByDraft[id] || []).find(x => x !== r && !x.wrongLink && otherCust(x, r) && (x.sheet !== 'cur' || x.row < r.row));
        if (twin) add('high', 'data', Object.assign({}, base, { ref: (ordById[id] || draftById[id] || {}).name || '', link: (ordById[id] || draftById[id] || {}).url || '', title: 'نفس لينك الأوردر في صفين لعميلين مختلفين', detail: 'صف ' + r.row + ' (' + r.name + ') وصف ' + twin.row + (twin.sheet === 'cur' ? '' : ' في شيت الشهر التاني') + ' (' + twin.name + ') عليهم نفس اللينك. واحد فيهم غلط، والإلغاء أو الشحن ممكن يكون اتعمل على الأوردر الغلط' }));
      });
      if (r.wrongLink) {
        const w = r.wrongLink, real = (data.orders || []).find(x => x.phone === r.phone && x.src === 'web' && Math.abs(x.at - (r.date || x.at)) < 6 * DAY);
        add('high', 'data', { who: who(r), row: r.row, sheet: 'cur', name: r.name, phone: r.phone, at: r.date, ref: w.name, link: w.url,
          title: 'لينك الأوردر في الصف ده لعميل تاني', detail: 'الصف باسم ' + r.name + ' بس اللينك بيفتح أوردر ' + w.name + ' بتاع ' + (w.cust || 'عميل تاني') + (real ? '. أوردرها الحقيقي ' + real.name + (real.cancelled ? ' (ملغي على شوبيفاي)' : ' ولسه شغال على شوبيفاي') : '') });
      }
      const d = r.dids.map(id => draftById[id]).find(Boolean);
      const ref = o ? o.name : d ? d.name : '';
      base.ref = ref; base.link = o ? o.url : d ? d.url : '';
      base.at = (o && o.at) || (d && d.at) || r.date;   // تاريخ الأوردر على شوبيفاي أدق من التاريخ المكتوب في الشيت
      // العمر من آخر تاريخ نعرفه (الشيت أو شوبيفاي)، عشان مانستعجلش على أوردر لسه جديد
      const t0 = Math.max(r.date || 0, (o && o.at) || 0, (d && d.at) || 0), age = t0 ? now - t0 : 0;

      // تكرار
      // صفين لنفس الأوردر عادي لو واحد فيهم اترفض واتشحن تاني؛ بنعلّم بس لو الاتنين شغالين
      const live = !(r.cancelled || r.refused) && !r.wrongLink;
      r.ids.concat(r.dids).forEach(id => { const p = seenOrder[id]; if (p && p.row !== r.row && p.live && live && !p.ex && !(r.partial || r.exchange)) add('mid', 'dup', Object.assign({}, base, { title: 'نفس الأوردر متسجل في صفين', detail: 'متكرر مع صف ' + p.row + ' والاتنين مش ملغيين' })); if (!p || live) seenOrder[id] = { row: r.row, live, ex: r.partial || r.exchange }; });
      r.tns.forEach(t => { if (seenTn[t] && seenTn[t] !== r.row) add('high', 'dup', Object.assign({}, base, { title: 'نفس البوليصة على أوردرين', detail: 'البوليصة ' + t + ' مكتوبة كمان في صف ' + seenTn[t] })); seenTn[t] = seenTn[t] || r.row; });

      // لينك
      if (!r.ids.length && !r.dids.length && !r.linkedBy && !r.wrongLink) add('low', 'data', Object.assign({}, base, { title: 'صف من غير لينك شوبيفاي', detail: 'مش هنعرف نطابقه مع الويب سايت أو الدرافت' }));
      if (!r.st) add('low', 'data', Object.assign({}, base, { title: 'حالة الأوردر فاضية', detail: 'عمود «حاله الاوردر» مش مكتوب فيه اتأكد ولا لأ' }));

      // إلغاء
      if (o) {
        const reship = o.cancelled && r.delivered && (rowsByOrder[o.id] || []).some(x => x !== r && (x.refused || x.cancelled) && !otherCust(x, r));
        if (reship) add('mid', 'cancel', Object.assign({}, base, { title: 'اتشحن تاني واتسلم بس الأوردر ملغي على شوبيفاي', detail: 'أول مرة اترفض واتلغى، واتشحن تاني بنفس الأوردر واتسلم. البيعة دي مش محسوبة في مبيعات شوبيفاي' }));
        else if (o.cancelled && r.delivered) add('high', 'cancel', Object.assign({}, base, { title: 'اتسلم للعميل بس ملغي على شوبيفاي', detail: 'الشيت: ' + (r.del || '—') + ' · شوبيفاي: ملغي. ممكن يكون اتلغى أوردر غلط' }));
        else if (o.cancelled && !r.cancelled && !r.refused && !/رفض/.test(r.reason)) add('high', 'cancel', Object.assign({}, base, { title: 'ملغي على شوبيفاي والشيت مش مكتوب فيه إلغاء', detail: 'الشيت: ' + ([r.del, r.st].filter(Boolean).join(' · ') || 'فاضي') }));
        else if (!o.cancelled && (r.cancelled || r.refused) && !r.delivered) add('mid', 'cancel', Object.assign({}, base, { title: 'ملغي في الشيت ولسه شغال على شوبيفاي', detail: 'لازم يتلغي على الويب سايت كمان عشان المخزون والتقارير' }));
        // بنقارن تمن المنتجات (من غير الشحن، لإن الشحن بيختلف حسب المحافظة). التسليم الجزئي والملغي والمرفوض مش بنقارنهم
        const shopGoods = o.ship != null ? o.total - o.ship : null;
        if (!(r.cancelled || r.refused || r.partial || r.exchange || o.cancelled || inReturns(r.phone, r.name))) {   // الاستبدال المتسجل في «شيت المرتجع» بيغيّر المبلغ
          if (shopGoods != null && r.cost != null) { if (Math.abs(shopGoods - r.cost) > 1) add('mid', 'money', Object.assign({}, base, { title: 'تمن المنتجات في الشيت غير شوبيفاي', detail: 'الشيت ' + r.cost + ' · شوبيفاي ' + Math.round(shopGoods * 100) / 100 + (r.cost < shopGoods ? ' · ممكن يكون فيه منتج ناقص أو خصم' : ' · الشيت أكتر') + noteOf(r), amount: r.cost - shopGoods })); }
          else if (o.total != null && r.total != null && Math.abs(o.total - r.total) > 1) add('mid', 'money', Object.assign({}, base, { title: 'الإجمالي في الشيت غير شوبيفاي', detail: 'الشيت ' + r.total + ' · شوبيفاي ' + o.total + noteOf(r), amount: r.total - o.total }));
        }
      } else if (d && !(r.cancelled || r.refused || r.partial || r.exchange || inReturns(r.phone, r.name)) && d.total != null && r.total != null && Math.abs(d.total - r.total) > 1) {
        add('mid', 'money', Object.assign({}, base, { title: 'الإجمالي في الشيت غير الدرافت', detail: 'الشيت ' + r.total + ' · الدرافت ' + d.total + noteOf(r), amount: r.total - d.total }));
      }

      // اتأكد واتشحن؟
      const shipped = r.tns.length > 0 || !!r.cur || !!r.curSt || !!r.bostaTn || /اوبر|أوبر|uber/i.test(r.note);   // حالة المندوب لوحدها كفاية، و«اتشحن اوبر» في الملاحظات كمان
      const closed = r.cancelled || r.refused || r.noAnswer || r.postponed || (o && o.cancelled);
      const noteCancel = /بيكنسل|كنسل|cancel|عايز(ه|ة)?\s*يلغ|هيلغ/i.test(r.note);
      if (!closed && !shipped && noteCancel) add('mid', 'cancel', Object.assign({}, base, { title: 'الملاحظة بتقول العميل بيكنسل والحالة مش متغيرة', detail: 'لو اتلغى فعلاً اكتب إلغاء في الشيت والغيه على شوبيفاي' + noteOf(r) }));
      else if (!closed && !shipped && r.when && now < r.when) { /* العميل طالب يستلم في ميعاد لسه ماجاش */ }
      else if (!closed && !shipped && r.when && r.when !== Infinity && now - r.when > DAY) add('high', 'ship', Object.assign({}, base, { title: 'ميعاد الاستلام عدّى ومتشحنش', detail: 'العميل كان طالب يستلم يوم ' + cday(r.when - DAY).slice(5).split('-').reverse().join('/') + ' ولسه مفيش بوليصة ولا مندوب' + noteOf(r) }));
      else if (!closed && !shipped && !r.when && age > shipMs) {
        if (r.delivered) add('mid', 'ship', Object.assign({}, base, { title: 'مكتوب اتسلم ومفيش بوليصة ولا مندوب', detail: 'حالة التسليم «' + r.del + '» بس مفيش رقم بوليصة ولا اسم مندوب' }));
        else if (r.office) add('high', 'ship', Object.assign({}, base, { title: 'توصيل مكتب ومش لاقيه في شيت المناديب', detail: 'بقاله ' + Math.floor(age / DAY) + ' يوم ولسه ماتربطش بمندوب' }));
        else if (r.confirmed) add('high', 'ship', Object.assign({}, base, { title: 'متأكد ومتشحنش', detail: 'بقاله ' + Math.floor(age / DAY) + ' يوم ومفيش بوليصة بوسطة ولا مندوب' + (r.outStock ? ' · مكتوب out of stock' : '') + noteOf(r) }));
        else if (!r.st) { /* اتسجلت فوق */ }
        else add('mid', 'ship', Object.assign({}, base, { title: 'لسه ما اتأكدش', detail: 'حالة الأوردر: ' + r.st + ' · بقاله ' + Math.floor(age / DAY) + ' يوم' }));
      }

      // حالة الشحن
      if (r.bosta) {
        if (/^delivered/i.test(r.bosta) && !r.delivered) add('mid', 'status', Object.assign({}, base, { title: 'بوسطة سلّمته والشيت مش مكتوب اتسلم', detail: 'بوسطة: اتسلم · الشيت: ' + (r.del || 'فاضي') }));
        if (/return/i.test(r.bosta) && r.delivered) add('high', 'status', Object.assign({}, base, { title: 'بوسطة رجّعته والشيت مكتوب اتسلم', detail: 'بوسطة: ' + r.bosta + ' · الشيت: ' + r.del }));
      }
      if (r.curSt) {
        if (/تم\s*التسليم|تم\s*التوريد/.test(r.curSt) && !r.delivered && !r.refused) add('mid', 'status', Object.assign({}, base, { title: 'المندوب سلّمه والشيت مش مكتوب اتسلم', detail: (r.cur ? 'المندوب ' + r.cur : 'شيت المناديب') + ': ' + r.curSt + ' · الشيت: ' + (r.del || 'فاضي') }));
        if (/مرتجع|رفض/.test(r.curSt) && r.delivered && !r.partial && !/^delivered/i.test(r.bosta)) add('mid', 'status', Object.assign({}, base, { title: 'المندوب كاتب مرتجع والشيت مكتوب اتسلم', detail: (r.cur ? 'المندوب ' + r.cur : 'شيت المناديب') + ': ' + r.curSt + ' · لو تسليم جزئي اكتب كده في «سبب الرفض»' }));
      }
    });

    // ٥) ملخص لكل مصدر
    const funnel = {};
    const F = k => funnel[k] = funnel[k] || { label: SRC[k] || k, shop: null, sheet: 0, closed: 0, shipped: 0, delivered: 0, returned: 0 };
    cur.forEach(r => {
      if (r.date && !inMonth(r.date)) { /* صف من شهر تاني، بنحسبه برضه لإنه في شيت الشهر */ }
      const f = F(r.src); f.sheet++;
      if (r.cancelled || r.noAnswer) f.closed++;
      if (r.tns.length || r.cur) f.shipped++;
      if (r.delivered) f.delivered++;
      if (r.refused || /return/i.test(r.bosta) || /مرتجع|رفض/.test(r.curSt)) f.returned++;
    });
    const webMonth = (data.orders || []).filter(o => inMonth(o.at) && o.src === 'web');
    F('web').shop = webMonth.length; F('web').shopCancelled = webMonth.filter(o => o.cancelled).length;
    const draftsMonth = (data.drafts || []).filter(d => inMonth(d.at));

    // ٦) السوشيال يوم بيوم
    const days = {};
    const D = k => days[k] = days[k] || { tabY: null, tabM: null, sheetY: 0, sheetM: 0, sheetO: 0, drafts: 0 };
    draftsMonth.forEach(d => D(cday(d.at)).drafts++);
    cur.forEach(r => { if (!r.date || !inMonth(r.date)) return; const x = D(cday(r.date)); if (r.src === 'yasmine') x.sheetY++; else if (r.src === 'menna') x.sheetM++; else if (r.src === 'social' || r.src === 'whats') x.sheetO++; });
    const sv = data.social || [];
    if (sv.length) {
      const h = sv[0].map(norm), iy = h.findIndex(x => /yasmine|ياسمين/.test(x)), im = h.findIndex(x => /menna|منه/.test(x));
      sv.slice(1).forEach(r => {
        const mm = txt(r[0]).match(/^(\d{1,2})\/(\d{1,2})/); if (!mm || +mm[1] !== m) return;
        const k = y + '-' + String(m).padStart(2, '0') + '-' + String(+mm[2]).padStart(2, '0');
        if (cday(now) < k) return;
        const x = D(k); x.tabY = iy >= 0 ? money(r[iy]) : null; x.tabM = im >= 0 ? money(r[im]) : null;
      });
    }
    const dayList = Object.keys(days).sort().map(k => {
      const x = days[k], tab = (x.tabY || 0) + (x.tabM || 0), sheet = x.sheetY + x.sheetM + x.sheetO;
      return Object.assign({ day: k, tab, sheet, off: (x.tabY != null && x.tabY !== x.sheetY) || (x.tabM != null && x.tabM !== x.sheetM) || x.drafts !== sheet }, x);
    });

    const rank = { high: 0, mid: 1, low: 2 };
    issues.sort((a, b) => rank[a.sev] - rank[b.sev] || (b.at || 0) - (a.at || 0));
    return { issues, funnel, days: dayList, counts: { web: webMonth.length, drafts: draftsMonth.length, rows: cur.length }, start, end };
  }

  const api = { audit, parseSheet, colMap, parseDate, phone, cday, SRC };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.TeamAudit = api;
})(this);
