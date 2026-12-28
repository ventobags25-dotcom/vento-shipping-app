/**
 * Vento — الأوردر اللي رجع من المندوب واتشحن تاني ببوسطة
 * ------------------------------------------------------------------
 * ملف جديد جنب Couriers.gs. بيشتغل لوحده مع مزامنة المناديب (كل ١٠ دقايق).
 *
 * المشكلة: السيستم مش بيلمس صفوف «توصيل مكتب» خالص، فلو الطرد رجع من المندوب
 * واتشحن تاني ببوليصة بوسطة جديدة، البوليصة دي ماكانتش بتتكتب في الشيت.
 *
 * الحل: لكل صف «توصيل مكتب» المندوب كاتب عليه «مرتجع» ومفيش فيه رقم بوليصة:
 *   • ندوّر على بوسطة بنفس الموبايل
 *   • لو لقينا شحنة توصيل واحدة بس، في نفس أيام الأوردر، وبوسطة استلمتها فعلاً (مش لسه مستنية بيك أب)
 *     → نكتب رقم البوليصة في الصف، و«حاله تجهيز الأوردر» تبقى «جاري التحضير» عشان السيستم يكمّل تحديثها زي أي شحنة بوسطة
 *   • لو لقينا أكتر من شحنة أو مش متأكدين → مش بنخمّن: بنكتبها في Log
 */

const RELINK_WINDOW_DAYS = 25;   // الأوردرات اللي عمرها أقل من كده بس
const RELINK_RECHECK_MIN = 60;   // الصف اللي مالقيناش له بوليصة بنرجع ندوّر له كل ساعة

// بوسطة استلمت الشحنة فعلاً (مش بوليصة اتطبعت ولسه مستنية، ولا اتلغت)
function bostaActive_(state) {
  const s = String(state || '').trim();
  return !!s && !/pickup requested|created|cancel|terminat|delet|archiv/i.test(s);
}

function relinkRun_() {
  if (typeof bosta_ !== 'function' || typeof monthFiles_ !== 'function' || typeof loadOrders_ !== 'function') return { skipped: 'missing helpers' };
  const cache = CacheService.getScriptCache();
  const files = monthFiles_().map(f => loadOrders_(SpreadsheetApp.openById(f.getId()))).filter(Boolean);
  const usedTn = {};
  files.forEach(o => o.data.forEach(row => { const t = String(row[o.cols.tn - 1] || '').trim(); if (t) usedTn[t] = true; }));
  const cut = Date.now() - RELINK_WINDOW_DAYS * DAY;
  let linked = 0, checked = 0;
  const todo = [];
  files.forEach(o => {
    const c = o.cols, extra = curExtraCols_(o);
    o.data.forEach((row, r) => {
      if (String(row[c.tn - 1] || '').trim()) return;                       // متربط ببوليصة
      if (!isOffice_(o, row)) return;                                         // الصفوف التانية السيستم بيربطها بالموبايل لوحده
      if (!/مرتجع|رفض/.test(String(row[extra[1] - 1] || ''))) return;       // المندوب مارجّعهوش
      const ods = dates_(row[c.date - 1]);
      if (!ods.length || ods.every(d => d.getTime() < cut)) return;
      const phones = [phone_(row[c.phone - 1]), c.phone2 ? phone_(row[c.phone2 - 1]) : ''].filter(Boolean);
      if (!phones.length) return;
      todo.push({ o: o, r: r, row: row, ods: ods, phones: [...new Set(phones)] });
    });
  });
  todo.forEach(t => {
    const ck = 'RL_' + t.o.name + '_' + (t.r + 2) + '_' + t.phones[0];
    if (cache.get(ck)) return;
    checked++;
    let list = [];
    try {
      t.phones.forEach(p => {
        const j = bosta_('post', '/deliveries/search', { mobilePhones: ['0' + p], limit: 50, page: 1 });
        list = list.concat((j.data && j.data.deliveries) || []);
      });
    } catch (e) { log_('relink', '', t.o.name + ' صف ' + (t.r + 2) + ': ' + (e.message || e)); return; }
    const seen = {};
    const hits = list.filter(d => {
      const tn = String(d.trackingNumber || '');
      if (!tn || seen[tn] || usedTn[tn]) return false;
      seen[tn] = true;
      if (!d.type || d.type.value !== 'Send') return false;
      const created = Number(d.creationTimestamp) || new Date(d.createdAt).getTime();
      return t.ods.some(od => { const g = (created - od.getTime()) / DAY; return g >= -1.5 && g <= 20; });
    });
    const active = hits.filter(d => bostaActive_(d.state && d.state.value));
    if (active.length !== 1) {
      if (active.length > 1) log_('relink', '', t.o.name + ' صف ' + (t.r + 2) + ': فيه ' + active.length + ' شحنات بوسطة بنفس الموبايل، محتاجة مراجعة');
      cache.put(ck, '1', RELINK_RECHECK_MIN * 60);
      return;
    }
    const d = active[0], tn = String(d.trackingNumber), c = t.o.cols;
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return;
    try {
      const sh = t.o.sh, rowN = t.r + 2;
      if (String(sh.getRange(rowN, c.tn).getValue() || '').trim()) return;   // حد كتبها في نفس اللحظة
      sh.getRange(rowN, c.tn).setValue(tn);
      if (c.prep) sh.getRange(rowN, c.prep).setValue(variant_(t.o, c.prep, 'جاري التحضير'));
      usedTn[tn] = true;
      linked++;
      log_('relink', tn, t.o.name + ' صف ' + rowN + ': رجع من المندوب واتشحن ببوسطة، اتربط بالبوليصة');
    } finally { lock.releaseLock(); }
    // نفس تحديث بوسطة العادي: الحالة والمصاريف والمحافظة وفحص التحصيل
    try { if (typeof processDelivery_ === 'function') processDelivery_((typeof getDelivery_ === 'function' && getDelivery_(tn)) || d, 'relink', true); }
    catch (e) { log_('relink', tn, 'التحديث بعد الربط: ' + (e.message || e)); }
  });
  return { rows: todo.length, checked: checked, linked: linked };
}

// للتجربة من المحرر: يشغّل البحث دلوقتي ويقولك النتيجة
function relinkNow() {
  const r = relinkRun_();
  try { SpreadsheetApp.getUi().alert('صفوف توصيل مكتب راجعة من المندوب: ' + (r.rows || 0) + '\nاتدوّر عليها دلوقتي: ' + (r.checked || 0) + '\nاتربطت ببوليصة بوسطة: ' + (r.linked || 0)); } catch (e) {}
  return r;
}
