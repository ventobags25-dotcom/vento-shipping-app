// ============================== التنبيهات اللي اتقفلت ==============================
// لما حد من التيم يخلص مشكلة (فرق تحصيل، شحنة ضايعة، مرتجع متأخر، طرد عند المناديب)
// بيدوس «✓ اتقفلت» في التطبيق فتختفي من الكارت.
// كل اللي اتقفل بيتسجل في تابة «التنبيهات المقفولة» (مين قفلها وإمتى).
// لو عايز حاجة ترجع تظهر تاني: امسح الصف بتاعها من التابة.

const RES_TAB = 'التنبيهات المقفولة';
const RES_HEAD = ['النوع', 'الرقم', 'اتقفلت بواسطة', 'إمتى', 'ملاحظة'];
const RES_TYPES = {
  cod: { name: 'فرق تحصيل', roles: ['admin'] },
  lost: { name: 'شحنة ضايعة', roles: ['admin', 'cs'] },
  ret: { name: 'مرتجع متأخر', roles: ['admin', 'cs', 'wh'] },
  curlate: { name: 'طرد متأخر عند المناديب', roles: ['admin', 'cs'] },
  curref: { name: 'طرد اترفض عند المناديب', roles: ['admin', 'cs'] }
};
const RES_CACHE = 'RES_SET';

// كل المقفول: { 'cod:123': 1, ... }
function resAll_() {
  const c = CacheService.getScriptCache();
  try { const v = c.get(RES_CACHE); if (v) return JSON.parse(v); } catch (e) {}
  const m = {};
  const sh = SpreadsheetApp.getActive().getSheetByName(RES_TAB);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      const t = String(r[0]).trim(), id = String(r[1]).trim();
      if (t && id) m[t + ':' + id] = 1;
    });
  }
  try { c.put(RES_CACHE, JSON.stringify(m), 21600); } catch (e) {}
  return m;
}

// بيشيل المقفول من أي ليستة
function resFilter_(type, list, idOf) {
  if (!list || !list.length) return list || [];
  let m;
  try { m = resAll_(); } catch (e) { return list; }
  return list.filter(x => !m[type + ':' + String(idOf(x)).trim()]);
}

// التطبيق: POST ?api=resolve  { key, type, id, note }
function resPost_(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) { return { error: 'bad request' }; }
  setReq_(e, body);
  const u = userOf_(body.key);
  if (!u) return { error: 'unauthorized' };
  const t = RES_TYPES[body.type];
  if (!t) return { error: 'نوع التنبيه مش معروف' };
  if (t.roles.indexOf(u.role) === -1) return { error: 'مش مسموحلك تقفل التنبيه ده' };
  const id = String(body.id || '').trim().slice(0, 60);
  if (!id) return { error: 'الرقم ناقص' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!resAll_()[body.type + ':' + id]) {
      const sh = cashSheet_(RES_TAB, RES_HEAD);
      const at = sh.getLastRow() + 1;
      sh.getRange(at, 1, 1, 2).setNumberFormat('@');
      sh.getRange(at, 1, 1, RES_HEAD.length).setValues([[body.type, id, u.name, new Date(), String(body.note || '').slice(0, 300)]]);
      CacheService.getScriptCache().remove(RES_CACHE);
      audit_(u, 'قفل تنبيه', t.name + ' · ' + id + (body.note ? ' · ' + String(body.note).slice(0, 100) : ''));
    }
  } finally { lock.releaseLock(); }
  return { ok: true };
}
