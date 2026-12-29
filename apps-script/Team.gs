/**
 * Vento — مراجعة شغل التيم (أبلكيشن /team/ للمدير بس)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs وباقي الملفات.
 *
 * الأبلكيشن بيطلب ?api=alerts&team=1&month=2026-12 (نفس راوت التنبيهات، عشان مانلمسش Code.gs).
 * السكربت بيجمع:
 *   - أوردرات الويب سايت والدرافتات من شوبيفاي (بمفتاح أبلكيشن شوبيفاي اللي في Settings)
 *   - تاب Orders من شيت الشهر واللي قبله واللي بعده (الأعمدة اللي المراجعة محتاجاها بس)
 *   - تاب social order من شيت الشهر
 *   - تاب Bosta Data من الشيت ده
 * والحسبة نفسها بتحصل في الأبلكيشن (team/audit.js) عشان تبقى هي هي بتاعة الصفحة اللي راجعناها.
 *
 * محتاج في تاب Settings (السطور بتتضاف لوحدها أول مرة، انت تحط القيم بس):
 *   SHOPIFY_CLIENT_ID      من Dev Dashboard ← الأبلكيشن ← Settings
 *   SHOPIFY_CLIENT_SECRET  من نفس المكان
 */

const TM_SHOP = 'fgcmyd-b6.myshopify.com';
const TM_API_VER = '2025-10';
const TM_COLS = ['ملاحظات', 'سبب الرفض', 'حالة التسليم', 'حاله تجهيز', 'حالة تجهيز', 'حاله الاوردر', 'حالة الاوردر', 'اسم العميل', 'رقم الموبيل', 'رقم الموبايل',
  'تكلفه الاوردر', 'تكلفة الاوردر', 'اجمالي الاوردر', 'إجمالي الأوردر', 'link', 'تاريخ عمل الاوردر', 'رقم بوليصة بوسطة', 'حالة بوسطة', 'المندوب', 'حالة المندوب'];

function tmNorm_(s) { return String(s == null ? '' : s).replace(/[\s\u200f\u200e]+/g, '').toLowerCase(); }

// السطور بتتضاف في Settings لو مش موجودة (فاضية) عشان تحط فيها القيم
function tmEnsureSettings_() {
  const st = SpreadsheetApp.getActive().getSheetByName(CTRL_SETTINGS);
  if (!st) return;
  [['SHOPIFY_CLIENT_ID', '', 'مراجعة التيم: Client ID من Dev Dashboard بتاع شوبيفاي'],
   ['SHOPIFY_CLIENT_SECRET', '', 'مراجعة التيم: Client secret من نفس المكان']
  ].forEach(d => { if (getSetting_(d[0]) === null) st.appendRow(d); });
}

// مفتاح شوبيفاي: بيتجاب بالـ Client ID والـ Secret وبيعيش ٢٤ ساعة، بنحفظه ٥ ساعات
function tmToken_(force) {
  const c = CacheService.getScriptCache();
  if (!force) { const t = c.get('TM_SHOP_TOKEN'); if (t) return t; }
  const id = String(getSetting_('SHOPIFY_CLIENT_ID') || '').trim(), sec = String(getSetting_('SHOPIFY_CLIENT_SECRET') || '').trim();
  if (!id || !sec) { tmEnsureSettings_(); throw new Error('محتاج تحط SHOPIFY_CLIENT_ID و SHOPIFY_CLIENT_SECRET في تاب Settings'); }
  const r = UrlFetchApp.fetch('https://' + TM_SHOP + '/admin/oauth/access_token', {
    method: 'post', contentType: 'application/x-www-form-urlencoded', muteHttpExceptions: true,
    payload: 'grant_type=client_credentials&client_id=' + encodeURIComponent(id) + '&client_secret=' + encodeURIComponent(sec)
  });
  const code = r.getResponseCode();
  let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
  if (code !== 200 || !j.access_token) throw new Error('شوبيفاي رفض المفتاح (' + code + '): اتأكد من الـ Client ID والـ Secret وإن الأبلكيشن متسطّب على المتجر');
  c.put('TM_SHOP_TOKEN', j.access_token, 5 * 3600);
  return j.access_token;
}

function tmGql_(query, vars) {
  for (let attempt = 0; attempt < 2; attempt++) {
    const r = UrlFetchApp.fetch('https://' + TM_SHOP + '/admin/api/' + TM_API_VER + '/graphql.json', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'X-Shopify-Access-Token': tmToken_(attempt > 0) },
      payload: JSON.stringify({ query: query, variables: vars || {} })
    });
    const code = r.getResponseCode();
    if (code === 401 && attempt === 0) continue;          // المفتاح خلص: نجيب واحد جديد
    let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
    if (code !== 200 || !j.data) throw new Error('شوبيفاي (' + code + '): ' + ((j.errors && (j.errors[0] && j.errors[0].message || JSON.stringify(j.errors))) || 'رد غريب'));
    return j.data;
  }
}

function tmAll_(field, query, filter) {
  const q = 'query($after:String){ ' + field + '(first:100, after:$after, sortKey:' + (field === 'orders' ? 'CREATED_AT' : 'ID') + ', query:"' + filter + '") { pageInfo { hasNextPage endCursor } nodes { ' + query + ' } } }';
  let after = null, out = [];
  for (let i = 0; i < 20; i++) {
    const d = tmGql_(q, { after: after })[field];
    out = out.concat(d.nodes);
    if (!d.pageInfo.hasNextPage) break;
    after = d.pageInfo.endCursor;
  }
  return out;
}

// شيت شهر بالاسم "1-12-2026" (زي monthFiles_ بالظبط) لأي شهر
function tmMonthFile_(y, m) {
  const name = '1-' + m + '-' + y, props = PropertiesService.getScriptProperties();
  let id = props.getProperty('FILE_' + name), f = null;
  try { if (id) f = DriveApp.getFileById(id); } catch (e) { f = null; }
  if (!f || f.isTrashed()) {
    f = null;
    const it = DriveApp.getFilesByName(name);
    while (it.hasNext()) { const x = it.next(); if (!x.isTrashed() && x.getMimeType() === MimeType.GOOGLE_SHEETS) { f = x; break; } }
    if (f) props.setProperty('FILE_' + name, f.getId());
  }
  return f;
}

// تاب Orders: الهيدر + الأعمدة اللي المراجعة محتاجاها بس (بنفس أسمائها)
function tmOrdersTab_(ss) {
  const sh = ss.getSheetByName('Orders');
  if (!sh || sh.getLastRow() < 1) return [];
  const v = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 40)).getDisplayValues();
  const want = TM_COLS.map(tmNorm_);
  const keep = [];
  v[0].forEach((h, i) => { const n = tmNorm_(h); if (want.some(w => n === w || n.indexOf(w) === 0)) keep.push(i); });
  return v.filter((r, i) => i === 0 || r.some(x => x !== '')).map(r => keep.map(i => r[i]));
}

function teamData_(key, p) {
  const u = userOf_(key);
  if (!u || (u.role !== 'admin' && u.role !== 'viewer')) throw new Error('unauthorized');   // المدير، أو صلاحية «مراجعة» (قراية بس)
  const now = new Date(), cur = Utilities.formatDate(now, TZ, 'yyyy-MM');
  const month = /^\d{4}-\d{2}$/.test(String(p.month || '')) ? String(p.month) : cur;
  const y = +month.slice(0, 4), m = +month.slice(5, 7);
  const ck = 'TM_' + month, c = CacheService.getScriptCache();
  if (!p.fresh) { try { const s = c.get(ck); if (s) return JSON.parse(s); } catch (e) {} }

  const out = { month: month, at: now.toISOString(), errs: [] };
  const step = (k, fn) => { try { out[k] = fn(); } catch (e) { out[k] = null; out.errs.push(k + ': ' + (e.message || e)); } };

  const f0 = tmMonthFile_(y, m), fp = tmMonthFile_(m === 1 ? y - 1 : y, m === 1 ? 12 : m - 1), fn = tmMonthFile_(m === 12 ? y + 1 : y, m === 12 ? 1 : m + 1);
  if (!f0) throw new Error('مش لاقي شيت الشهر ' + '1-' + m + '-' + y + ' في الدرايف');
  const ss0 = SpreadsheetApp.openById(f0.getId());
  out.sheetUrl = ss0.getUrl();
  step('cur', () => tmOrdersTab_(ss0));
  step('prev', () => fp ? tmOrdersTab_(SpreadsheetApp.openById(fp.getId())) : []);
  step('next', () => fn ? tmOrdersTab_(SpreadsheetApp.openById(fn.getId())) : []);
  // تاب الاستبدال والمرتجع (الاستبدالات بتتسجل هنا مش في Orders)
  step('returns', () => { const sh = ss0.getSheets().find(x => x.getName().trim() === 'شيت المرتجع'); return sh && sh.getLastRow() > 0 ? sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 16)).getDisplayValues().filter(r => r.some(x => x !== '')) : []; });
  step('social', () => { const sh = ss0.getSheetByName('social order'); return sh ? sh.getRange('A1:E40').getDisplayValues() : []; });
  step('bosta', () => {
    const sh = SpreadsheetApp.getActive().getSheetByName('Bosta Data');
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getDisplayValues();
  });

  // شوبيفاي: من ٢٠ يوم قبل الشهر لحد ٥ أيام بعده (تاريخ بس، شوبيفاي مش بيقبل الساعة في البحث)
  const day = d => Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
  const from = new Date(Date.UTC(y, m - 1, 1) - 20 * 864e5), to = new Date(Math.min(Date.UTC(y, m, 1) + 5 * 864e5, now.getTime() + 864e5));
  // current…: المبلغ بعد تعديل الأوردر على الموقع (شيل منتج أو تغيير الكمية)، مش المبلغ اللي العميل طلب بيه أول مرة
  // اسم العميل وموبايله (بيانات عملاء محمية) محتاجين خطة Grow أو أعلى. لو شوبيفاي رفضهم بنكمّل من غيرهم
  const PII_O = ' shippingAddress { name phone } customer { displayName }', PII_D = ' shippingAddress { name phone } customer { displayName defaultPhoneNumber { phoneNumber } }';
  const base_O = 'legacyResourceId name createdAt sourceName cancelledAt totalPriceSet { shopMoney { amount } } totalShippingPriceSet { shopMoney { amount } } currentTotalPriceSet { shopMoney { amount } } currentShippingPriceSet { shopMoney { amount } }';
  const base_D = 'legacyResourceId name status createdAt totalPriceSet { shopMoney { amount } } order { legacyResourceId }';
  const fO = 'created_at:>=' + day(from) + ' created_at:<' + day(to), fD = 'created_at:>=' + day(from);
  const withPii = (fields, pii, filter, kind) => {
    try { return tmAll_(kind, fields + pii, filter); }
    catch (e) { if (!/protected|not approved|access/i.test(e.message || '')) throw e; out.noPII = true; return tmAll_(kind, fields, filter); }
  };
  step('orders', () => withPii(base_O, PII_O, fO, 'orders'));
  step('drafts', () => withPii(base_D, PII_D, fD, 'draftOrders'));

  try { auditOnce_(u, 'فتح مراجعة التيم', month, 30); } catch (e) {}
  const s = JSON.stringify(out);
  if (!out.errs.length && s.length < 95000) { try { c.put(ck, s, 300); } catch (e) {} }
  return out;
}
