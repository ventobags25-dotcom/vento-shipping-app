/**
 * Vento — المنتجات اللي في كل أوردر (لتفاصيل الأوردر في أبلكيشن الشحن)
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs وباقي الملفات. محتاج Team.gs (مفتاح شوبيفاي) يكون موجود.
 *
 * الأبلكيشن بيطلب ?api=alerts&items=<رقم البوليصة> (نفس راوت التنبيهات، عشان مانلمسش Code.gs).
 * السكربت بيدوّر على البوليصة في تاب Orders بتاع الشهر ده واللي قبله، ياخد لينك الأوردر،
 * ويجيب من شوبيفاي كل منتج: الاسم واللون والكود (SKU) والكمية والسعر.
 * لو مالقاش لينك، بيرجّع وصف الشحنة المكتوب على البوليصة في بوسطة.
 */

function itemsData_(key, tn) {
  const u = userOf_(key);
  if (!u) throw new Error('unauthorized');
  tn = String(tn || '').replace(/[^\d]/g, '');
  if (tn.length < 6) throw new Error('رقم البوليصة مش مظبوط');
  const money = u.role === 'admin' || u.role === 'cs';     // المخزن بيشوف المنتجات من غير أسعار
  const c = CacheService.getScriptCache(), ck = 'ITEMS_' + tn;
  let out = null;
  try { const s = c.get(ck); if (s) out = JSON.parse(s); } catch (e) {}
  if (!out) {
    out = { tn: tn, items: [], source: '' };
    const hit = itemsFindRow_(tn);
    if (hit) { out.row = hit.row; out.sheet = hit.sheet; out.order = hit.ids[0] || ''; out.draft = hit.dids[0] || ''; }
    try {
      if (hit && (hit.ids.length || hit.dids.length)) {
        const isDraft = !hit.ids.length, id = isDraft ? hit.dids[0] : hit.ids[0];
        const q = isDraft
          ? 'query($id:ID!){ o: draftOrder(id:$id){ name totalPriceSet{shopMoney{amount}} totalShippingPriceSet{shopMoney{amount}} lineItems(first:30){ nodes { title variantTitle sku quantity originalUnitPriceSet{shopMoney{amount}} discountedTotalSet{shopMoney{amount}} } } } }'
          : 'query($id:ID!){ o: order(id:$id){ name cancelledAt totalPriceSet{shopMoney{amount}} totalShippingPriceSet{shopMoney{amount}} lineItems(first:30){ nodes { title variantTitle sku quantity originalUnitPriceSet{shopMoney{amount}} discountedTotalSet{shopMoney{amount}} } } } }';
        const d = tmGql_(q, { id: 'gid://shopify/' + (isDraft ? 'DraftOrder/' : 'Order/') + id }).o;
        if (d) {
          out.source = isDraft ? 'draft' : 'order';
          out.name = d.name; out.cancelled = !!d.cancelledAt;
          out.total = +d.totalPriceSet.shopMoney.amount;
          out.ship = d.totalShippingPriceSet ? +d.totalShippingPriceSet.shopMoney.amount : null;
          out.items = d.lineItems.nodes.map(x => ({
            name: x.title, color: x.variantTitle && x.variantTitle !== 'Default Title' ? x.variantTitle : '', sku: x.sku || '', qty: x.quantity,
            price: +x.originalUnitPriceSet.shopMoney.amount, total: +x.discountedTotalSet.shopMoney.amount
          }));
        }
      }
    } catch (e) { out.err = String(e.message || e); }
    if (!out.items.length) {
      // مفيش لينك أو شوبيفاي ماردّش: وصف الشحنة من بوسطة
      try {
        const dl = getDelivery_(tn);
        const desc = dl && dl.specs && dl.specs.packageDetails ? dl.specs.packageDetails : null;
        if (desc) { out.source = 'bosta'; out.desc = String(desc.description || '').trim(); out.count = desc.itemsCount || ''; out.cod = dl.cod; }
      } catch (e) {}
    }
    try { c.put(ck, JSON.stringify(out), 600); } catch (e) {}
  }
  if (!money) { out = JSON.parse(JSON.stringify(out)); delete out.total; delete out.ship; delete out.cod; out.items.forEach(x => { delete x.price; delete x.total; }); }
  return out;
}

// البوليصة في عمود «رقم بوليصة بوسطة» بتاع الشهر ده أو اللي قبله
function itemsFindRow_(tn) {
  const files = monthFiles_();
  for (const f of files) {
    const ss = SpreadsheetApp.openById(f.getId()), sh = ss.getSheetByName('Orders');
    if (!sh) continue;
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => String(h).replace(/\s+/g, '').toLowerCase());
    // بندوّر في عمود البوليصة بس، عشان الرقم مايتلخبطش مع موبايل
    const ti = head.findIndex(h => h.indexOf('رقمبوليصة') === 0);
    const rng = ti >= 0 ? sh.getRange(1, ti + 1, sh.getLastRow(), 1) : sh.getDataRange();
    const cell = rng.createTextFinder(tn).matchEntireCell(false).findNext();
    if (!cell) continue;
    const li = head.findIndex(h => h === 'link');
    if (li < 0) return { row: cell.getRow(), sheet: ss.getName(), ids: [], dids: [] };
    const link = String(sh.getRange(cell.getRow(), li + 1).getDisplayValue() || '');
    const ids = [], dids = [];
    (link.match(/(draft_orders|orders)\/(\d+)/g) || []).forEach(m => { const p = m.split('/'); (p[0] === 'orders' ? ids : dids).push(p[1]); });
    return { row: cell.getRow(), sheet: ss.getName(), ids: ids, dids: dids };
  }
  return null;
}
