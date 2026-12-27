/**
 * Vento — الدخول باسم المستخدم والباسورد + سجل النشاط
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs في نفس مشروع Apps Script.
 *
 * تاب "المستخدمين":
 *   A الاسم | B الصلاحية | C الكود القديم | D مفعّل | E اسم المستخدم | F باسورد جديد | G (مخفي) بصمة الباسورد
 *   H الإيميل (للمدير: كود التحقق بخطوتين بيوصل عليه. لو فاضي بيوصل على إيميل صاحب الشيت)
 *
 *   • المدير يكتب اسم المستخدم في E والباسورد في F.
 *   • أول ما الشخص يدخل (أو من القائمة 🔐) الباسورد بيتحول لبصمة متشفّرة في G وخانة F بتتمسح.
 *   • نسي الباسورد؟ اكتب باسورد جديد في F → كل الأجهزة اللي داخلة بالقديم بتخرج.
 *   • "لا" في عمود مفعّل → الحساب يتقفل ويخرج من التطبيق فوراً.
 *
 * تاب "سجل النشاط": كل دخول، محاولة غلط، حركة مخزن، إضافة كود، وفتح كروت الفلوس.
 * محمي: محدش يقدر يعدّل فيه غير صاحب الشيت.
 */

const AUDIT_TAB = 'سجل النشاط';
const AUDIT_HEAD = ['الوقت', 'الاسم', 'اسم المستخدم', 'الصلاحية', 'العملية', 'التفاصيل', 'الجهاز'];
const SESSION_DAYS = 30;
const MAX_FAILS = 5, LOCK_MIN = 15;
const LEGACY_DAYS = 7;   // الكود القديم يفضل شغال الأيام دي من أول ما تجهّز الدخول بالباسورد
const U_COLS = 8;
const OTP_MIN = 10, OTP_TRIES = 5, TRUST_DAYS = 60;   // التحقق بخطوتين للمدير
const PW_ITER = 2000;                                 // تشفير الباسورد (نسخة ٢)

// الجهاز اللي بيكلم السيستم دلوقتي (التطبيق بيبعته مع كل طلب)
let REQ_DEV = '';
let REQ_P = {};          // باراميترات الطلب (Team.gs بيستخدمها)
let REQ_POST = false;   // الطلب بيكتب حاجة؟
function setReq_(e, body) {
  const p = (e && e.parameter) || {};
  REQ_P = p;
  REQ_POST = body != null;   // طلب بيكتب حاجة (POST)
  REQ_DEV = String((body && body.dev) || p.dev || '').slice(0, 80);
}

// ---------- أدوات ----------
function sha_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8));
}
function pwHash_(salt, pw) {   // النسخة القديمة (salt:hash) — بتتقري بس عشان تتحول للجديدة
  let h = salt + '|' + pw;
  for (let i = 0; i < 300; i++) h = sha_(h + '|' + salt);
  return h;
}
// النسخة الجديدة: PBKDF2-HMAC-SHA256 بآلاف اللفات (أبطأ بكتير على اللي بيجرّب باسوردات)
function pwHash2_(salt, pw, iter) {
  const key = Utilities.newBlob(String(pw)).getBytes();
  let u = Utilities.computeHmacSha256Signature(Utilities.newBlob(salt + '\u0000\u0000\u0000\u0001').getBytes(), key);
  const t = u.slice();
  for (let i = 1; i < iter; i++) { u = Utilities.computeHmacSha256Signature(u, key); for (let j = 0; j < t.length; j++) t[j] ^= u[j]; }
  return Utilities.base64Encode(t);
}
function pwMake_(pw) { const salt = Utilities.getUuid().replace(/-/g, ''); return 'v2$' + PW_ITER + '$' + salt + '$' + pwHash2_(salt, pw, PW_ITER); }
function pwCheck_(stored, pw) {
  stored = String(stored || '');
  if (stored.indexOf('v2$') === 0) { const p = stored.split('$'); return p.length === 4 && pwHash2_(p[2], pw, Number(p[1])) === p[3]; }
  const parts = stored.split(':');
  return parts.length === 2 && pwHash_(parts[0], pw) === parts[1];
}
function maskEmail_(e) { e = String(e || ''); const i = e.indexOf('@'); return i > 1 ? e[0] + '***' + e.slice(i - 1) : e; }
function uname_(s) { return String(s || '').trim().toLowerCase(); }

// صلاحية «مراجعة»: يشوف أبلكيشن مراجعة التيم بس (قراية)، وأي حاجة تانية بترفضه
const EXTRA_ROLES = { 'مراجعة': 'viewer' };
function roleOf_(ar) { ar = String(ar || '').trim(); return ROLES[ar] || EXTRA_ROLES[ar] || ''; }
function viewerOk_() { return !REQ_POST && !!(REQ_P && REQ_P.api === 'alerts' && REQ_P.team && !REQ_P.items); }   // قراية بيانات المراجعة بس
function gate_(u) { return u && u.role === 'viewer' && !viewerOk_() ? null : u; }

function usersSheet_() { return SpreadsheetApp.getActive().getSheetByName(USERS_TAB); }
function usersRows_() {
  const sh = usersSheet_();
  if (!sh || sh.getLastRow() < 2) return [];
  const nc = Math.min(U_COLS, sh.getMaxColumns());
  return sh.getRange(2, 1, sh.getLastRow() - 1, nc).getValues().map((r, i) => ({
    row: i + 2, name: String(r[0]).trim(), roleAr: String(r[1]).trim(), role: roleOf_(r[1]),
    code: String(r[2]).trim(), active: String(r[3]).trim() !== 'لا', uname: uname_(r[4]), newPw: String(r[5] || ''), hash: String(r[6] || ''), email: String(r[7] || '').trim()
  }));
}

// أي باسورد مكتوب في F بيتحول لبصمة في G وF بتتمسح
function hashPending_() {
  const sh = usersSheet_();
  if (!sh) return 0;
  let n = 0;
  usersRows_().forEach(u => {
    if (!u.newPw) return;
    sh.getRange(u.row, 6, 1, 2).setValues([['', pwMake_(u.newPw)]]);
    n++;
  });
  return n;
}

// ---------- مهلة الكود القديم ----------
function legacyUntil_() {
  const v = Number(PropertiesService.getScriptProperties().getProperty('LEGACY_UNTIL'));
  return v || 0;   // صفر = لسه ما اتجهزش الدخول بالباسورد → الكود القديم شغال
}
// الكود القديم شغال بس لو فيه ميعاد متحدد ولسه ماجاش. لو الميعاد اتمسح لأي سبب يبقى مقفول (مش مفتوح)
function legacyOk_() { const t = legacyUntil_(); return !!t && Date.now() < t; }

// ---------- الجلسات ----------
function sessKey_(token) { return 'S_' + sha_(token).slice(0, 40); }

function sessionUser_(token) {
  const raw = PropertiesService.getScriptProperties().getProperty(sessKey_(token));
  if (!raw) return null;
  const s = JSON.parse(raw);
  if (Date.now() > s.exp) { PropertiesService.getScriptProperties().deleteProperty(sessKey_(token)); return null; }
  const u = usersRows_().find(x => x.uname === s.u);
  // الحساب اتقفل، أو الصلاحية اتشالت، أو الباسورد اتغيّر → الجلسة تقف
  if (!u || !u.active || !u.role || sha_(u.hash).slice(0, 10) !== s.h) return null;
  return gate_({ name: u.name || u.uname, role: u.role, uname: u.uname });
}

function cleanSessions_() {
  const p = PropertiesService.getScriptProperties(), all = p.getProperties(), now = Date.now();
  Object.keys(all).forEach(k => {
    if (k.indexOf('S_') !== 0 && k.indexOf('TR_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < now) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); }
  });
}

// ---------- مين بيكلمنا ----------
// token (t.…) = دخول بالباسورد. غير كده = الكود القديم (شغال لحد ما المهلة تخلص)
function userOf_(key) {
  key = String(key || '').trim();
  if (!key) return null;
  if (key.indexOf('t.') === 0) return sessionUser_(key);
  if (!legacyOk_()) return null;
  let u = null;
  if (key === String(getSetting_('DASHBOARD_KEY'))) u = { name: 'المدير', role: 'admin', uname: '(الكود القديم)' };
  else {
    const r = usersRows_().find(x => x.code && x.code === key && x.active && x.role);
    if (r && r.role !== 'viewer') u = { name: r.name, role: r.role, uname: '(الكود القديم)' };
  }
  if (u) auditOnce_(u, 'دخول بالكود القديم', 'لسه مش داخل باسم المستخدم والباسورد', 360);
  return u;
}

// ---------- الدخول والخروج ----------
function login_(body) {
  const un = uname_(body.u), pw = String(body.p || '');
  if (!un || !pw) return { error: 'اكتب اسم المستخدم والباسورد' };
  const cache = CacheService.getScriptCache(), lk = 'LK_' + sha_(un).slice(0, 20);
  const fails = Number(cache.get(lk)) || 0;
  if (fails >= MAX_FAILS) return { error: 'الحساب ده مقفول ' + LOCK_MIN + ' دقيقة بسبب محاولات غلط كتير' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let u;
  try { hashPending_(); u = usersRows_().find(x => x.uname === un); }
  finally { lock.releaseLock(); }

  let ok = false;
  if (u && u.hash && u.active && u.role) ok = pwCheck_(u.hash, pw);
  if (!ok) {
    const n = fails + 1;
    cache.put(lk, String(n), LOCK_MIN * 60);
    const who = u ? { name: u.name, role: u.role, uname: un } : { name: '?', role: '', uname: un };
    const why = !u ? 'اسم مستخدم مش موجود' : !u.active ? 'الحساب مقفول (مفعّل = لا)' : !u.hash ? 'لسه ما اتعملوش باسورد' : 'باسورد غلط';
    audit_(who, 'محاولة دخول غلط', why + ' · محاولة ' + n + ' من ' + MAX_FAILS);
    if (n === MAX_FAILS) {
      audit_(who, 'الحساب اتقفل', LOCK_MIN + ' دقيقة بعد ' + MAX_FAILS + ' محاولات غلط');
      notifyOwner_('🔒 Vento: محاولات دخول غلط', 'الحساب "' + un + '" اتقفل ' + LOCK_MIN + ' دقيقة بعد ' + MAX_FAILS + ' محاولات دخول غلط.\nالجهاز: ' + (REQ_DEV || 'مش معروف') + '\n\nلو مش إنت أو حد من التيم، غيّر الباسورد من تاب "المستخدمين".');
    }
    return { error: 'اسم المستخدم أو الباسورد غلط' };   // نفس الرسالة دايماً عشان محدش يعرف الاسم موجود ولا لأ
  }

  cache.remove(lk);
  // الباسورد القديم بيتحول للتشفير الجديد أول ما صاحبه يدخل، وجلساته المفتوحة تفضل شغالة
  if (u.hash.indexOf('v2$') !== 0) { try { u.hash = pwUpgrade_(u, pw); } catch (e) { log_('auth', '', 'تحويل التشفير: ' + (e.message || e)); } }

  // المدير من جهاز جديد: كود على الإيميل الأول
  let trustOut = '';
  if (u.role === 'admin') {
    const tr = String(body.trust || '');
    const props = PropertiesService.getScriptProperties();
    let trusted = false;
    if (tr.length > 20) { try { const t = JSON.parse(props.getProperty('TR_' + sha_(tr).slice(0, 40)) || 'null'); trusted = !!t && t.u === un && t.exp > Date.now(); } catch (e) {} }
    if (!trusted) {
      const ok2 = otpStep_(u, un, String(body.code || '').replace(/\D/g, ''));
      if (ok2 !== true) return ok2;
      trustOut = 'tr.' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
      props.setProperty('TR_' + sha_(trustOut).slice(0, 40), JSON.stringify({ u: un, exp: Date.now() + TRUST_DAYS * DAY, dev: REQ_DEV }));
      audit_({ name: u.name, role: u.role, uname: un }, 'جهاز جديد اتأكد', 'بالكود اللي على الإيميل · يفضل موثوق ' + TRUST_DAYS + ' يوم');
    }
  }
  const token = 't.' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty(sessKey_(token), JSON.stringify({
    u: un, h: sha_(u.hash).slice(0, 10), exp: Date.now() + SESSION_DAYS * DAY, dev: REQ_DEV, at: Date.now()
  }));
  try { cleanSessions_(); } catch (e) {}
  const user = { name: u.name || un, role: u.role, uname: un };
  audit_(user, 'دخول', 'دخل باسم المستخدم والباسورد');
  return trustOut ? { ok: true, token: token, user: user, trust: trustOut } : { ok: true, token: token, user: user };
}

// خطوة الكود: لو مفيش كود بنبعت واحد، لو فيه بنتأكد منه. بيرجّع true لو الكود صح
function otpStep_(u, un, code) {
  const c = CacheService.getScriptCache(), k = 'OTP_' + sha_(un).slice(0, 20);
  let st = null; try { st = JSON.parse(c.get(k) || 'null'); } catch (e) {}
  const who = { name: u.name, role: u.role, uname: un };
  if (code && st) {
    if (code === st.code) { c.remove(k); return true; }
    st.tries = (st.tries || 0) + 1;
    audit_(who, 'كود تحقق غلط', 'محاولة ' + st.tries + ' من ' + OTP_TRIES);
    if (st.tries >= OTP_TRIES) { c.remove(k); notifyOwner_('⚠️ Vento: كود تحقق غلط كتير', 'حساب المدير "' + un + '" اتكتب له كود تحقق غلط ' + OTP_TRIES + ' مرات.\nالجهاز: ' + (REQ_DEV || 'مش معروف') + '\nلو مش انت، غيّر الباسورد بتاعه فوراً.'); return { error: 'الكود غلط كذا مرة. ادخل تاني عشان يتبعتلك كود جديد', need2fa: false }; }
    c.put(k, JSON.stringify(st), OTP_MIN * 60);
    return { error: 'الكود غلط', need2fa: true };
  }
  const to = u.email && /@/.test(u.email) ? u.email : ownerEmail_();
  if (!to) return { error: 'مش لاقي إيميل يتبعتله الكود. اكتب إيميل المدير في تاب المستخدمين عمود H' };
  const nc = String(Math.floor(100000 + Math.random() * 900000));
  c.put(k, JSON.stringify({ code: nc, tries: 0 }), OTP_MIN * 60);
  try { MailApp.sendEmail(to, 'Vento: كود الدخول ' + nc, 'كود الدخول لحساب "' + un + '": ' + nc + '\nالكود شغال ' + OTP_MIN + ' دقايق.\nالجهاز: ' + (REQ_DEV || 'مش معروف') + '\n\nلو مش انت اللي بتحاول تدخل، متكتبش الكود لحد، وغيّر الباسورد.'); }
  catch (e) { log_('auth', '', 'إيميل الكود: ' + (e.message || e)); return { error: 'مقدرناش نبعت الكود على الإيميل، جرّب كمان شوية' }; }
  audit_(who, 'اتبعت كود تحقق', 'على ' + maskEmail_(to));
  return { need2fa: true, to: maskEmail_(to), msg: 'بعتنا كود من ٦ أرقام على ' + maskEmail_(to) };
}

// يحوّل بصمة الباسورد القديمة للجديدة، ويحدّث الجلسات المفتوحة بتاعة نفس الشخص عشان ماتخرجش
function pwUpgrade_(u, pw) {
  const nh = pwMake_(pw), oldH = sha_(u.hash).slice(0, 10), newH = sha_(nh).slice(0, 10);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = usersSheet_();
    if (String(sh.getRange(u.row, 7).getValue()) !== u.hash) return u.hash;   // حد غيّره في نفس اللحظة
    sh.getRange(u.row, 7).setValue(nh);
    const p = PropertiesService.getScriptProperties(), all = p.getProperties();
    Object.keys(all).forEach(k => { if (k.indexOf('S_') !== 0) return; try { const x = JSON.parse(all[k]); if (x.u === u.uname && x.h === oldH) { x.h = newH; p.setProperty(k, JSON.stringify(x)); } } catch (e) {} });
  } finally { lock.releaseLock(); }
  return nh;
}

function logout_(body) {
  const key = String(body.key || '');
  if (key.indexOf('t.') !== 0) return { ok: true };
  const u = sessionUser_(key);
  PropertiesService.getScriptProperties().deleteProperty(sessKey_(key));
  if (u) audit_(u, 'خروج', '');
  return { ok: true };
}

// ---------- سجل النشاط ----------
function auditSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(AUDIT_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(AUDIT_TAB);
  sh.getRange(1, 1, 1, AUDIT_HEAD.length).setValues([AUDIT_HEAD]).setFontWeight('bold').setBackground('#111827').setFontColor('#fff');
  sh.setFrozenRows(1); sh.setRightToLeft(true);
  [150, 130, 120, 90, 150, 360, 200].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  protectOwnerOnly_(sh, 'سجل النشاط: صاحب الشيت بس');
  return sh;
}

// بيحمي التاب بحيث صاحب الشيت بس اللي يعدّل. لو جوجل رفض، الشغل يكمل عادي والسبب يتكتب في Log
function protectOwnerOnly_(sh, desc) {
  try {
    if (sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) return true;
    const p = sh.protect().setDescription(desc);
    let me = '';
    try { me = Session.getEffectiveUser().getEmail(); } catch (e) {}
    const others = p.getEditors().filter(x => x.getEmail() && x.getEmail() !== me);
    if (others.length) p.removeEditors(others);
    try { if (p.canDomainEdit()) p.setDomainEdit(false); } catch (e) {}
    return true;
  } catch (e) {
    log_('auth', '', 'حماية تاب ' + sh.getName() + ': ' + (e.message || e));
    return false;
  }
}

function audit_(u, action, details) {
  try {
    const sh = auditSheet_();
    const roleAr = Object.keys(ROLES).find(k => ROLES[k] === (u && u.role)) || Object.keys(EXTRA_ROLES).find(k => EXTRA_ROLES[k] === (u && u.role)) || '';
    sh.appendRow([new Date(), (u && u.name) || '', (u && u.uname) || '', roleAr, action, String(details || '').slice(0, 500), REQ_DEV]);
  } catch (e) { log_('audit', '', String(e.message || e)); }
}

// نفس العملية لنفس الشخص ما تتكتبش أكتر من مرة كل كام دقيقة (فتح التطبيق بيحصل كل ٢٠ ثانية)
function auditOnce_(u, action, details, minutes) {
  try {
    const c = CacheService.getScriptCache(), k = 'AU_' + sha_(u.name + '|' + u.uname + '|' + action).slice(0, 24);
    if (c.get(k)) return;
    c.put(k, '1', (minutes || 30) * 60);
    audit_(u, action, details);
  } catch (e) {}
}

// آخر ٢٠٠ سطر من السجل (للمدير بس في التطبيق)
function auditData_(key) {
  const u = userOf_(key);
  if (!u || u.role !== 'admin') throw new Error('unauthorized');
  const sh = auditSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return { list: [] };
  const take = Math.min(n, 200);
  const rows = sh.getRange(sh.getLastRow() - take + 1, 1, take, AUDIT_HEAD.length).getValues().reverse();
  return { list: rows.map(r => ({ at: r[0] instanceof Date ? r[0].toISOString() : '', name: r[1], uname: r[2], role: r[3], action: r[4], details: r[5], dev: r[6] })) };
}

// إيميل صاحب الشيت (بيجرّب كذا طريقة لأن جوجل أحيانًا بترجّع الأولى فاضية)
function ownerEmail_() {
  const tries = [
    () => Session.getEffectiveUser().getEmail(),
    () => Session.getActiveUser().getEmail(),
    () => SpreadsheetApp.getActive().getOwner().getEmail()
  ];
  for (const f of tries) { try { const m = f(); if (m) return m; } catch (e) {} }
  return '';
}

function notifyOwner_(subject, text) {
  try { const to = ownerEmail_(); if (!to) throw new Error('مش لاقي إيميل صاحب الشيت'); MailApp.sendEmail(to, subject, text); } catch (e) { log_('auth', '', 'إيميل التنبيه: ' + e.message); }
}

// أول ما المدير يكتب باسورد في عمود F بيتشفّر على طول (عشان ما يفضلش مكتوب في الشيت)
function onEdit(e) {
  try {
    const sh = e && e.range && e.range.getSheet();
    if (sh && sh.getName() === USERS_TAB && e.range.getColumn() <= 6 && e.range.getLastColumn() >= 6) hashPending_();
  } catch (err) {}
}

// ---------- من القائمة ----------
// 🔐 تجهيز الدخول بالباسورد: يزوّد أعمدة اسم المستخدم والباسورد، ويعمل سجل النشاط، ويبدأ مهلة الكود القديم
function setupAuth() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive();
  let sh = usersSheet_();
  if (!sh) { ui.alert('مفيش تاب "المستخدمين". دوس "👥 لينكات التيم" الأول.'); return; }
  if (sh.getMaxColumns() < 7) sh.insertColumnsAfter(sh.getMaxColumns(), 7 - sh.getMaxColumns());
  sh.getRange(1, 5, 1, 3).setValues([['اسم المستخدم', 'باسورد جديد', 'بصمة الباسورد (ما تلمسهاش)']])
    .setFontWeight('bold').setBackground('#111827').setFontColor('#fff');
  sh.setColumnWidth(5, 150); sh.setColumnWidth(6, 150);
  sh.getRange('E2:F200').setNumberFormat('@');
  try { sh.hideColumns(7); } catch (e) {}
  const au = auditSheet_();
  const prot = protectOwnerOnly_(au, 'سجل النشاط: صاحب الشيت بس');
  const n = hashPending_();
  const props = PropertiesService.getScriptProperties();
  if (!legacyUntil_()) props.setProperty('LEGACY_UNTIL', String(Date.now() + LEGACY_DAYS * DAY));
  const until = Utilities.formatDate(new Date(legacyUntil_()), TZ, 'd/M/yyyy');
  sh.activate();
  ui.alert('✅ الدخول بالباسورد جاهز.\n\n' +
    '١. في تاب "المستخدمين" اكتب لكل واحد اسم مستخدم (عمود E) وباسورد (عمود F).\n' +
    '٢. ما تنساش تعمل لنفسك سطر بصلاحية "مدير".\n' +
    '٣. ابعت لكل واحد اسمه والباسورد بتاعه، ولينك التطبيق من "👥 لينكات التيم".\n\n' +
    'الباسورد بيتشفّر لوحده أول ما الشخص يدخل، أو لما تدوس "🔐 تشفير الباسوردات دلوقتي".\n' +
    (n ? 'اتشفّر دلوقتي: ' + n + ' باسورد.\n' : '') +
    (prot ? '' : '\n⚠️ جوجل ما سمحش بقفل تاب "سجل النشاط" لوحده. اقفله بإيدك: كليك يمين على التاب ← Protect sheet ← Only you.\n') +
    '\nالكود القديم واللينكات القديمة هيفضلوا شغالين لحد ' + until + '، وبعدها الدخول بالباسورد بس.');
}

function hashNow() {
  const n = hashPending_();
  SpreadsheetApp.getUi().alert(n ? '✅ اتشفّر ' + n + ' باسورد. خانة "باسورد جديد" اتمسحت.' : 'مفيش باسوردات جديدة مكتوبة.');
}

// ⛔ اقفل الكود القديم دلوقتي (من غير ما تستنى المهلة)
function endLegacyNow() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('متأكد؟ بعد كده محدش هيقدر يدخل غير باسم المستخدم والباسورد، واللوحة القديمة هتقف.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  PropertiesService.getScriptProperties().setProperty('LEGACY_UNTIL', String(Date.now() - 1000));
  audit_({ name: 'صاحب الشيت', role: 'admin', uname: '' }, 'قفل الكود القديم', 'من القائمة');
  ui.alert('✅ الكود القديم اتقفل.');
}

// 🚪 خروج الكل من كل الأجهزة
function logoutAll() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('كل اللي داخلين هيخرجوا ويدخلوا تاني بالباسورد. أكمل؟', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const p = PropertiesService.getScriptProperties(), all = p.getProperties();
  let n = 0;
  Object.keys(all).forEach(k => { if (k.indexOf('S_') === 0) { p.deleteProperty(k); n++; } });
  audit_({ name: 'صاحب الشيت', role: 'admin', uname: '' }, 'خروج الكل', n + ' جلسة');
  ui.alert('✅ خرّجت ' + n + ' جهاز.');
}
