/**
 * Vento — حماية الشيتات + نسخة احتياطية كل يوم
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs و Auth.gs.
 *
 * من القائمة 📦 Bosta ← 🛡️ حماية الشيتات والنسخ الاحتياطي:
 *   ١. بيقفل التابات الحساسة في شيت بوسطة (المستخدمين، Settings، سجل النشاط، Log، Bosta Data)
 *      وكل تابات شيت المخزن، بحيث صاحب الشيت بس اللي يعدّل بإيده.
 *      التطبيق بيفضل يسجل عادي لأنه بيكتب عن طريق السكربت (بصلاحية صاحب الشيت).
 *   ٢. بيعمل نسخة كل يوم الساعة ٣ الفجر من كل تابات شيت المخزن + المستخدمين وسجل النشاط،
 *      في شيت اسمه "Vento · نسخ احتياطية"، ويمسح النسخ اللي عدّى عليها أكتر من ١٤ يوم.
 *   ٣. بيعرض مين معاه صلاحية على الملفين عشان تراجعهم.
 *
 * شيتات الشهر (اللي فيها الأوردرات) مش بتتقفل، عشان التيم بيكتب فيها.
 */

const BACKUP_FOLDER = 'Vento · نسخ احتياطية';
const BACKUP_KEEP_DAYS = 14;
const BACKUP_HOUR = 3;

function securitySetup() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), out = [];

  // ١. حماية التابات
  out.push('🔒 شيت بوسطة:');
  [USERS_TAB, CTRL_SETTINGS, AUDIT_TAB, CTRL_LOG, CTRL_DATA].forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh) out.push('  ' + n + ': ' + (protectOwnerOnly_(sh, n + ': صاحب الشيت بس') ? 'مقفول ✓' : '⚠️ ماتقفلش'));
  });
  let st = null;
  try { st = stockSS_(); } catch (e) { out.push('⚠️ مش قادر أفتح شيت المخزن: ' + e.message); }
  if (st) {
    out.push('🔒 شيت المخزن:');
    st.getSheets().forEach(sh => out.push('  ' + sh.getName() + ': ' + (protectOwnerOnly_(sh, sh.getName() + ': صاحب الشيت بس، والتسجيل من التطبيق') ? 'مقفول ✓' : '⚠️ ماتقفلش')));
  }

  // ٢. النسخ الاحتياطي: تشغيل يومي + نسخة دلوقتي
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyBackup').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(BACKUP_HOUR).inTimezone(TZ).create();
  let b;
  try { b = dailyBackup(); out.push('', '💾 النسخ الاحتياطي: شغال كل يوم الساعة ' + BACKUP_HOUR + ' الفجر، ولسه عامل نسخة دلوقتي (' + b.copied + ' تاب) في شيت "' + BACKUP_FOLDER + '" على درايف:', b.url); }
  catch (e) { out.push('', '⚠️ النسخة الاحتياطية: ' + e.message); }

  // ٣. مين معاه صلاحية
  out.push('', '👥 مين معاه صلاحية على الملفات:');
  [ss, st].filter(Boolean).forEach(x => out.push(accessReport_(x.getId(), x.getName())));
  out.push('', 'لو فيه حد في القايمة دي مش المفروض يبقى موجود: افتح الشيت ← Share وشيله.');

  audit_({ name: 'صاحب الشيت', role: 'admin', uname: '' }, 'حماية الشيتات', 'قفل التابات وتشغيل النسخ الاحتياطي اليومي');
  ui.showModalDialog(HtmlService.createHtmlOutput('<pre style="font-family:Arial;direction:rtl;white-space:pre-wrap;font-size:13px;line-height:1.7">' +
    out.join('\n').replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])) + '</pre>').setWidth(560).setHeight(480), '🛡️ حماية الشيتات والنسخ الاحتياطي');
}

function accessReport_(id, name) {
  try {
    const f = DriveApp.getFileById(id);
    const em = u => { try { return u.getEmail() || u.getName(); } catch (e) { return '?'; } };
    const editors = f.getEditors().map(em), viewers = f.getViewers().map(em);
    const shared = f.getSharingAccess();
    const link = shared === DriveApp.Access.PRIVATE ? 'اللينك مقفول (اللي متضاف بس)' :
      shared === DriveApp.Access.ANYONE || shared === DriveApp.Access.ANYONE_WITH_LINK ? '⚠️ أي حد معاه اللينك يقدر يفتحه' : 'مفتوح لناس معينة';
    return '• ' + name + '\n   صاحبه: ' + em(f.getOwner()) +
      '\n   يقدر يعدّل: ' + (editors.length ? editors.join('، ') : 'محدش غيرك') +
      '\n   يقدر يشوف بس: ' + (viewers.length ? viewers.join('، ') : 'محدش') +
      '\n   ' + link;
  } catch (e) { return '• ' + name + ': مش قادر أقرا الصلاحيات (' + e.message + ')'; }
}

// النسخة الاحتياطية بتتحفظ في شيت واحد اسمه "Vento · نسخ احتياطية" (بيتعمل لوحده أول مرة)،
// وكل يوم بيتضاف فيه تابات بتاريخ اليوم. التابات اللي عدّى عليها أكتر من BACKUP_KEEP_DAYS بتتمسح.
// (من غير صلاحيات درايف: بتستخدم صلاحية الشيتات بس)
const BACKUP_CTRL_TABS = [USERS_TAB, AUDIT_TAB];   // Settings مش بتتنسخ عشان فيها مفاتيح بوسطة

function backupSS_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('BACKUP_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const bk = SpreadsheetApp.create(BACKUP_FOLDER);
  p.setProperty('BACKUP_ID', bk.getId());
  return bk;
}

// بيشتغل لوحده كل يوم (ومن القائمة: 💾 نسخة احتياطية دلوقتي)
function dailyBackup() {
  const bk = backupSS_(), stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const src = [];
  try { stockSS_().getSheets().forEach(sh => src.push(['المخزن', sh])); } catch (e) { log_('backup', '', 'شيت المخزن: ' + e.message); }
  const ss = SpreadsheetApp.getActive();
  BACKUP_CTRL_TABS.forEach(n => { const sh = ss.getSheetByName(n); if (sh) src.push(['بوسطة', sh]); });
  let copied = 0;
  src.forEach(([file, sh]) => {
    const name = (stamp + ' · ' + file + ' · ' + sh.getName()).slice(0, 99);
    const old = bk.getSheetByName(name); if (old) bk.deleteSheet(old);
    const c = sh.copyTo(bk).setName(name);
    // القوايم المنسدلة اللي بتشاور على تابات تانية بتبوظ في ملف النسخ، فنشيلها من النسخة بس
    c.getRange(1, 1, c.getMaxRows(), c.getMaxColumns()).clearDataValidations();
    const r = sh.getLastRow(), col = sh.getLastColumn();
    if (r && col) c.getRange(1, 1, r, col).setValues(sh.getRange(1, 1, r, col).getValues());   // أرقام بس من غير معادلات
    copied++;
  });
  // التابات القديمة تتمسح
  const cut = Utilities.formatDate(new Date(Date.now() - BACKUP_KEEP_DAYS * DAY), TZ, 'yyyy-MM-dd');
  let removed = 0;
  bk.getSheets().forEach(sh => {
    const m = /^(\d{4}-\d{2}-\d{2}) · /.exec(sh.getName());
    if ((m && m[1] < cut) || (!m && bk.getSheets().length > 1)) { bk.deleteSheet(sh); if (m) removed++; }
  });
  log_('backup', '', 'نسخة احتياطية: ' + copied + ' تاب، اتمسح ' + removed + ' قديم');
  return { copied: copied, removed: removed, url: bk.getUrl() };
}

function backupNow() {
  const ui = SpreadsheetApp.getUi();
  try {
    const b = dailyBackup();
    ui.alert('✅ عملت نسخة من ' + b.copied + ' تاب في شيت "' + BACKUP_FOLDER + '" على درايف.' + (b.removed ? '\nومسحت ' + b.removed + ' تاب قديم.' : '') + '\n\n' + b.url);
  } catch (e) { ui.alert('❌ ' + e.message); }
}
