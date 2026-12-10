/**
 * Vento — حماية الشيتات + نسخة احتياطية كل يوم
 * ------------------------------------------------------------------
 * ملف جديد جنب Code.gs و Stock.gs و Auth.gs.
 *
 * من القائمة 📦 Bosta ← 🛡️ حماية الشيتات والنسخ الاحتياطي:
 *   ١. بيقفل التابات الحساسة في شيت بوسطة (المستخدمين، Settings، سجل النشاط، Log، Bosta Data)
 *      وكل تابات شيت المخزن، بحيث صاحب الشيت بس اللي يعدّل بإيده.
 *      التطبيق بيفضل يسجل عادي لأنه بيكتب عن طريق السكربت (بصلاحية صاحب الشيت).
 *   ٢. بيعمل نسخة من شيت بوسطة وشيت المخزن كل يوم الساعة ٣ الفجر في فولدر على درايف،
 *      ويمسح النسخ اللي عدّى عليها أكتر من ٣٠ يوم.
 *   ٣. بيعرض مين معاه صلاحية على الملفين عشان تراجعهم.
 *
 * شيتات الشهر (اللي فيها الأوردرات) مش بتتقفل، عشان التيم بيكتب فيها.
 */

const BACKUP_FOLDER = 'Vento · نسخ احتياطية';
const BACKUP_KEEP_DAYS = 30;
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
  try { b = dailyBackup(); out.push('', '💾 النسخ الاحتياطي: شغال كل يوم الساعة ' + BACKUP_HOUR + ' الفجر، ولسه عامل نسخة دلوقتي (' + b.copied + ' ملف) في فولدر "' + BACKUP_FOLDER + '" على درايف.'); }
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

function backupFolder_() {
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
}

// بيشتغل لوحده كل يوم (ومن القائمة: 💾 نسخة احتياطية دلوقتي)
function dailyBackup() {
  const folder = backupFolder_(), stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH.mm');
  const files = [SpreadsheetApp.getActive()];
  try { files.push(stockSS_()); } catch (e) { log_('backup', '', 'شيت المخزن: ' + e.message); }
  let copied = 0;
  files.forEach(ss => { DriveApp.getFileById(ss.getId()).makeCopy(ss.getName() + ' · ' + stamp, folder); copied++; });
  // النسخ الأقدم من ٣٠ يوم تتمسح (بتروح سلة المهملات، وتفضل هناك ٣٠ يوم كمان)
  const cut = Date.now() - BACKUP_KEEP_DAYS * DAY, it = folder.getFiles();
  let removed = 0;
  while (it.hasNext()) { const f = it.next(); if (f.getDateCreated().getTime() < cut) { f.setTrashed(true); removed++; } }
  log_('backup', '', 'نسخة احتياطية: ' + copied + ' ملف، اتمسح ' + removed + ' قديم');
  return { copied: copied, removed: removed };
}

function backupNow() {
  const ui = SpreadsheetApp.getUi();
  try {
    const b = dailyBackup();
    ui.alert('✅ عملت نسخة من ' + b.copied + ' ملف في فولدر "' + BACKUP_FOLDER + '" على درايف.' + (b.removed ? '\nومسحت ' + b.removed + ' نسخة قديمة.' : ''));
  } catch (e) { ui.alert('❌ ' + e.message); }
}
