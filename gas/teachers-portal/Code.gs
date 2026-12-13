/**
 * بوابة إنجاز وشواهد المعلمين — ثانوية مستقبل نجران التعليمية
 * Google Apps Script — تطبيق ويب
 *
 * التشغيل لأول مرة:
 *  ١) الصق هذا الملف في Code.gs، وأنشئ ملف HTML باسم Index والصق فيه Index.html
 *  ٢) اختر الدالة setup من القائمة أعلى المحرر واضغط «تشغيل» ووافق على الصلاحيات
 *  ٣) افتح جدول «بيانات بوابة إنجاز وشواهد المعلمين» في Drive وأضف أسماء المعلمين وأرقام هوياتهم
 *  ٤) نشر ← نشر جديد ← تطبيق ويب ← التنفيذ باسم: أنا ← من يمكنه الوصول: أي شخص
 */

const CFG = {
  SCHOOL: 'ثانوية مستقبل نجران التعليمية',
  TITLE: 'بوابة إنجاز وشواهد المعلمين',
  ROOT: 'بوابة إنجاز وشواهد المعلمين',
  KINDS: { ach: 'ملف الإنجاز', wrk: 'أوراق العمل والاختبارات', stw: 'أعمال الطلاب التحريرية والعملية' },
  MAX_MB: 10,
  TYPES: ['application/pdf', 'image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif'],
  SESSION_MIN: 120,
  TZ: 'Asia/Riyadh'
};
const SH_T = 'المعلمون', SH_L = 'سجل الرفع';

/* ========== الإعداد (يُشغَّل مرة واحدة من المحرر) ========== */
function setup() {
  const P = PropertiesService.getScriptProperties();
  let root = tryFolder_(P.getProperty('ROOT_ID'));
  if (!root) {
    const it = DriveApp.getFoldersByName(CFG.ROOT);
    root = it.hasNext() ? it.next() : DriveApp.createFolder(CFG.ROOT);
    P.setProperty('ROOT_ID', root.getId());
  }
  let ss = trySS_(P.getProperty('SS_ID'));
  if (!ss) {
    ss = SpreadsheetApp.create('بيانات ' + CFG.TITLE);
    DriveApp.getFileById(ss.getId()).moveTo(root);
    P.setProperty('SS_ID', ss.getId());
  }
  let t = ss.getSheetByName(SH_T);
  if (!t) { t = ss.getSheets()[0]; t.setName(SH_T); }
  if (t.getLastRow() === 0) {
    t.getRange('B:B').setNumberFormat('@');
    t.appendRow(['اسم المعلم', 'رقم الهوية', 'التخصص / المادة', 'مفعّل (نعم / لا)']);
    head_(t, 4, [220, 140, 160, 120]);
  }
  let l = ss.getSheetByName(SH_L);
  if (!l) l = ss.insertSheet(SH_L);
  if (l.getLastRow() === 0) {
    l.getRange('C:C').setNumberFormat('@');
    l.appendRow(['التاريخ والوقت', 'اسم المعلم', 'رقم الهوية', 'النوع', 'العنوان', 'الشرح', 'اسم الملف', 'الحجم (ك.ب)', 'رابط الملف']);
    head_(l, 9, [140, 180, 110, 100, 200, 260, 240, 80, 260]);
  }
  Logger.log('✅ تم الإعداد');
  Logger.log('جدول المعلمين: ' + ss.getUrl());
  Logger.log('مجلد البوابة: ' + root.getUrl());
}

function head_(sh, n, widths) {
  sh.setRightToLeft(true);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#0f5e57').setFontColor('#ffffff').setHorizontalAlignment('center');
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
}
function tryFolder_(id) { try { return id ? DriveApp.getFolderById(id) : null; } catch (e) { return null; } }
function trySS_(id) { try { return id ? SpreadsheetApp.openById(id) : null; } catch (e) { return null; } }
function ss_() {
  const ss = trySS_(PropertiesService.getScriptProperties().getProperty('SS_ID'));
  if (!ss) throw new Error('البوابة غير مُعدّة بعد. شغّل الدالة setup من المحرر.');
  return ss;
}
function root_() {
  const f = tryFolder_(PropertiesService.getScriptProperties().getProperty('ROOT_ID'));
  if (!f) throw new Error('مجلد البوابة غير موجود. شغّل الدالة setup من المحرر.');
  return f;
}

/* ========== صفحة الويب ========== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CFG.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ========== أدوات ========== */
function normId_(x) {
  return String(x == null ? '' : x)
    .replace(/[٠-٩]/g, d => String(d.charCodeAt(0) - 1632))
    .replace(/[۰-۹]/g, d => String(d.charCodeAt(0) - 1776))
    .replace(/\D/g, '');
}
function clean_(s, max) {
  return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, max);
}
function safeName_(s) {
  return String(s).replace(/[\\\/:*?"<>|#%\n\r\t]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90) || 'ملف';
}
function findTeacher_(id) {
  const sh = ss_().getSheetByName(SH_T);
  const n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, 4).getDisplayValues();
  for (const r of v) {
    if (normId_(r[1]) === id && String(r[0]).trim()) {
      if (/^\s*لا\s*$/.test(r[3])) return null;
      return { name: String(r[0]).trim(), sub: String(r[2] || '').trim() };
    }
  }
  return null;
}
function sess_(tok) {
  const C = CacheService.getScriptCache();
  const raw = tok && C.get('s_' + tok);
  if (!raw) throw new Error('انتهت الجلسة، أدخل رقم الهوية من جديد.');
  C.put('s_' + tok, raw, CFG.SESSION_MIN * 60);
  return JSON.parse(raw);
}
function teacherFolder_(s) {
  const P = PropertiesService.getScriptProperties();
  let f = tryFolder_(P.getProperty('F_' + s.id));
  if (f && f.isTrashed()) f = null;
  if (!f) {
    const root = root_();
    const nm = safeName_(s.name);
    const it = root.getFoldersByName(nm);
    f = it.hasNext() ? it.next() : root.createFolder(nm);
    P.setProperty('F_' + s.id, f.getId());
  }
  return f;
}
function sub_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function sniff_(bytes, mime) {
  const b = i => (bytes[i] + 256) % 256;
  if (mime === 'application/pdf') return b(0) === 0x25 && b(1) === 0x50 && b(2) === 0x44 && b(3) === 0x46;
  if (mime === 'image/jpeg') return b(0) === 0xFF && b(1) === 0xD8;
  if (mime === 'image/png') return b(0) === 0x89 && b(1) === 0x50 && b(2) === 0x4E && b(3) === 0x47;
  if (mime === 'image/webp') return b(8) === 0x57 && b(9) === 0x45 && b(10) === 0x42 && b(11) === 0x50;
  return true; // heic/heif
}
const EXT_ = { 'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif' };

/* ========== واجهات تُستدعى من الصفحة ========== */
function verify(idRaw) {
  const id = normId_(idRaw);
  if (!/^[12]\d{9}$/.test(id)) return { ok: false, msg: 'رقم الهوية يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' };
  const C = CacheService.getScriptCache();
  const fails = +(C.get('fails') || 0);
  if (fails >= 40) return { ok: false, msg: 'محاولات كثيرة غير صحيحة. حاول بعد 10 دقائق.' };
  const t = findTeacher_(id);
  if (!t) {
    C.put('fails', String(fails + 1), 600);
    return { ok: false, msg: 'رقم الهوية غير مسجّل في البوابة. تواصل مع إدارة المدرسة.' };
  }
  const tok = Utilities.getUuid();
  C.put('s_' + tok, JSON.stringify({ id: id, name: t.name }), CFG.SESSION_MIN * 60);
  return { ok: true, token: tok, name: t.name, sub: t.sub, recent: recent_(id) };
}

function myUploads(tok) {
  const s = sess_(tok);
  return { ok: true, recent: recent_(s.id) };
}

function upload(tok, meta, f) {
  const s = sess_(tok);
  meta = meta || {};
  const kind = CFG.KINDS[meta.kind];
  if (!kind) throw new Error('اختر نوع الرفع.');
  const title = clean_(meta.title, 120);
  if (!title) throw new Error('اكتب عنوان الشاهد.');
  const desc = clean_(meta.desc, 2000);
  if (!f || !f.data) throw new Error('لم يصل الملف.');
  const mime = String(f.mime || '').toLowerCase();
  if (CFG.TYPES.indexOf(mime) < 0) throw new Error('نوع الملف غير مسموح. المسموح: PDF أو صورة.');
  const bytes = Utilities.base64Decode(String(f.data));
  if (!bytes.length) throw new Error('الملف فارغ.');
  if (bytes.length > CFG.MAX_MB * 1048576) throw new Error('حجم الملف أكبر من ' + CFG.MAX_MB + ' ميجابايت.');
  if (!sniff_(bytes, mime)) throw new Error('محتوى الملف لا يطابق نوعه.');

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let folder;
  try { folder = sub_(teacherFolder_(s), kind); } finally { lock.releaseLock(); }

  const now = new Date();
  const stamp = Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HHmm');
  const n = Math.max(1, +meta.n || 1), i = Math.min(n, Math.max(1, +meta.i || 1));
  const nm = stamp + ' - ' + safeName_(title) + (n > 1 ? ' (' + i + ' من ' + n + ')' : '') + '.' + EXT_[mime];
  const file = folder.createFile(Utilities.newBlob(bytes, mime, nm));
  file.setDescription(desc ? title + '\n\n' + desc : title);

  try {
    ss_().getSheetByName(SH_L).appendRow([
      Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HH:mm'), s.name, s.id, kind, title, desc, nm,
      Math.round(bytes.length / 1024), file.getUrl()
    ]);
  } catch (e) { /* السجل اختياري؛ الملف محفوظ */ }
  return { ok: true, name: nm };
}

function recent_(id) {
  try {
    const sh = ss_().getSheetByName(SH_L);
    const n = sh.getLastRow();
    if (n < 2) return [];
    const k = Math.min(400, n - 1);
    const v = sh.getRange(n - k + 1, 1, k, 7).getDisplayValues();
    const out = [];
    for (let j = v.length - 1; j >= 0 && out.length < 12; j--) {
      if (normId_(v[j][2]) === id) out.push({ d: v[j][0], k: v[j][3], t: v[j][4], f: v[j][6] });
    }
    return out;
  } catch (e) { return []; }
}
