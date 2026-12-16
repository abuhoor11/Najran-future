/**
 * بوابة الرفع والتحميل — ثانوية مستقبل نجران التعليمية
 * Google Apps Script — تطبيق ويب برابطين:
 *   رابط المعلمين: .../exec          (بوابة شواهد وإنجاز المعلمين)
 *   رابط الطلاب:   .../exec?p=s      (بوابة الطالب — بدون هوية، يكتب الطالب اسمه وصفه)
 *
 * التشغيل لأول مرة:
 *  ١) الصق هذا الملف في Code.gs، وأنشئ ملف HTML باسم Index والصق فيه Index.html
 *  ٢) اختر الدالة setup من القائمة أعلى المحرر واضغط «تشغيل» ووافق على الصلاحيات
 *  ٣) افتح جدول «بيانات بوابة الرفع والتحميل» في Drive وأضف المعلمين وأرقام هوياتهم أو إقاماتهم
 *  ٤) نشر ← نشر جديد ← تطبيق ويب ← التنفيذ باسم: أنا ← من يمكنه الوصول: أي شخص
 */

const CFG = {
  SCHOOL: 'ثانوية مستقبل نجران التعليمية',
  TITLE: 'بوابة الرفع والتحميل',
  ROOT: 'بوابة الرفع والتحميل',
  ROLES: {
    t: { title: 'بوابة شواهد وإنجاز المعلمين', sheet: 'المعلمون', log: 'سجل رفع المعلمين', folder: 'المعلمون',
         head: ['اسم المعلم', 'رقم الهوية / الإقامة', 'التخصص / المادة', 'مفعّل (نعم / لا)'],
         kinds: { ach: 'ملف الإنجاز', wrk: 'أوراق العمل والاختبارات', stw: 'أعمال الطلاب التحريرية والعملية', crt: 'شهادات الدورات التدريبية والتطويرية', lic: 'الرخصة المهنية وشواهد التسجيل' },
         reqSheet: 'طلبات المعلمين', reqTypes: ['صيانة', 'احتياج', 'طلب خاص'], reqMax: 1500 },
    s: { title: 'بوابة الطالب', open: true, log: 'سجل رفع الطلاب', folder: 'الطلاب',
         head: ['اسم الطالب'],
         grades: ['الأول الثانوي', 'الثاني الثانوي', 'الثالث الثانوي'],
         kinds: { ach: 'ملف الإنجاز', res: 'البحوث', qdr: 'نتائج القدرات العامة والتحصيل الدراسي', exc: 'الأعذار الطبية والرسمية' },
         tests: ['القدرات العامة', 'التحصيل الدراسي'] }
  },
  MAX_MB: 10,
  OPEN_PER_HOUR: 300,   // أقصى عدد ملفات تُرفع في الساعة من بوابة الطلاب المفتوحة
  TYPES: ['application/pdf', 'image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif'],
  SESSION_MIN: 120,
  TZ: 'Asia/Riyadh'
};
const role_ = r => CFG.ROLES[r === 's' ? 's' : 't'];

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
  ['t', 's'].forEach((r, n) => {
    const R = CFG.ROLES[r];
    let t = R.open ? null : ss.getSheetByName(R.sheet);
    if (!R.open && !t) { t = (n === 0 && ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0) ? ss.getSheets()[0] : ss.insertSheet(R.sheet); t.setName(R.sheet); }
    if (t && t.getLastRow() === 0) {
      t.getRange('B:B').setNumberFormat('@');
      t.appendRow(R.head);
      head_(t, 4, [220, 140, 160, 120]);
    }
    let l = ss.getSheetByName(R.log);
    if (!l) l = ss.insertSheet(R.log);
    if (l.getLastRow() === 0) {
      l.getRange('C:C').setNumberFormat('@');
      l.appendRow(['التاريخ والوقت', R.head[0], 'رقم الهوية / الإقامة', 'النوع', 'العنوان', 'الشرح', 'اسم الملف', 'الحجم (ك.ب)', 'رابط الملف']);
      head_(l, 9, [140, 180, 110, 120, 200, 260, 240, 80, 260]);
    }
  });
  Logger.log('✅ تم الإعداد');
  Logger.log('جدول المعلمين والطلاب: ' + ss.getUrl());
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
function doGet(e) {
  const r = e && e.parameter && e.parameter.p === 's' ? 's' : 't';
  const t = HtmlService.createTemplateFromFile('Index');
  t.ROLE = r;
  t.APP = e && e.parameter && e.parameter.app === '1' ? '1' : '';
  return t.evaluate()
    .setTitle(role_(r).title)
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
function findPerson_(r, id) {
  const sh = ss_().getSheetByName(role_(r).sheet);
  if (!sh) return null;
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
  if (!raw) throw new Error('انتهت الجلسة، أدخل رقم الهوية أو الإقامة من جديد.');
  C.put('s_' + tok, raw, CFG.SESSION_MIN * 60);
  const s = JSON.parse(raw);
  touch_(s);
  return s;
}
// آخر نشاط للمعلم (لعمود «آخر دخول» في الموقع)
function touch_(s) {
  if (!s || !s.id || s.r === 's') return;
  const C = CacheService.getScriptCache(), k = 'ts_' + s.id;
  if (C.get(k)) return;
  C.put(k, '1', 60);
  try { PropertiesService.getScriptProperties().setProperty('LS_' + s.id, String(Date.now())); } catch (e) {}
}
function ping(tok) { sess_(tok); return { ok: true }; }
function personFolder_(s) {
  const P = PropertiesService.getScriptProperties();
  const key = 'F_' + s.r + '_' + s.id;
  let f = tryFolder_(P.getProperty(key));
  if (f && f.isTrashed()) f = null;
  if (!f) {
    let base = sub_(root_(), role_(s.r).folder);
    if (role_(s.r).open) return base;
    f = sub_(base, safeName_(s.name));
    P.setProperty(key, f.getId());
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
const PDF_ONLY_ = ['ach', 'crt', 'lic', 'exc'];
const EXT_ = { 'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif' };

/* ========== واجهات تُستدعى من الصفحة ========== */
function guest() {
  const tok = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + tok, JSON.stringify({ id: '', name: '', r: 's' }), CFG.SESSION_MIN * 60);
  return { ok: true, token: tok };
}

function verify(idRaw, r) {
  r = r === 's' ? 's' : 't';
  if (role_(r).open) return guest();
  const id = normId_(idRaw);
  if (!/^[12]\d{9}$/.test(id)) return { ok: false, msg: 'رقم الهوية أو الإقامة يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' };
  const C = CacheService.getScriptCache();
  const fails = +(C.get('fails') || 0);
  if (fails >= 40) return { ok: false, msg: 'محاولات كثيرة غير صحيحة. حاول بعد 10 دقائق.' };
  const t = findPerson_(r, id);
  if (!t) {
    C.put('fails', String(fails + 1), 600);
    return { ok: false, msg: 'رقم الهوية أو الإقامة غير مسجّل في ' + role_(r).title + '. تواصل مع إدارة المدرسة.' };
  }
  const tok = Utilities.getUuid();
  C.put('s_' + tok, JSON.stringify({ id: id, name: t.name, sub: t.sub, r: r }), CFG.SESSION_MIN * 60);
  touch_({ id: id, r: r });
  return { ok: true, token: tok, name: t.name, sub: t.sub, recent: recent_(r, id) };
}

function myUploads(tok) {
  const s = sess_(tok);
  return { ok: true, recent: recent_(s.r, s.id) };
}

function upload(tok, meta, f) {
  const s = sess_(tok);
  meta = meta || {};
  const R = role_(s.r);
  const kind = R.kinds[meta.kind];
  if (!kind) throw new Error('اختر نوع الرفع.');
  let title = clean_(meta.title, 120);
  if (!title && !R.open) throw new Error('اكتب العنوان.');
  if (!title) title = clean_(String(f && f.name || 'ملف').replace(/\.[^.]+$/, ''), 80) || 'ملف';
  let sname = '', grade = '', sid = '';
  if (R.open) {
    sname = clean_(meta.sname, 80).replace(/\s+/g, ' ');
    grade = clean_(meta.grade, 40);
    if (sname.split(' ').filter(Boolean).length < 2) throw new Error('اكتب اسم الطالب (الاسم الأول واسم الأب على الأقل).');
    if (R.grades.indexOf(grade) < 0) throw new Error('اختر الصف.');
    sid = normId_(meta.sid);
    if (!/^[12]\d{9}$/.test(sid)) throw new Error('رقم الهوية أو الإقامة غير صحيح (10 أرقام يبدأ بـ 1 أو 2).');
    if (meta.kind === 'qdr') {
      if (sname.split(' ').filter(Boolean).length < 4) throw new Error('اكتب اسم الطالب الرباعي.');
      const tt = clean_(meta.test, 40);
      if ((R.tests || []).indexOf(tt) < 0) throw new Error('اختر نوع الاختبار: القدرات العامة أو التحصيل الدراسي.');
      const sc = +normId_(meta.score);
      if (!(sc >= 1 && sc <= 100)) throw new Error('اختر الدرجة من 1 إلى 100.');
      title = 'نتيجة ' + tt + ' — الدرجة ' + sc;
      meta.desc = 'الدرجة: ' + sc;
    }
    if (meta.kind === 'exc') {
      title = clean_(meta.title, 120);
      if (title.length < 3) throw new Error('اكتب نوع العذر.');
    }
    const C = CacheService.getScriptCache();
    const k = 'open_' + Utilities.formatDate(new Date(), CFG.TZ, 'yyyyMMddHH');
    const c = +(C.get(k) || 0);
    if (c >= CFG.OPEN_PER_HOUR) throw new Error('البوابة مزدحمة الآن، حاول بعد قليل.');
    C.put(k, String(c + 1), 3700);
  }
  const desc = clean_(meta.desc, 2000);
  if (!f || !f.data) throw new Error('لم يصل الملف.');
  const mime = String(f.mime || '').toLowerCase();
  if (CFG.TYPES.indexOf(mime) < 0) throw new Error('نوع الملف غير مسموح. المسموح: PDF أو صورة.');
  if (PDF_ONLY_.indexOf(meta.kind) >= 0 && mime !== 'application/pdf') throw new Error(kind + ' يقبل ملفات PDF فقط.');
  const bytes = Utilities.base64Decode(String(f.data));
  if (!bytes.length) throw new Error('الملف فارغ.');
  if (bytes.length > CFG.MAX_MB * 1048576) throw new Error('حجم الملف أكبر من ' + CFG.MAX_MB + ' ميجابايت.');
  if (!sniff_(bytes, mime)) throw new Error('محتوى الملف لا يطابق نوعه.');

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let folder;
  try { folder = R.open ? sub_(sub_(sub_(sub_(root_(), R.folder), grade), safeName_(sname)), kind) : sub_(personFolder_(s), kind); } finally { lock.releaseLock(); }

  const now = new Date();
  const stamp = Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HHmm');
  const n = Math.max(1, +meta.n || 1), i = Math.min(n, Math.max(1, +meta.i || 1));
  const nm = stamp + ' - ' + safeName_(title) + (n > 1 ? ' (' + i + ' من ' + n + ')' : '') + '.' + EXT_[mime];
  const file = folder.createFile(Utilities.newBlob(bytes, mime, nm));
  file.setDescription(desc ? title + '\n\n' + desc : title);

  try {
    ss_().getSheetByName(role_(s.r).log).appendRow([
      Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HH:mm'), R.open ? sname + ' — ' + grade : s.name, R.open ? sid : s.id, kind, title, desc, nm,
      Math.round(bytes.length / 1024), file.getUrl()
    ]);
  } catch (e) { /* السجل اختياري؛ الملف محفوظ */ }
  try { CacheService.getScriptCache().remove('lb2'); } catch (e) {}
  return { ok: true, name: nm };
}

function noteHead_(sh) {
  if (!sh.getRange(1, 10).getDisplayValue()) {
    sh.getRange(1, 10, 1, 3).setValues([['ملاحظة الإدارة', 'تاريخ الملاحظة', 'حالة الملاحظة']])
      .setFontWeight('bold').setBackground('#0f5e57').setFontColor('#ffffff').setHorizontalAlignment('center');
  }
}
function recent_(r, id) {
  if (!id) return [];
  try {
    const sh = ss_().getSheetByName(role_(r).log);
    const n = sh.getLastRow();
    if (n < 2) return [];
    const k = n - 1;
    const v = sh.getRange(n - k + 1, 1, k, 12).getDisplayValues();
    const out = [];
    for (let j = v.length - 1; j >= 0; j--) {
      if (normId_(v[j][2]) === id) out.push({ d: v[j][0], k: v[j][3], t: v[j][4], ds: v[j][5], f: v[j][6], u: v[j][8], r: n - k + 1 + j, nt: v[j][9], nd: v[j][10], ns: v[j][11] });
    }
    return out;
  } catch (e) { return []; }
}

/* ========== الملخص اليومي بالبريد ========== */
// شغّل الدالة setupDailyDigest مرة واحدة من المحرر لتفعيل الملخص اليومي (الساعة 8 مساءً بتوقيت الرياض)
const DIGEST_HOUR = 20;
const DIGEST_TO = ''; // اتركه فارغاً ليصل إلى بريد صاحب الحساب

function setupDailyDigest() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'dailyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(DIGEST_HOUR).inTimezone(CFG.TZ).create();
  const P = PropertiesService.getScriptProperties(), ss = ss_();
  ['t', 's'].forEach(r => { const sh = ss.getSheetByName(role_(r).log); P.setProperty('DG_' + r, String(sh ? sh.getLastRow() : 1)); });
  Logger.log('✅ تم تفعيل الملخص اليومي، يصل إلى: ' + (DIGEST_TO || Session.getEffectiveUser().getEmail()));
}

function dailyDigest() {
  try { resetLeaderboard(); } catch (e) {}
  const P = PropertiesService.getScriptProperties(), ss = ss_();
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  let total = 0, body = '';
  ['t', 's'].forEach(r => {
    const R = role_(r), sh = ss.getSheetByName(R.log);
    if (!sh) return;
    const last = sh.getLastRow(), from = Math.max(2, (+P.getProperty('DG_' + r) || 1) + 1);
    P.setProperty('DG_' + r, String(last));
    if (last < from) return;
    const v = sh.getRange(from, 1, last - from + 1, 9).getDisplayValues();
    total += v.length;
    body += '<h3 style="color:#0f5e57;margin:18px 0 6px">' + esc(R.title) + ' (' + v.length + ')</h3>' +
      '<table style="border-collapse:collapse;width:100%;font-size:13px" dir="rtl"><tr style="background:#0f5e57;color:#fff">' +
      ['الوقت', 'الاسم', 'النوع', 'العنوان', 'الملف'].map(h => '<th style="padding:6px;border:1px solid #cfdcd9">' + h + '</th>').join('') + '</tr>' +
      v.map(x => '<tr>' + [x[0].slice(11) || x[0], x[1], x[3], x[4]].map(c => '<td style="padding:6px;border:1px solid #cfdcd9">' + esc(c) + '</td>').join('') +
        '<td style="padding:6px;border:1px solid #cfdcd9"><a href="' + esc(x[8]) + '">فتح</a></td></tr>').join('') + '</table>';
  });
  try {
    const rs = ss.getSheetByName(role_('t').reqSheet);
    if (rs) {
      const last = rs.getLastRow(), from = Math.max(2, (+P.getProperty('DG_q') || 1) + 1);
      P.setProperty('DG_q', String(last));
      if (last >= from) {
        const v = rs.getRange(from, 1, last - from + 1, 6).getDisplayValues();
        total += v.length;
        body += '<h3 style="color:#0f5e57;margin:18px 0 6px">طلبات المعلمين الجديدة (' + v.length + ')</h3><ul>' +
          v.map(x => '<li><b>' + esc(x[4]) + '</b> — ' + esc(x[1]) + ': ' + esc(String(x[5]).slice(0, 160)) + '</li>').join('') + '</ul>';
      }
    }
  } catch (e) {}
  if (!total) return;
  const day = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd');
  MailApp.sendEmail({
    to: DIGEST_TO || Session.getEffectiveUser().getEmail(),
    subject: 'الملخص اليومي لبوابة الرفع والتحميل (' + day + ') — الملفات الجديدة: ' + total,
    htmlBody: '<div dir="rtl" style="font-family:Tahoma,Arial,sans-serif;color:#1d2b2a"><h2 style="color:#0f5e57;margin:0">' + esc(CFG.SCHOOL) + '</h2>' +
      '<p>عدد الملفات المرفوعة منذ آخر ملخص: <b>' + total + '</b></p>' + body +
      '<p style="margin-top:16px"><a href="' + root_().getUrl() + '">فتح مجلد البوابة في Drive</a> • <a href="' + ss.getUrl() + '">فتح سجل الرفع</a></p></div>',
    name: 'بوابة الرفع والتحميل'
  });
}

/* ========== واجهة إدارة للموقع (محمية بمفتاح) ========== */
// شغّل showAdminKey مرة واحدة من المحرر لإظهار المفتاح، ثم ضعه في إعدادات البوابة داخل موقع المدرسة
function showAdminKey() {
  const P = PropertiesService.getScriptProperties();
  let k = P.getProperty('ADMIN_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); P.setProperty('ADMIN_KEY', k); }
  Logger.log('ADMIN_KEY=' + k);
  return k;
}

function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  try {
    const q = JSON.parse(e && e.postData && e.postData.contents || '{}');
    const K = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
    if (!K || q.key !== K) return out({ ok: false, error: 'مفتاح الإدارة غير صحيح' });
    const ss = ss_(), T = ss.getSheetByName(role_('t').sheet);
    if (q.action === 'stats') {
      const res = { ok: true };
      ['t', 's'].forEach(r => {
        const sh = ss.getSheetByName(role_(r).log), n = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
        const k = Math.min(3000, n);
        res[r] = { n: n, recent: k ? sh.getRange(n - k + 2, 1, k, 12).getDisplayValues().map((x, i) => x.slice(0, 9).concat([n - k + 2 + i, x[9], x[11]])).reverse() : [] };
      });
      return out(res);
    }
    if (q.action === 'teachers') {
      const n = T.getLastRow();
      const v = n > 1 ? T.getRange(2, 1, n - 1, 4).getDisplayValues() : [];
      const PP = PropertiesService.getScriptProperties().getProperties();
      return out({ ok: true, now: Date.now(), rows: v.map((x, i) => { const id = normId_(x[1]); return { r: i + 2, n: x[0], id: id, sb: x[2], on: !/^\s*لا\s*$/.test(x[3]), ls: +(PP['LS_' + id] || 0) }; }).filter(x => x.n || x.id) });
    }
    if (q.action === 'addTeacher') {
      const name = clean_(q.name, 120).replace(/\s+/g, ' '), id = normId_(q.id), sb = clean_(q.sb, 80);
      if (name.split(' ').length < 2) return out({ ok: false, error: 'اكتب اسم المعلم (الاسم الأول واسم الأب على الأقل).' });
      if (!/^[12]\d{9}$/.test(id)) return out({ ok: false, error: 'رقم الهوية أو الإقامة يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' });
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const n = T.getLastRow();
        const ids = n > 1 ? T.getRange(2, 2, n - 1, 1).getDisplayValues().map(x => normId_(x[0])) : [];
        if (ids.indexOf(id) >= 0) return out({ ok: false, error: 'هذا الرقم مسجّل مسبقاً.' });
        T.getRange(n + 1, 2).setNumberFormat('@');
        T.getRange(n + 1, 1, 1, 4).setValues([[name, id, sb, 'نعم']]);
      } finally { lock.releaseLock(); }
      return out({ ok: true });
    }
    if (q.action === 'note') {
      const sh = ss.getSheetByName(role_(q.u === 's' ? 's' : 't').log), r = +q.r;
      if (!sh || !(r >= 2 && r <= sh.getLastRow())) return out({ ok: false, error: 'الملف غير موجود في السجل' });
      if (sh.getRange(r, 9).getDisplayValue() !== q.url) return out({ ok: false, error: 'تغيّر السجل، حدّث الصفحة وحاول مرة أخرى' });
      noteHead_(sh);
      const t = clean_(q.text, 1000);
      sh.getRange(r, 10, 1, 3).setValues([[t, t ? Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm') : '', t ? 'جديدة' : '']]);
      return out({ ok: true });
    }
    if (q.action === 'deleteFile') {
      const sh = ss.getSheetByName(role_(q.u === 's' ? 's' : 't').log), r = +q.r;
      if (!sh || !(r >= 2 && r <= sh.getLastRow())) return out({ ok: false, error: 'الملف غير موجود في السجل' });
      const url = sh.getRange(r, 9).getDisplayValue();
      if (url !== q.url) return out({ ok: false, error: 'تغيّر السجل، حدّث الصفحة وحاول مرة أخرى' });
      const m = url.match(/\/d\/([\w-]+)/) || url.match(/[?&]id=([\w-]+)/);
      if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) { /* قد يكون محذوفاً مسبقاً */ } }
      sh.deleteRow(r);
      return out({ ok: true });
    }
    if (q.action === 'requests') {
      const sh = reqSheet_(), n = sh.getLastRow();
      const v = n > 1 ? sh.getRange(2, 1, n - 1, 10).getDisplayValues().map((x, i) => [i + 2].concat(x)).filter(x => x[1]) : [];
      return out({ ok: true, list: v.reverse() });
    }
    if (q.action === 'reqStatus' || q.action === 'reqDelete' || q.action === 'reqReply') {
      const sh = reqSheet_(), r = +q.r;
      if (!(r >= 2 && r <= sh.getLastRow())) return out({ ok: false, error: 'الطلب غير موجود، حدّث الصفحة' });
      const v = sh.getRange(r, 1, 1, 3).getDisplayValues()[0];
      if (v[0] !== q.d || normId_(v[2]) !== normId_(q.id)) return out({ ok: false, error: 'تغيّر السجل، حدّث الصفحة وحاول مرة أخرى' });
      if (q.action === 'reqDelete') { sh.deleteRow(r); return out({ ok: true }); }
      if (q.action === 'reqReply') {
        if (!sh.getRange(1, 9).getDisplayValue()) sh.getRange(1, 9, 1, 2).setValues([['رد الإدارة', 'تاريخ الرد']]).setFontWeight('bold').setBackground('#0f5e57').setFontColor('#ffffff').setHorizontalAlignment('center');
        const t = clean_(q.text, 1500);
        sh.getRange(r, 9, 1, 2).setValues([[t, t ? Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm') : '']]);
        return out({ ok: true });
      }
      const st = clean_(q.s, 40);
      if (['جديد', 'تم الاطلاع', 'معتمد', 'مُنجز', 'مرفوض'].indexOf(st) < 0) return out({ ok: false, error: 'حالة غير صحيحة' });
      sh.getRange(r, 7, 1, 2).setValues([[st, Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]);
      return out({ ok: true });
    }
    if (q.action === 'setActive') {
      const r = +q.r;
      if (!(r >= 2 && r <= T.getLastRow())) return out({ ok: false, error: 'صف غير صحيح' });
      T.getRange(r, 4).setValue(q.on ? 'نعم' : 'لا');
      return out({ ok: true });
    }
    return out({ ok: false, error: 'طلب غير معروف' });
  } catch (err) { return out({ ok: false, error: String(err && err.message || err) }); }
}

/* ========== لوحة إنجاز المعلمين (تظهر في واجهة بوابة المعلمين) ========== */
function lbCompute_() {
  const ss = ss_(), T = ss.getSheetByName(role_('t').sheet), L = ss.getSheetByName(role_('t').log);
  const nt = T.getLastRow(), nl = L ? L.getLastRow() : 1;
  const people = nt > 1 ? T.getRange(2, 1, nt - 1, 4).getDisplayValues()
    .filter(r => String(r[0]).trim() && !/^\s*لا\s*$/.test(r[3]))
    .map(r => ({ n: String(r[0]).trim(), id: normId_(r[1]), c: 0, d: 0, a: 0, k: {} })) : [];
  const by = {}; people.forEach(p => by[p.id] = p);
  const snap = JSON.parse(PropertiesService.getScriptProperties().getProperty('LB_SNAP') || 'null');
  const since = snap ? snap.at : '9999';
  const ACH = role_('t').kinds.ach, NOLB = [role_('t').kinds.lic];
  if (nl > 1) L.getRange(2, 1, nl - 1, 4).getDisplayValues().forEach(r => {
    const p = by[normId_(r[2])]; if (!p || NOLB.indexOf(r[3]) >= 0) return; p.c++; if (r[0] > since) p.d++; if (r[3] === ACH) p.a++; p.k[r[3]] = (p.k[r[3]] || 0) + 1;
  });
  people.sort((a, b) => b.c - a.c || a.n.localeCompare(b.n, 'ar'));
  people.forEach((p, i) => p.r = i + 1);
  return people;
}

// نقطة البداية لأسهم الترتيب: تُحفظ الآن ثم تتجدد يومياً مع الملخص المسائي
function resetLeaderboard() {
  const ppl = lbCompute_(), m = {};
  ppl.forEach(p => m[p.id] = p.r);
  PropertiesService.getScriptProperties().setProperty('LB_SNAP', JSON.stringify({ at: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), r: m }));
  CacheService.getScriptCache().remove('lb2');
  Logger.log('✅ بدأ احتساب حركة الترتيب من الآن');
}

function leaderboard() {
  const C = CacheService.getScriptCache(), hit = C.get('lb2');
  if (hit) return JSON.parse(hit);
  if (!PropertiesService.getScriptProperties().getProperty('LB_SNAP')) resetLeaderboard();
  const snap = JSON.parse(PropertiesService.getScriptProperties().getProperty('LB_SNAP'));
  // المؤشر: يكتمل عند 100 ملف، ولا يصل لنهايته إلا بعد رفع ملف الإنجاز
  const LB_FULL = 100, LB_CAP = 90;
  // مؤشرات الأقسام: ملف الإنجاز 1، أوراق العمل 50، أعمال الطلاب 50، الدورات 20
  const K = role_('t').kinds, SEG = [[K.ach, 1], [K.wrk, 50], [K.stw, 50], [K.crt, 20]];
  const out = lbCompute_().map(p => {
    let w = Math.min(100, Math.round(p.c / LB_FULL * 100));
    if (!p.a) w = Math.min(w, LB_CAP);
    return { n: p.n, w: w, s: SEG.map(x => Math.min(100, Math.round((p.k[x[0]] || 0) / x[1] * 100))), r: p.r, mv: p.c > 0 && snap.r[p.id] ? snap.r[p.id] - p.r : 0, z: p.c > 0 ? 1 : 0 };
  });
  const res = { ok: true, list: out, since: snap.at };
  C.put('lb2', JSON.stringify(res), 120);
  return res;
}


/* ========== تعديل وحذف المعلم لملفاته ========== */
function ownRow_(s, r, url) {
  if (role_(s.r).open) throw new Error('غير مسموح.');
  const sh = ss_().getSheetByName(role_(s.r).log);
  r = +r;
  if (!sh || !(r >= 2 && r <= sh.getLastRow())) throw new Error('الملف غير موجود، حدّث الصفحة.');
  const v = sh.getRange(r, 1, 1, 9).getDisplayValues()[0];
  if (normId_(v[2]) !== s.id || v[8] !== url) throw new Error('تغيّر السجل، حدّث الصفحة وحاول مرة أخرى.');
  const m = url.match(/\/d\/([\w-]+)/) || url.match(/[?&]id=([\w-]+)/);
  return { sh: sh, r: r, v: v, fid: m ? m[1] : '' };
}

function myDelete(tok, r, url) {
  const s = sess_(tok), lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const o = ownRow_(s, r, url);
    if (o.fid) { try { DriveApp.getFileById(o.fid).setTrashed(true); } catch (e) {} }
    o.sh.deleteRow(o.r);
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().remove('lb2'); } catch (e) {}
  return { ok: true, recent: recent_(s.r, s.id) };
}

function myEdit(tok, r, url, title, desc) {
  const s = sess_(tok);
  title = clean_(title, 120); desc = clean_(desc, 2000);
  if (!title) throw new Error('اكتب العنوان.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const o = ownRow_(s, r, url);
    let nm = o.v[6];
    if (o.fid) {
      try {
        const f = DriveApp.getFileById(o.fid);
        const ext = (nm.match(/\.[a-z0-9]+$/i) || [''])[0], stamp = (nm.match(/^\d{4}-\d{2}-\d{2} \d{4}/) || [''])[0];
        const part = (nm.match(/ \(\d+ من \d+\)(?=\.[a-z0-9]+$)/) || [''])[0];
        nm = (stamp ? stamp + ' - ' : '') + safeName_(title) + part + ext;
        f.setName(nm); f.setDescription(desc ? title + '\n\n' + desc : title);
      } catch (e) {}
    }
    o.sh.getRange(o.r, 5, 1, 3).setValues([[title, desc, nm]]);
    noteDone_(o.sh, o.r);
  } finally { lock.releaseLock(); }
  return { ok: true, recent: recent_(s.r, s.id) };
}

function myMove(tok, r, url, kindKey) {
  const s = sess_(tok), R = role_(s.r), kind = R.kinds[kindKey];
  if (!kind) throw new Error('اختر القسم.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const o = ownRow_(s, r, url);
    if (o.v[3] === kind) return { ok: true, recent: recent_(s.r, s.id) };
    if (o.fid) {
      const f = DriveApp.getFileById(o.fid);
      if (PDF_ONLY_.indexOf(kindKey) >= 0 && f.getMimeType() !== 'application/pdf') throw new Error(kind + ' يقبل ملفات PDF فقط.');
      f.moveTo(sub_(personFolder_(s), kind));
    }
    o.sh.getRange(o.r, 4).setValue(kind);
    noteDone_(o.sh, o.r);
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().remove('lb2'); } catch (e) {}
  return { ok: true, recent: recent_(s.r, s.id) };
}

function noteDone_(sh, r) {
  try { if (sh.getRange(r, 10).getDisplayValue()) sh.getRange(r, 12).setValue('عدّلها المعلم ' + Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')); } catch (e) {}
}


/* ========== طلبات المعلمين (صيانة / احتياج / طلب خاص) ========== */
const REQ_HEAD_ = ['التاريخ والوقت', 'اسم المعلم', 'رقم الهوية / الإقامة', 'التخصص / المادة', 'نوع الطلب', 'تفاصيل الطلب', 'الحالة', 'تاريخ الحالة', 'رد الإدارة', 'تاريخ الرد'];
function reqSheet_() {
  const ss = ss_(), R = role_('t');
  let sh = ss.getSheetByName(R.reqSheet);
  if (!sh) {
    sh = ss.insertSheet(R.reqSheet);
    sh.getRange('C:C').setNumberFormat('@');
    sh.appendRow(REQ_HEAD_);
    head_(sh, REQ_HEAD_.length, [140, 200, 120, 140, 100, 420, 110, 130, 360, 130]);
  }
  return sh;
}
function myRequests(tok) {
  const s = sess_(tok);
  if (role_(s.r).open) throw new Error('غير مسموح.');
  const sh = reqSheet_(), n = sh.getLastRow();
  const out = [];
  if (n > 1) sh.getRange(2, 1, n - 1, 10).getDisplayValues().forEach((v, i) => {
    if (v[0] && normId_(v[2]) === s.id) out.push({ r: i + 2, d: v[0], t: v[4], x: v[5], s: v[6], a: v[8], ad: v[9] });
  });
  return { ok: true, list: out.reverse() };
}
function sendRequest(tok, type, det) {
  const s = sess_(tok), R = role_(s.r);
  if (R.open) throw new Error('غير مسموح.');
  type = clean_(type, 30);
  if (R.reqTypes.indexOf(type) < 0) throw new Error('اختر نوع الطلب.');
  det = clean_(det, R.reqMax + 50);
  if (det.length < 5) throw new Error('اكتب تفاصيل الطلب.');
  if (det.length > R.reqMax) throw new Error('التفاصيل أطول من ' + R.reqMax + ' حرف.');
  const C = CacheService.getScriptCache(), k = 'rq_' + s.id + '_' + Utilities.formatDate(new Date(), CFG.TZ, 'yyyyMMdd'), c = +(C.get(k) || 0);
  if (c >= 15) throw new Error('وصلت للحد اليومي من الطلبات (15 طلباً). حاول غداً.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = reqSheet_(), r = sh.getLastRow() + 1;
    sh.getRange(r, 3).setNumberFormat('@');
    sh.getRange(r, 1, 1, 8).setValues([[Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), s.name, s.id, s.sub || '', type, det, 'جديد', '']]);
  } finally { lock.releaseLock(); }
  C.put(k, String(c + 1), 90000);
  return myRequests(tok);
}
