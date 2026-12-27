/**
 * بوابة الرفع والتحميل — ثانوية مستقبل نجران التعليمية
 * Google Apps Script — تطبيق ويب برابطين:
 *   رابط المعلمين: .../exec          (بوابة المعلم)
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
    t: { title: 'بوابة المعلم', sheet: 'المعلمون', log: 'سجل رفع المعلمين', folder: 'المعلمون',
         head: ['اسم المعلم', 'رقم الهوية / الإقامة', 'التخصص / المادة', 'مفعّل (نعم / لا)'],
         kinds: { ach: 'ملف الإنجاز', wrk: 'أوراق العمل والاختبارات', stw: 'أعمال الطلاب التحريرية والعملية', crt: 'شهادات الدورات التدريبية والتطويرية', lic: 'الرخصة المهنية وشواهد التسجيل', tex: 'الأعذار الطبية والرسمية' },
         reqSheet: 'طلبات المعلمين', reqTypes: ['صيانة', 'احتياج', 'طلب خاص'], reqMax: 1500 },
    s: { title: 'بوابة الطالب', open: true, log: 'سجل رفع الطلاب', folder: 'الطلاب',
         head: ['اسم الطالب'],
         grades: ['الأول الثانوي', 'الثاني الثانوي', 'الثالث الثانوي'],
         kinds: { ach: 'ملف الإنجاز', res: 'البحوث', qdr: 'نتائج القدرات العامة والتحصيل الدراسي', exc: 'الأعذار الطبية والرسمية' },
         tests: ['القدرات العامة', 'التحصيل الدراسي'] },
    a: { title: 'بوابة الإداريين', sheet: 'الإداريون', log: 'سجل رفع الإداريين', folder: 'الإداريون',
         head: ['اسم الإداري', 'رقم الهوية / الإقامة', 'العمل / المسمى', 'مفعّل (نعم / لا)', 'رمز الدخول'],
         kinds: {}, reqSheet: 'طلبات الإداريين', reqTypes: ['صيانة', 'احتياج', 'طلب خاص'], reqMax: 1500 }
  },
  MAX_MB: 10,
  OPEN_PER_HOUR: 300,   // أقصى عدد ملفات تُرفع في الساعة من بوابة الطلاب المفتوحة
  TYPES: ['application/pdf', 'image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif'],
  SESSION_MIN: 120,
  TZ: 'Asia/Riyadh'
};
const role_ = r => CFG.ROLES[r === 's' ? 's' : r === 'a' ? 'a' : 't'];
function staffSheet_() { const R = CFG.ROLES.a; let sh = ss_().getSheetByName(R.sheet); if (!sh) { sh = ss_().insertSheet(R.sheet); sh.appendRow(R.head); head_(sh, R.head.length, [200, 140, 180, 110, 120]); sh.getRange('B:B').setNumberFormat('@'); } return sh; }
/* إيقاف الحسابات: جماعي (لكل بوابة) أو فردي — يمنع الدخول ويُخرج الجلسات المفتوحة */
const OFF_MSG = 'تم إيقاف حسابك مؤقتاً، تواصل مع إدارة المدرسة.';
function offMap_() { const C = CacheService.getScriptCache(); let j = C.get('offm'); if (j) { try { return JSON.parse(j); } catch (e) {} }
  const P = PropertiesService.getScriptProperties().getProperties(), o = {}; Object.keys(P).forEach(k => { if (/^(SUSP|OFF)_/.test(k) && P[k]) o[k] = 1; });
  try { C.put('offm', JSON.stringify(o), 60); } catch (e) {} return o; }
function offSet_(k, on) { const P = PropertiesService.getScriptProperties(); if (on) P.setProperty(k, '1'); else P.deleteProperty(k); CacheService.getScriptCache().remove('offm'); }
function offKind_(r) { return r === 'st' ? 's' : r === 'g' ? 'g' : r === 'a' ? 'a' : r === 't' ? 't' : ''; }

/* ========== الإعداد (يُشغَّل مرة واحدة من المحرر) ========== */
/* حماية: دوال الإعداد تعمل من محرر Apps Script فقط (لا يمكن استدعاؤها من صفحات البوابة) */
function ownerOnly_() {
  let a = '', e = '';
  try { a = Session.getActiveUser().getEmail(); e = Session.getEffectiveUser().getEmail(); } catch (x) {}
  if (!a || a !== e) throw new Error('غير مسموح.');
}
function setup() {
  ownerOnly_();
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
  const pp = e && e.parameter && e.parameter.p, r = pp === 's' ? 's' : pp === 'g' ? 'g' : pp === 'a' ? 'a' : 't';
  const t = HtmlService.createTemplateFromFile('Index');
  t.ROLE = r;
  t.APP = e && e.parameter && e.parameter.app === '1' ? '1' : '';
  t.VER = appVer();
  try { t.URL = ScriptApp.getService().getUrl() || ''; } catch (x) { t.URL = ''; }
  return t.evaluate()
    .setTitle(r === 'g' ? 'بوابة ولي الأمر' : role_(r).title)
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
  const v = String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, max);
  // حماية من حقن المعادلات في Google Sheets (نص يبدأ بـ = أو + أو - أو @ يُحفظ كنص)
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
// حدّ للطلبات المتكررة (يمنع إغراق المجلدات والجداول)
function rate_(key, max, sec) {
  const C = CacheService.getScriptCache(), n = +(C.get('rl_' + key) || 0);
  if (n >= max) throw new Error('عدد كبير من العمليات خلال وقت قصير، حاول لاحقاً.');
  C.put('rl_' + key, String(n + 1), sec);
}
function safeName_(s) {
  return String(s).replace(/[\\\/:*?"<>|#%\n\r\t]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90) || 'ملف';
}
function findPerson_(r, id, wantOff) {
  const sh = ss_().getSheetByName(role_(r).sheet);
  if (!sh) return null;
  const n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, 5).getDisplayValues();
  for (const r of v) {
    if (normId_(r[1]) === id && String(r[0]).trim()) {
      if (/^\s*لا\s*$/.test(r[3])) return wantOff ? 'off' : null;
      return { name: String(r[0]).trim(), sub: String(r[2] || '').trim(), code: normCode_(r[4]) };
    }
  }
  return null;
}
/* ===== رمز دخول المعلم (تحدده الإدارة من الموقع — عمود «رمز الدخول» في ورقة المعلمين) ===== */
function normCode_(x) {
  return String(x == null ? '' : x).replace(/[٠-٩]/g, d => String(d.charCodeAt(0) - 1632)).replace(/[۰-۹]/g, d => String(d.charCodeAt(0) - 1776)).replace(/\s+/g, '').toLowerCase().slice(0, 20);
}
function codeFp_(code) {
  return b64u_(Utilities.computeHmacSha256Signature('code|' + code, tkKey_())).slice(0, 10);
}
/* ===== رقم إصدار البوابة — لتنبيه المستخدم بوجود تحديث ===== */
const GS_BUILD = 'g82';
let VER_CACHE_ = '';
function appVer() {
  if (VER_CACHE_) return VER_CACHE_;
  let h = '';
  try { h = HtmlService.createHtmlOutputFromFile('Index').getContent(); } catch (e) {}
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, GS_BUILD + '|' + h, Utilities.Charset.UTF_8);
  VER_CACHE_ = d.map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('').slice(0, 12);
  return VER_CACHE_;
}
/* ===== جلسة دائمة على نفس الجهاز: رمز موقّع لا يتطلب إعادة الدخول ===== */
const DEV_DAYS_ = 365;
function tkKey_() {
  const P = PropertiesService.getScriptProperties();
  let k = P.getProperty('TOK_KEY');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('TOK_KEY', k); }
  return k;
}
function b64u_(b) { return Utilities.base64EncodeWebSafe(b).replace(/=+$/, ''); }
function mkTok_(r, id, c) {
  const p = b64u_(Utilities.newBlob(JSON.stringify({ r: r, id: id, t: Date.now(), c: c || '' })).getBytes());
  return 'd.' + p + '.' + b64u_(Utilities.computeHmacSha256Signature(p, tkKey_()));
}
function sKey_(tok) {
  tok = String(tok || '');
  if (tok.length <= 60) return 's_' + tok;
  return 'sd_' + b64u_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok, Utilities.Charset.UTF_8));
}
function putSess_(tok, o) { CacheService.getScriptCache().put(sKey_(tok), JSON.stringify(o), CFG.SESSION_MIN * 60); }
// إعادة بناء الجلسة من الرمز الموقّع بعد انتهاء الذاكرة المؤقتة — مع التحقق من أن الحساب ما زال قائماً ومفعّلاً
function rebuild_(tok) {
  const m = /^d\.([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(String(tok || ''));
  if (!m || b64u_(Utilities.computeHmacSha256Signature(m[1], tkKey_())) !== m[2]) return null;
  let o; try { o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(m[1] + '==='.slice(0, (4 - m[1].length % 4) % 4))).getDataAsString()); } catch (e) { return null; }
  if (!o || !o.id || Date.now() - (+o.t || 0) > DEV_DAYS_ * 864e5) return null;
  if (o.r === 't' || o.r === 's' || o.r === 'a') { if (role_(o.r).open) return null; const t = findPerson_(o.r, o.id); if (!t || ((o.r === 't' || o.r === 'a') && (!t.code || o.c !== codeFp_(t.code)))) return null; return { id: o.id, name: t.name, sub: t.sub, r: o.r, c: o.c || '' }; }
  if (o.r === 'st') { const st = roster_().filter(x => x.sid === o.id)[0]; return st && st.son ? { id: o.id, name: st.n, r: 'st' } : null; }
  if (o.r === 'g') { const all = roster_().filter(x => x.gid === o.id), kids = all.filter(x => x.gon); if (!kids.length || o.c !== codeFp_('g|' + gCode_(all))) return null; return { id: o.id, name: kids[0].gn, r: 'g', kids: kids.map(k => k.sid), c: o.c }; }
  return null;
}
function sess_(tok, view) {
  const C = CacheService.getScriptCache(), key = tok ? sKey_(tok) : '';
  let raw = key && C.get(key);
  if (!raw && /^d\./.test(String(tok || ''))) { const o = rebuild_(tok); if (o) raw = JSON.stringify(o); }
  if (!raw) throw new Error('انتهت الجلسة، أدخل رقم الهوية أو الإقامة من جديد.');
  C.put(key, raw, CFG.SESSION_MIN * 60);
  const s = JSON.parse(raw);
  { const om = offMap_(), kd = offKind_(s.r); if (kd && (om['SUSP_' + kd] || (s.id && om['OFF_' + s.id]))) throw new Error(OFF_MSG); }
  if ((s.r === 't' || s.r === 'g' || s.r === 'a') && s.id) { const cf = C.get((s.r === 'g' ? 'gc_' : 'tc_') + s.id); if (cf !== null && cf !== (s.c || '')) { C.remove(key); throw new Error('انتهت الجلسة، أدخل رقم الهوية أو الإقامة من جديد.'); } }
  if (!view && (s.r === 'st' || s.r === 'g')) throw new Error('غير مسموح.');
  touch_(s);
  return s;
}
// آخر نشاط للمعلم (لعمود «آخر دخول» في الموقع)
function touch_(s) {
  if (!s || !s.id || (s.r !== 't' && s.r !== 'a')) return;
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
const PDF_ONLY_ = ['ach', 'crt', 'lic'];
const EXT_ = { 'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif' };

/* ========== واجهات تُستدعى من الصفحة ========== */
function guest() {
  const tok = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + tok, JSON.stringify({ id: '', name: '', r: 's' }), CFG.SESSION_MIN * 60);
  return { ok: true, token: tok };
}

function verify(idRaw, r, codeRaw) {
  r = r === 's' ? 's' : r === 'a' ? 'a' : 't';
  if (role_(r).open) return guest();
  const id = normId_(idRaw);
  if (!/^[12]\d{9}$/.test(id)) return { ok: false, msg: 'رقم الهوية أو الإقامة يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' };
  const C = CacheService.getScriptCache();
  const fails = +(C.get('fails') || 0);
  if (fails >= 600) return { ok: false, msg: 'محاولات كثيرة غير صحيحة. حاول بعد 10 دقائق.' };
  if (r !== 's') { const om = offMap_(); if (om['SUSP_' + r] || om['OFF_' + id]) return { ok: false, msg: OFF_MSG }; if (findPerson_(r, id, 1) === 'off') return { ok: false, msg: OFF_MSG }; }
  const t = findPerson_(r, id);
  if (!t) {
    C.put('fails', String(fails + 1), 600);
    return { ok: false, msg: 'رقم الهوية أو الإقامة غير مسجّل في ' + role_(r).title + '. تواصل مع إدارة المدرسة.' };
  }
  let cf = '';
  if (r === 't' || r === 'a') {
    if (!t.code) return { ok: false, msg: 'لم تُحدِّد إدارة المدرسة رمز دخول لحسابك بعد. تواصل مع الإدارة لاستلام رمز الدخول.' };
    const fk = 'tf_' + id, tf = +(C.get(fk) || 0);
    if (tf >= 5) return { ok: false, msg: 'محاولات كثيرة غير صحيحة لرمز الدخول. حاول بعد 15 دقيقة.' };
    if (normCode_(codeRaw) !== t.code) { C.put(fk, String(tf + 1), 900); C.put('fails', String(fails + 1), 600); return { ok: false, msg: normCode_(codeRaw) ? 'رمز الدخول غير صحيح. تأكد منه أو تواصل مع إدارة المدرسة.' : 'أدخل رمز الدخول الذي تسلّمته من إدارة المدرسة.' }; }
    C.remove(fk); cf = codeFp_(t.code);
  }
  const tok = mkTok_(r, id, cf);
  putSess_(tok, { id: id, name: t.name, sub: t.sub, r: r, c: cf });
  touch_({ id: id, r: r });
  return { ok: true, token: tok, name: t.name, sub: t.sub, recent: recent_(r, id) };
}

function myUploads(tok) {
  const s = sess_(tok);
  return { ok: true, recent: recent_(s.r, s.id) };
}

function upload(tok, meta, f) {
  const s = sess_(tok);
  // المعلم: رفع غير محدود العدد (حجم كل ملف ما زال محدوداً) — الحد يبقى لغير المعلمين فقط
  if (s.r !== 't') { rate_('up_' + (s.id || String(tok).slice(-16)), 40, 3600); rate_('up_all', 600, 3600); }
  meta = meta || {};
  const R = role_(s.r);
  const kind = R.kinds[meta.kind];
  if (!kind) throw new Error('اختر نوع الرفع.');
  let title = clean_(meta.title, 120);
  if (!title && !R.open) throw new Error('اكتب العنوان.');
  if (!title) title = clean_(String(f && f.name || 'ملف').replace(/\.[^.]+$/, ''), 80) || 'ملف';
  let sname = '', grade = '', sid = '';
  let me = null;
  if (R.open && meta.stok) { try { const ss = sess_(meta.stok, 1); if (ss.r === 'st') me = roster_().filter(x => x.sid === ss.id)[0] || null; } catch (e) {} }
  if (R.open && me) {
    sname = me.n; grade = me.g; sid = me.sid;
    if (meta.kind === 'qdr') {
      const tt = clean_(meta.test, 40);
      if ((R.tests || []).indexOf(tt) < 0) throw new Error('اختر نوع الاختبار: القدرات العامة أو التحصيل الدراسي.');
      const sc = +normId_(meta.score);
      if (!(sc >= 1 && sc <= 100)) throw new Error('اختر الدرجة من 1 إلى 100.');
      title = 'نتيجة ' + tt + ' — الدرجة ' + sc; meta.desc = 'الدرجة: ' + sc;
    }
    if (meta.kind === 'exc') { title = clean_(meta.title, 120); if (title.length < 3) throw new Error('اكتب نوع العذر.'); }
  } else if (R.open) {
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
    const nc = Math.min(13, sh.getMaxColumns());
    const v = sh.getRange(n - k + 1, 1, k, nc).getDisplayValues();
    // «إعادة ضبط مؤشر الإنجاز والملفات المرفوعة»: ما رُفع قبلها يختفي من حساب المعلم فقط ويبقى في الجدول والدرايف وعند الإدارة
    const from = r === 't' ? lbFrom_() : 0, raw = from ? sh.getRange(n - k + 1, 1, k, 1).getValues() : null;
    const out = [];
    for (let j = v.length - 1; j >= 0; j--) {
      // الملف المخفي (العمود ١٣ = «نعم») لا يظهر في قائمة المعلم فقط، ويبقى في الجدول والمجلد وعند الإدارة
      if (nc >= 13 && String(v[j][12]).trim() === 'نعم') continue;
      if (from) { const x = raw[j][0], ts = x instanceof Date ? x.getTime() : Date.parse(String(x).replace(' ', 'T') + ':00+03:00'); if (!(ts >= from)) continue; }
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
  ownerOnly_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'dailyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(DIGEST_HOUR).inTimezone(CFG.TZ).create();
  const P = PropertiesService.getScriptProperties(), ss = ss_();
  ['t', 's'].forEach(r => { const sh = ss.getSheetByName(role_(r).log); P.setProperty('DG_' + r, String(sh ? sh.getLastRow() : 1)); });
  Logger.log('✅ تم تفعيل الملخص اليومي، يصل إلى: ' + (DIGEST_TO || Session.getEffectiveUser().getEmail()));
}

function dailyDigest() {
  // يعمل مرة واحدة كل 20 ساعة على الأكثر (يمنع استدعاءه المتكرر من خارج المؤقّت)
  { const P0 = PropertiesService.getScriptProperties(), last = +(P0.getProperty('DG_LAST') || 0); if (Date.now() - last < 20 * 3600e3) return; P0.setProperty('DG_LAST', String(Date.now())); }
  try { resetLeaderboard_(); } catch (e) {}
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
  ownerOnly_();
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
    const CK = CacheService.getScriptCache(), bad = +(CK.get('badkey') || 0);
    // المفتاح الصحيح يمر دائماً؛ الحظر المؤقت يطال المحاولات الخاطئة فقط (لا يُقفل الموقع على الإدارة)
    if (!K || q.key !== K) { if (bad >= 30) return out({ ok: false, error: 'محاولات كثيرة، حاول بعد 10 دقائق' }); CK.put('badkey', String(bad + 1), 600); return out({ ok: false, error: 'مفتاح الإدارة غير صحيح' }); }
    const ss = ss_(), T = q.role === 'a' ? staffSheet_() : ss.getSheetByName(role_('t').sheet);
    if (q.action === 'roster') {
      const PP = PropertiesService.getScriptProperties().getProperties();
      return out({ ok: true, now: Date.now(), rows: roster_(true).map(x => ({ g: x.g, sec: x.sec, n: x.n, sid: x.sid, gid: x.gid, gn: x.gn, gp: x.gp ? '••••' + x.gp.slice(-4) : '', gc: x.gc || '', son: x.son, gon: x.gon, ls: +(PP['LST_' + x.sid] || 0), lg: +(PP['LSG_' + x.gid] || 0) })) });
    }
    if (q.action === 'guardianCode') {
      const gid = normId_(q.gid), code = normId_(q.code);
      if (!/^[12]\d{9}$/.test(gid)) return out({ ok: false, error: 'ولي الأمر غير موجود' });
      if (code && !/^\d{4,8}$/.test(code)) return out({ ok: false, error: 'الرمز السري من 4 إلى 8 أرقام.' });
      const L = roster_(true).filter(x => x.gid === gid);
      if (!L.length) return out({ ok: false, error: 'ولي الأمر غير موجود، حدّث الصفحة' });
      const sh = trkSh_(TRK.ROSTER, TRK.RHEAD, []);
      sh.getRange('J:J').setNumberFormat('@');
      L.forEach(x => sh.getRange(x.r, 10).setValue(code));
      const NL = roster_(true).filter(x => x.gid === gid), eff = gCode_(NL);
      // تغيير الرمز يُخرج ولي الأمر من أجهزته ويطلب الرمز الجديد
      try { CacheService.getScriptCache().put('gc_' + gid, eff ? codeFp_('g|' + eff) : '#none', 21600); } catch (e) {}
      return out({ ok: true, code: code });
    }
    if (q.action === 'rosterImport') {
      const rows = Array.isArray(q.rows) ? q.rows.slice(0, 3000) : [], bad = [], clean = [];
      rows.forEach((x, i) => {
        const g = clean_(x[0], 40), sec = clean_(x[1], 20), n = clean_(x[2], 120).replace(/\s+/g, ' '), sid = normId_(x[3]), gid = normId_(x[4]), gn = clean_(x[5], 120).replace(/\s+/g, ' '), gp = normId_(x[6]);
        if (!g || !sec || n.split(' ').length < 2 || !/^[12]\d{9}$/.test(sid)) { bad.push(i + 1); return; }
        if (gid && !/^[12]\d{9}$/.test(gid)) { bad.push(i + 1); return; }
        clean.push([g, sec, n, sid, gid, gn, gp.replace(/^966/, '0')]);
      });
      if (!clean.length) return out({ ok: false, error: 'لا توجد صفوف صحيحة. تأكد من ترتيب الأعمدة: الصف، الشعبة، اسم الطالب، هوية الطالب، هوية ولي الأمر، اسم ولي الأمر، جوال ولي الأمر.', bad: bad });
      const lock = LockService.getScriptLock(); lock.waitLock(30000);
      let add = 0, upd = 0;
      try {
        const sh = trkSh_(TRK.ROSTER, TRK.RHEAD, [110, 70, 220, 120, 120, 200, 120, 90, 90]);
        sh.getRange('D:E').setNumberFormat('@'); sh.getRange('G:G').setNumberFormat('@');
        const cur = roster_(true), at = {}; cur.forEach(x => at[x.sid] = x.r);
        const seen = {};
        clean.forEach(c => {
          if (seen[c[3]]) return; seen[c[3]] = 1;
          if (at[c[3]]) { sh.getRange(at[c[3]], 1, 1, 7).setValues([c]); upd++; }
          else { const r = sh.getLastRow() + 1; sh.getRange(r, 1, 1, 9).setNumberFormat('@').setValues([c.concat(['نعم', 'نعم'])]); at[c[3]] = r; add++; }
        });
      } finally { lock.releaseLock(); }
      roster_(true);
      return out({ ok: true, add: add, upd: upd, bad: bad });
    }
    if (q.action === 'deleteTeacher') {
      const r = +q.r, row = T && r >= 2 && r <= T.getLastRow() ? T.getRange(r, 1, 1, 2).getDisplayValues()[0] : null;
      if (!row || normId_(row[1]) !== normId_(q.id)) return out({ ok: false, error: 'المعلم غير موجود، حدّث الصفحة' });
      T.deleteRow(r);
      return out({ ok: true });
    }
    if (q.action === 'lbInfo') {
      const f = lbFrom_();
      return out({ ok: true, from: f ? Utilities.formatDate(new Date(f), CFG.TZ, 'yyyy-MM-dd HH:mm') : '' });
    }
    if (q.action === 'lbReset') {
      if (q.confirm !== 'تجديد') return out({ ok: false, error: 'لم يتم التأكيد' });
      const st = trkSh_('إعدادات البوابة', ['الإعداد', 'القيمة'], [160, 500]); st.getRange(3, 1, 1, 2).setValues([['بداية احتساب مؤشر الإنجاز', Date.now()]]); st.getRange(3, 2).setNumberFormat('0');
      CacheService.getScriptCache().remove('lb2');
      try { resetLeaderboard_(); } catch (e) {}
      return out({ ok: true, from: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm') });
    }
    if (q.action === 'mgrSig') {
      const sh = trkSh_('إعدادات البوابة', ['الإعداد', 'القيمة'], [160, 500]);
      if (sh.getRange(2, 1).getDisplayValue() !== 'توقيع مدير المدرسة') sh.getRange(2, 1).setValue('توقيع مدير المدرسة');
      if ('sig' in q) { const sg = String(q.sig || ''); if (sg && (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(sg) || sg.length > 48000)) return out({ ok: false, error: 'صورة التوقيع غير صالحة أو كبيرة' }); sh.getRange(2, 2).setValue(sg); }
      return out({ ok: true, sig: String(sh.getRange(2, 2).getValue() || '') });
    }
    if (q.action === 'qList') {
      const SI = {}; try { const S = staffSheet_(), n2 = S.getLastRow(); if (n2 > 1) S.getRange(2, 2, n2 - 1, 1).getDisplayValues().forEach(x => SI[normId_(x[0])] = 1); } catch (e) {}
      return out({ ok: true, list: qaRows_().filter(x => q.role === 'a' ? SI[x.tid] : !SI[x.tid]).reverse() });
    }
    if (q.action === 'qAdd') {
      const tid = normId_(q.tid), type = QA_TYPES.indexOf(q.type) >= 0 ? q.type : 'تنبيه', subj = clean_(q.subj, 150), body = clean_(q.body, 4000), from = clean_(q.from, 120) || 'مدير المدرسة';
      if (!/^[12]\d{9}$/.test(tid)) return out({ ok: false, error: 'اختر المعلم.' });
      if (subj.length < 3) return out({ ok: false, error: 'اكتب موضوع ' + type + '.' });
      if (body.length < 5) return out({ ok: false, error: 'اكتب نص ' + type + '.' });
      const t = findPerson_(q.role === 'a' ? 'a' : 't', tid) || {};
      const nmR = T.getLastRow() > 1 ? T.getRange(2, 1, T.getLastRow() - 1, 2).getDisplayValues().filter(x => normId_(x[1]) === tid)[0] : null;
      const tn = t.name || (nmR ? String(nmR[0]).trim() : '');
      if (!tn) return out({ ok: false, error: 'المعلم غير موجود.' });
      const sh = qaSheet_(), lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const r = sh.getLastRow() + 1, no = String(r - 1);
        sh.getRange(r, 1, 1, 9).setValues([[Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), no, tid, tn, type, subj, body, from, 'جديدة']]);
        return out({ ok: true, r: r, no: no });
      } finally { lock.releaseLock(); }
    }
    if (q.action === 'qDelete') {
      const sh = qaSheet_(), r = +q.r;
      if (r < 2 || r > sh.getLastRow() || sh.getRange(r, 2).getDisplayValue() !== String(q.no)) return out({ ok: false, error: 'السجل تغيّر، حدّث الصفحة' });
      sh.getRange(r, 1, 1, 13).clearContent();
      return out({ ok: true });
    }
    if (q.action === 'leaves') {
      const sh = lvSheet_(q.role), n = sh.getLastRow();
      return out({ ok: true, list: n > 1 ? sh.getRange(2, 1, n - 1, 12).getDisplayValues().map((x, i) => [i + 2].concat(x)).filter(x => x[1]).reverse() : [] });
    }
    if (q.action === 'leaveSet' || q.action === 'leaveDelete') {
      const sh = lvSheet_(q.role), r = +q.r;
      if (r < 2 || r > sh.getLastRow() || sh.getRange(r, 1).getDisplayValue() !== String(q.d || '')) return out({ ok: false, error: 'الطلب تغيّر، حدّث الصفحة' });
      if (q.action === 'leaveDelete') sh.getRange(r, 1, 1, 12).clearContent();
      else { const st = ['بانتظار الموافقة', 'معتمد', 'مرفوض', 'تم الاطلاع'].indexOf(q.s) >= 0 ? q.s : 'تم الاطلاع', a = clean_(q.a, 500);
        sh.getRange(r, 10, 1, 3).setValues([[st, a, Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]); }
      return out({ ok: true });
    }
    if (q.action === 'gmsgs') {
      const sh = gmSheet_(), n = sh.getLastRow();
      return out({ ok: true, list: n > 1 ? sh.getRange(2, 1, n - 1, 11).getDisplayValues().map((x, i) => [i + 2].concat(x)).filter(x => x[2]).reverse() : [] });
    }
    if (q.action === 'gmsgReply' || q.action === 'gmsgDelete' || q.action === 'gmsgStatus') {
      const sh = gmSheet_(), r = +q.r;
      if (r < 2 || r > sh.getLastRow() || sh.getRange(r, 1).getDisplayValue() !== String(q.d || '')) return out({ ok: false, error: 'الرسالة تغيّرت، حدّث الصفحة' });
      if (q.action === 'gmsgDelete') sh.getRange(r, 1, 1, 11).clearContent();
      else if (q.action === 'gmsgStatus') sh.getRange(r, 8).setValue(clean_(q.s, 20));
      else { const a = clean_(q.a, 1000); sh.getRange(r, 8, 1, 3).setValues([['تم الرد', a, a ? Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm') : '']]); }
      return out({ ok: true });
    }
    if (q.action === 'attDay') return out(attDay_());
    if (q.action === 'psetGet') {
      const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]), n = sh.getLastRow(), cnt = {};
      if (n > 1) sh.getRange(2, 2, n - 1, 1).getDisplayValues().forEach(x => { if (x[0]) cnt[x[0]] = (cnt[x[0]] || 0) + 1; });
      return out({ ok: true, pset: pset_(), years: TRK.YEARS, terms: terms_(), subj: subjCfg_().subj, types: Object.keys(TRK.SCHEME), archive: cnt, msgFrom: msFrom_() });
    }
    if (q.action === 'psetSave' || q.action === 'newTerm') {
      const year = yearNorm_(q.year), term = terms_().indexOf(q.term) >= 0 ? q.term : '', start = /^\d{4}-\d{2}-\d{2}$/.test(q.start || '') ? q.start : '';
      if (!year || !term || !start) return out({ ok: false, error: 'اختر العام الدراسي والفصل الدراسي وتاريخ أول يوم من الأسبوع الأول.' });
      if (new Date(start + 'T12:00:00Z').getUTCDay() !== 0) return out({ ok: false, error: 'تاريخ أول يوم من الأسبوع يجب أن يكون يوم أحد.' });
      const P = PropertiesService.getScriptProperties(), old = pset_();
      P.setProperties({ SET_YEAR: year, SET_TERM: term, SET_START: start });
      // فصل دراسي جديد: صندوق الوارد يبدأ من جديد (الرسائل السابقة تبقى في الجدول للأرشيف)
      if (q.action === 'newTerm' || (old.term && (old.term !== term || old.year !== year))) P.setProperty('MSG_FROM', Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'));
      return out({ ok: true, pset: pset_() });
    }
    if (q.action === 'termAdd') {
      const nm = clean_(q.name, 30).replace(/^الفصل\s*(الدراسي)?\s*/, '');
      if (nm.length < 2) return out({ ok: false, error: 'اكتب اسم الفصل الدراسي (مثال: الثالث).' });
      const o = subjCfg_(); if (o.terms.indexOf(nm) >= 0) return out({ ok: false, error: 'هذا الفصل موجود.' });
      o.terms.push(nm); ['الأول', 'الثاني', 'الثالث'].forEach(g => { o.subj[g + '|' + nm] = o.subj[g + '|' + nm] || []; });
      subjCfgSave_(o); return out({ ok: true, terms: o.terms, subj: o.subj });
    }
    if (q.action === 'subjEdit') {
      // op: add (name,type) | ren (i,name,type) — key = «الصف|الفصل»
      const o = subjCfg_(), key = String(q.sk || ''), kp = key.split('|');
      if (['الأول', 'الثاني', 'الثالث'].indexOf(kp[0]) < 0 || o.terms.indexOf(kp[1]) < 0) return out({ ok: false, error: 'الصف أو الفصل غير صحيح.' });
      const L = o.subj[key] = o.subj[key] || [], nm = clean_(q.name, 60).replace(/\s+/g, ' '), ty = TRK.SCHEME[q.type] ? q.type : '';
      if (nm.length < 2) return out({ ok: false, error: 'اكتب اسم المادة.' });
      if (q.op === 'add') {
        if (!ty) return out({ ok: false, error: 'اختر نوع التقويم.' });
        if (L.some(x => x[0] === nm)) return out({ ok: false, error: 'المادة موجودة في هذه القائمة.' });
        L.push([nm, ty]); subjCfgSave_(o); return out({ ok: true, subj: o.subj });
      }
      if (q.op === 'ren') {
        const i = +q.i; if (!(i >= 0 && i < L.length)) return out({ ok: false, error: 'المادة غير موجودة، حدّث الصفحة.' });
        const old = L[i][0]; if (nm !== old && L.some(x => x[0] === nm)) return out({ ok: false, error: 'يوجد مادة بهذا الاسم.' });
        L[i] = [nm, ty || L[i][1]]; subjCfgSave_(o);
        let moved = 0;
        if (nm !== old) {
          // نقل السجلات السابقة للاسم الجديد: إعدادات المعلمين وسجل المتابعة والواجبات لنفس الصف والفصل
          const lock = LockService.getScriptLock(); lock.waitLock(20000);
          try {
            const csh = trkSh_(TRK.CFGS, ['هوية المعلم', 'اسم المعلم', 'الإعداد', 'آخر تحديث'], [120, 200, 500, 140]), cn = csh.getLastRow();
            if (cn > 1) csh.getRange(2, 3, cn - 1, 1).getValues().forEach((v, j) => { let cf; try { cf = JSON.parse(v[0]); } catch (e) { return; } if (!cf) return; let ch = 0;
              const fx = (A, term) => (A || []).forEach(z => { if (z.subj === old && gradeKey_(z.g) === kp[0] && String(term || '').split(' — ')[0] === kp[1]) { z.subj = nm; z.type = L[i][1]; ch = 1; } });
              fx(cf.classes, cf.term); Object.keys(cf.byTerm || {}).forEach(k => fx(cf.byTerm[k], k.split('|')[0]));
              if (ch) csh.getRange(j + 2, 3).setValue(JSON.stringify(cf)); });
            const dsh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]), dn = dsh.getLastRow();
            if (dn > 1) { const V = dsh.getRange(2, 1, dn - 1, 7).getValues(); V.forEach((x, j) => { if (x[5] === old && gradeKey_(x[3]) === kp[0] && String(x[1]).split(' — ')[0] === kp[1]) { dsh.getRange(j + 2, 6, 1, 2).setValues([[nm, L[i][1]]]); moved++; } }); }
          } finally { lock.releaseLock(); }
        }
        return out({ ok: true, subj: o.subj, moved: moved });
      }
      return out({ ok: false, error: 'عملية غير معروفة.' });
    }
    if (q.action === 'trkAsgGet') {
      const P = pset_(), R = roster_(), G = {};
      R.forEach(x => { if (!x.g) return; (G[x.g] = G[x.g] || {}); G[x.g][x.sec] = 1; });
      const grades = Object.keys(G).sort().map(g => ({ g: g, secs: Object.keys(G[g]).sort((a, b) => a.localeCompare(b, 'ar', { numeric: true })) }));
      const subj = {}; grades.forEach(x => subj[x.g] = P.term ? subjFor_(x.g, P.term) : []);
      const sh = trkSh_(TRK.CFGS, ['هوية المعلم', 'اسم المعلم', 'الإعداد', 'آخر تحديث'], [120, 200, 500, 140]), n = sh.getLastRow(), asg = {};
      if (n > 1) sh.getRange(2, 1, n - 1, 3).getDisplayValues().forEach(v => { const id = normId_(v[0]); if (!id) return; try { const cf = psetApply_(JSON.parse(v[2])); asg[id] = (cf && cf.classes) || []; } catch (e) {} });
      return out({ ok: true, pset: P, grades: grades, subj: subj, asg: asg });
    }
    if (q.action === 'trkAsgSet') {
      const P = pset_(); if (!P.term) return out({ ok: false, error: 'اضبط إعدادات البوابات (العام والفصل الدراسي) أولاً.' });
      const tid = normId_(q.tid), tn = (T.getLastRow() > 1 ? T.getRange(2, 1, T.getLastRow() - 1, 2).getDisplayValues() : []).filter(x => normId_(x[1]) === tid)[0];
      if (!tid || !tn) return out({ ok: false, error: 'المعلم غير موجود.' });
      const secs = {}; roster_().forEach(x => { if (x.g) secs[x.g + '|' + x.sec] = 1; });
      const seen = {}, cls = [];
      (q.classes || []).slice(0, 60).forEach(z => {
        const g = clean_(z.g, 40), sec = clean_(z.sec, 20), subj = clean_(z.subj, 60), m = subjFor_(g, P.term).filter(y => y.subj === subj)[0];
        if (!m || !secs[g + '|' + sec]) return; const k = g + '|' + sec + '|' + subj; if (seen[k]) return; seen[k] = 1;
        cls.push({ g: g, sec: sec, subj: subj, type: m.type });
      });
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const sh = trkSh_(TRK.CFGS, ['هوية المعلم', 'اسم المعلم', 'الإعداد', 'آخر تحديث'], [120, 200, 500, 140]);
        const cur = trkCfg_(tid), old = cur.cfg || {}, row = cur.row || sh.getLastRow() + 1;
        const o = { year: P.year, term: P.term, period: old.period || TRK.PERIODS[0], classes: cls, byTerm: old.byTerm || {}, adm: 1 };
        o.byTerm[P.term + '|' + P.year] = cls;
        sh.getRange(row, 1).setNumberFormat('@');
        sh.getRange(row, 1, 1, 4).setValues([[tid, String(tn[0]).trim(), JSON.stringify(o), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]);
      } finally { lock.releaseLock(); }
      return out({ ok: true, classes: cls });
    }
    if (q.action === 'trkPurgeManual') {
      // حذف المواد التي أدخلها المعلمون يدوياً (غير الموجودة في قائمة مواد الصف للفصل) من إعداداتهم ومن سجل المتابعة
      const ok = (g, term, subj) => subjFor_(g, String(term || '').split(' — ')[0]).some(z => z.subj === subj);
      const csh = trkSh_(TRK.CFGS, ['هوية المعلم', 'اسم المعلم', 'الإعداد', 'آخر تحديث'], [120, 200, 500, 140]), cn = csh.getLastRow(), rmC = [];
      const dsh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]), dn = dsh.getLastRow(), rmD = [];
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        if (cn > 1) csh.getRange(2, 1, cn - 1, 3).getDisplayValues().forEach((v, i) => { let cf; try { cf = JSON.parse(v[2]); } catch (e) { return; } if (!cf) return; let ch = 0;
          const fx = (L, term) => (L || []).filter(z => { const k = ok(z.g, term, z.subj); if (!k) { rmC.push(v[1] + ': ' + z.subj + ' — ' + z.g + ' ' + z.sec); ch = 1; } return k; });
          cf.classes = fx(cf.classes, cf.term); Object.keys(cf.byTerm || {}).forEach(k => cf.byTerm[k] = fx(cf.byTerm[k], k.split('|')[0]));
          if (ch && q.apply) csh.getRange(i + 2, 3).setValue(JSON.stringify(cf)); });
        if (dn > 1) dsh.getRange(2, 1, dn - 1, 6).getDisplayValues().forEach((x, i) => { if (x[0] && !ok(x[3], x[1], x[5])) rmD.push({ r: i + 2, s: x[5] + ' — ' + x[3] + ' ' + x[4] + ' (' + x[1] + ')' }); });
        if (q.apply) rmD.slice().reverse().forEach(z => dsh.deleteRow(z.r));
      } finally { lock.releaseLock(); }
      const uniq = a => { const m = {}; a.forEach(x => m[x] = (m[x] || 0) + 1); return Object.keys(m).map(k => k + (m[k] > 1 ? ' ×' + m[k] : '')); };
      return out({ ok: true, applied: !!q.apply, cfg: uniq(rmC), data: uniq(rmD.map(z => z.s)), dataRows: rmD.length });
    }
    if (q.action === 'suspGet') { const om = offMap_(); return out({ ok: true, t: !!om.SUSP_t, a: !!om.SUSP_a, s: !!om.SUSP_s, g: !!om.SUSP_g }); }
    if (q.action === 'suspSet') { const k = ['t', 'a', 's', 'g'].indexOf(q.kind) >= 0 ? q.kind : ''; if (!k) return out({ ok: false, error: 'نوع غير صحيح' }); offSet_('SUSP_' + k, !!q.on); return out({ ok: true }); }
    if (q.action === 'msgList') {
      const r = ['t', 's', 'g', 'a'].indexOf(q.role) >= 0 ? q.role : 't', fr = msFrom_(), L = msRows_().filter(x => x.role === r && (!fr || x.ts >= fr));
      return out({ ok: true, from: fr, sent: L.filter(x => x.from === 'admin').reverse().slice(0, 200), inbox: L.filter(x => x.to === 'admin').reverse().slice(0, 300) });
    }
    if (q.action === 'msgAdd') {
      const r = ['t', 's', 'g', 'a'].indexOf(q.role) >= 0 ? q.role : '', t = clean_(q.text, 1500);
      if (!r || t.length < 3) return out({ ok: false, error: 'اكتب نص الرسالة.' });
      const ids = q.to === '*' ? '*' : (Array.isArray(q.to) ? q.to : []).map(normId_).filter(x => /^[12]\d{9}$/.test(x)).slice(0, 2000).join(',');
      if (!ids) return out({ ok: false, error: 'اختر المستلمين.' });
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try { const sh = msSheet_(), row = sh.getLastRow() + 1; sh.getRange(row, 1, 1, 10).setNumberFormat('@').setValues([['m' + Date.now().toString(36) + Math.floor(Math.random() * 1e4).toString(36), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), 'admin', 'إدارة المدرسة', r, ids, t, '', '', ids === '*' ? 'الجميع' : ids.split(',').length + ' مستلم']]); }
      finally { lock.releaseLock(); }
      return out({ ok: true });
    }
    if (q.action === 'msgReply' || q.action === 'msgDelete') {
      const x = msRows_().filter(z => z.id === String(q.id))[0]; if (!x) return out({ ok: false, error: 'الرسالة غير موجودة، حدّث الصفحة' });
      const sh = msSheet_();
      if (q.action === 'msgDelete') sh.deleteRow(x.r);
      else { const t = clean_(q.text, 1500); if (t.length < 2) return out({ ok: false, error: 'اكتب الرد.' }); sh.getRange(x.r, 8, 1, 2).setValues([[t, Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]); }
      return out({ ok: true });
    }
    if (q.action === 'attSet') return out(attSet_(q));
    if (q.action === 'trkSummary') {
      const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]), n = sh.getLastRow();
      const TN = {}; if (T && T.getLastRow() > 1) T.getRange(2, 1, T.getLastRow() - 1, 2).getDisplayValues().forEach(x => TN[normId_(x[1])] = x[0]);
      const PP = PropertiesService.getScriptProperties().getProperties(), rows = [], AG = {}, EV = {};
      if (n > 1) sh.getRange(2, 1, n - 1, 10).getDisplayValues().forEach((x, i) => {
        let d = {}; try { d = JSON.parse(x[8] || '{}'); } catch (e) {}
        let c = 0, neg = 0, notes = 0; const D = d.d || {};
        Object.keys(D).forEach(sid => Object.keys(D[sid] || {}).forEach(k => { const v = D[sid][k];
          if (+x[7] === 0) { if (v !== '' && v != null) c++; return; }
          if (!v || typeof v !== 'object') return;
          ['p', 'h', 'w', 'b'].forEach(f => { if (v[f] !== '' && v[f] != null) { c++; if (f === 'b' ? v[f] !== 'ok' : v[f] === 0) neg++; } });
          if (v.n) notes++;
          const a = AG[sid] = AG[sid] || { pos: 0, p0: 0, h0: 0, w0: 0, talk: 0, mess: 0, sleep: 0, nt: 0, subj: {} };
          ['p', 'h', 'w'].forEach(f => { if (v[f] === 1) a.pos++; else if (v[f] === 0) a[f + '0']++; });
          if (v.b === 'ok') a.pos++; else if (v.b) a[v.b] = (a[v.b] || 0) + 1;
          if (v.n) a.nt++; a.subj[x[5]] = 1; }));
        if (+x[7] > 0) { d.up = String(x[9] || '').slice(0, 10); Object.keys(D).forEach(sid => { (EV[sid] = EV[sid] || []).push.apply(EV[sid], trkEvents_(d, sid)); }); }
        rows.push({ r: i + 2, tid: normId_(x[0]), tn: TN[normId_(x[0])] || x[0], term: x[1], per: x[2], g: x[3], sec: x[4], subj: x[5], type: x[6], wk: +x[7], from: (d.m || {}).from || '', c: c, neg: neg, nt: notes, up: x[9] });
      });
      const pr = {}; prRows_().forEach(x => pr[x.tid] = (pr[x.tid] || 0) + 1);
      const RS = {}; roster_().forEach(z => RS[z.sid] = z);
      const L = Object.keys(AG).filter(k => RS[k]).map(k => { const a = AG[k], z = RS[k], bn = a.talk + a.mess + a.sleep, b = trkBadge_(EV[k] || []);
        return { sid: k, n: z.n, g: z.g, sec: z.sec, pos: a.pos, bn: bn, talk: a.talk, mess: a.mess, sleep: a.sleep, p0: a.p0, h0: a.h0, w0: a.w0, nt: a.nt, ns: Object.keys(a.subj).length, badge: b.st }; });
      const top = (f, mn) => L.filter(x => f(x) >= mn).sort((a, b) => f(b) - f(a)).slice(0, 15);
      const ins = { pos: top(x => x.pos, 5), beh: top(x => x.bn, 2), hw: top(x => x.h0, 2), part: top(x => x.p0, 2), badges: L.filter(x => x.badge === 'on' || x.badge === 'warn').map(x => ({ n: x.n, g: x.g, sec: x.sec, st: x.badge })), total: L.length };
      return out({ ok: true, rows: rows, praise: pr, ins: ins });
    }
    if (q.action === 'trkRow') {
      const sh = ss.getSheetByName(TRK.DATA), r = +q.r;
      if (!sh || r < 2 || r > sh.getLastRow()) return out({ ok: false, error: 'السجل غير موجود، حدّث الصفحة' });
      const x = sh.getRange(r, 1, 1, 10).getDisplayValues()[0];
      if (normId_(x[0]) !== normId_(q.tid)) return out({ ok: false, error: 'السجل تغيّر، حدّث الصفحة' });
      let d = {}; try { d = JSON.parse(x[8] || '{}'); } catch (e) {}
      const studs = roster_().filter(z => z.g === x[3] && z.sec === x[4]).map(z => ({ sid: z.sid, n: z.n })).sort((a, b) => a.n.localeCompare(b.n, 'ar'));
      return out({ ok: true, r: r, wk: +x[7], type: x[6], data: d, students: studs });
    }
    if (q.action === 'trkFix') {
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const sh = ss.getSheetByName(TRK.DATA), r = +q.r;
        if (!sh || r < 2 || r > sh.getLastRow()) return out({ ok: false, error: 'السجل غير موجود، حدّث الصفحة' });
        const x = sh.getRange(r, 1, 1, 10).getDisplayValues()[0];
        if (normId_(x[0]) !== normId_(q.tid)) return out({ ok: false, error: 'السجل تغيّر، حدّث الصفحة' });
        let d = {}; try { d = JSON.parse(x[8] || '{}'); } catch (e) {}
        d.d = d.d || {};
        if (q.all) { if (+x[7] === 0) d.d = {}; else d = { m: d.m || {}, d: {} }; }
        else if (+x[7] === 0) {
          const sid = normId_(q.sid);
          if (!d.d[sid] || !(q.f in d.d[sid])) return out({ ok: false, error: 'لا توجد درجة لحذفها' });
          delete d.d[sid][q.f]; if (!Object.keys(d.d[sid]).length) delete d.d[sid];
        }
        else {
          const sid = normId_(q.sid), cell = (d.d[sid] || {})[q.day];
          if (!cell) return out({ ok: false, error: 'لا يوجد إدخال لحذفه' });
          if (q.f) delete cell[q.f]; else delete d.d[sid][q.day];
          if (d.d[sid] && d.d[sid][q.day] && !Object.keys(d.d[sid][q.day]).length) delete d.d[sid][q.day];
          if (d.d[sid] && !Object.keys(d.d[sid]).length) delete d.d[sid];
        }
        sh.getRange(r, 9, 1, 2).setValues([[JSON.stringify(d), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]);
        return out({ ok: true, data: d });
      } finally { lock.releaseLock(); }
    }
    if (q.action === 'trkPraise') {
      const tid = normId_(q.tid), msg = clean_(q.msg, 300);
      if (!tid || msg.length < 3) return out({ ok: false, error: 'اكتب رسالة التعزيز' });
      const sh = prSheet_(), r = sh.getLastRow() + 1; sh.getRange(r, 1, 1, 4).setNumberFormat('@').setValues([[Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), tid, msg, '']]);
      return out({ ok: true, n: prRows_().filter(x => x.tid === tid).length });
    }
    if (q.action === 'guardianDelete') {
      const gid = normId_(q.gid), L = roster_(true).filter(z => z.gid === gid);
      if (!gid || !L.length) return out({ ok: false, error: 'ولي الأمر غير موجود، حدّث الصفحة' });
      const sh = ss.getSheetByName(TRK.ROSTER);
      L.forEach(x => sh.getRange(x.r, 5, 1, 3).setValues([['', '', '']]));
      roster_(true);
      return out({ ok: true, n: L.length });
    }
    if (q.action === 'rosterEdit') {
      // تعديل صف الطالب وولي أمره كاملاً من الإدارة
      const osid = normId_(q.sid), x = q.row || {};
      const g = clean_(x.g, 40), sec = clean_(x.sec, 20).replace(/^شعبة\s*/, ''), n = clean_(x.n, 120).replace(/\s+/g, ' '), sid = normId_(x.sid), gid = normId_(x.gid), gn = clean_(x.gn, 120).replace(/\s+/g, ' '), gp = normId_(x.gp).replace(/^966/, '0');
      if (!g || !sec || n.split(' ').length < 2) return out({ ok: false, error: 'أكمل الصف والشعبة واسم الطالب (ثنائي على الأقل).' });
      if (!/^[12]\d{9}$/.test(sid)) return out({ ok: false, error: 'هوية الطالب 10 أرقام تبدأ بـ 1 أو 2.' });
      if (gid && !/^[12]\d{9}$/.test(gid)) return out({ ok: false, error: 'هوية ولي الأمر 10 أرقام تبدأ بـ 1 أو 2.' });
      if (gp && !/^0?5\d{8}$/.test(gp)) return out({ ok: false, error: 'جوال ولي الأمر غير صحيح (05xxxxxxxx).' });
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const L = roster_(true), me = L.filter(z => z.sid === osid)[0];
        if (!me) return out({ ok: false, error: 'الطالب غير موجود، حدّث الصفحة' });
        if (sid !== osid && L.some(z => z.sid === sid)) return out({ ok: false, error: 'هوية الطالب الجديدة مسجّلة لطالب آخر.' });
        const sh = ss.getSheetByName(TRK.ROSTER);
        const cur = sh.getRange(me.r, 1, 1, 7).getDisplayValues()[0];
        const phone = gp || (gid && gid === normId_(cur[4]) ? normId_(cur[6]) : '');
        sh.getRange(me.r, 1, 1, 7).setNumberFormat('@').setValues([[g, sec, n, sid, gid, gn, phone]]);
        // بيانات ولي الأمر (الاسم والجوال) تتوحد لكل أبنائه
        if (gid) L.forEach(z => { if (z.r !== me.r && z.gid === gid) { if (gn) sh.getRange(z.r, 6).setValue(gn); if (gp) sh.getRange(z.r, 7).setNumberFormat('@').setValue(phone); } });
      } finally { lock.releaseLock(); }
      roster_(true);
      return out({ ok: true });
    }
    if (q.action === 'teacherEdit') {
      const r = +q.r, row = T && r >= 2 && r <= T.getLastRow() ? T.getRange(r, 1, 1, 2).getDisplayValues()[0] : null;
      if (!row || normId_(row[1]) !== normId_(q.id)) return out({ ok: false, error: 'المعلم غير موجود، حدّث الصفحة' });
      const name = clean_(q.name, 120).replace(/\s+/g, ' '), nid = normId_(q.nid), sb = clean_(q.sb, 80);
      if (name.split(' ').length < 2) return out({ ok: false, error: 'اكتب اسم المعلم (الاسم الأول واسم الأب على الأقل).' });
      if (!/^[12]\d{9}$/.test(nid)) return out({ ok: false, error: 'رقم الهوية أو الإقامة يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' });
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const n = T.getLastRow(), ids = T.getRange(2, 2, n - 1, 1).getDisplayValues().map(x => normId_(x[0]));
        if (ids.some((v, i) => v === nid && i + 2 !== r)) return out({ ok: false, error: 'هذا الرقم مسجّل لمعلم آخر.' });
        T.getRange(r, 2).setNumberFormat('@');
        T.getRange(r, 1, 1, 3).setValues([[name, nid, sb]]);
        // تغيير الهوية يُخرج المعلم من جلساته القديمة
        if (nid !== normId_(row[1])) { try { CacheService.getScriptCache().put('tc_' + normId_(row[1]), '#none', 21600); } catch (e) {} }
      } finally { lock.releaseLock(); }
      return out({ ok: true });
    }
    if (q.action === 'rosterActive' || q.action === 'rosterDelete') {
      const sid = normId_(q.sid), x = roster_(true).filter(z => z.sid === sid)[0];
      if (!x) return out({ ok: false, error: 'الطالب غير موجود، حدّث الصفحة' });
      const sh = ss.getSheetByName(TRK.ROSTER);
      if (q.action === 'rosterDelete') sh.deleteRow(x.r);
      else { sh.getRange(x.r, q.who === 'g' ? 9 : 8).setValue(q.on ? 'نعم' : 'لا'); if (q.who !== 'g') offSet_('OFF_' + sid, !q.on); }
      roster_(true);
      return out({ ok: true });
    }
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
      if (!String(T.getRange(1, 5).getDisplayValue()).trim()) T.getRange(1, 5).setValue('رمز الدخول').setFontWeight('bold');
      const v = n > 1 ? T.getRange(2, 1, n - 1, 5).getDisplayValues() : [];
      const PP = PropertiesService.getScriptProperties().getProperties();
      return out({ ok: true, now: Date.now(), rows: v.map((x, i) => { const id = normId_(x[1]); return { r: i + 2, n: x[0], id: id, sb: x[2], on: !/^\s*لا\s*$/.test(x[3]), code: String(x[4] || '').trim(), ls: +(PP['LS_' + id] || 0) }; }).filter(x => x.n || x.id) });
    }
    if (q.action === 'setTeacherCode') {
      const r = +q.r, row = T && r >= 2 && r <= T.getLastRow() ? T.getRange(r, 1, 1, 2).getDisplayValues()[0] : null;
      if (!row || normId_(row[1]) !== normId_(q.id)) return out({ ok: false, error: 'المعلم غير موجود، حدّث الصفحة' });
      const code = normCode_(q.code);
      if (code && !/^[0-9a-z]{4,12}$/.test(code)) return out({ ok: false, error: 'رمز الدخول من 4 إلى 12 حرفاً أو رقماً إنجليزياً (بدون مسافات).' });
      if (!String(T.getRange(1, 5).getDisplayValue()).trim()) T.getRange(1, 5).setValue('رمز الدخول').setFontWeight('bold');
      T.getRange(r, 5).setNumberFormat('@').setValue(code);
      // تغيير الرمز أو مسحه يُخرج المعلم من أجهزته فوراً (الجلسات القديمة لا تُقبل)
      try { CacheService.getScriptCache().put('tc_' + normId_(row[1]), code ? codeFp_(code) : '#none', 21600); } catch (e) {}
      return out({ ok: true, code: code });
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
      const sh = reqSheet_(q.role), n = sh.getLastRow();
      const v = n > 1 ? sh.getRange(2, 1, n - 1, 10).getDisplayValues().map((x, i) => [i + 2].concat(x)).filter(x => x[1]) : [];
      return out({ ok: true, list: v.reverse() });
    }
    if (q.action === 'reqStatus' || q.action === 'reqDelete' || q.action === 'reqReply') {
      const sh = reqSheet_(q.role), r = +q.r;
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
      try { const id = normId_(T.getRange(r, 2).getDisplayValue()); if (id) offSet_('OFF_' + id, !q.on); } catch (e) {}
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
  // نقطة الصفر: ما رُفع قبل «تجديد المؤشرات» من الإدارة لا يُحتسب
  const from = lbFrom_();
  const ACH = role_('t').kinds.ach, NOLB = [role_('t').kinds.lic, role_('t').kinds.tex];
  if (nl > 1) { const raw = L.getRange(2, 1, nl - 1, 1).getValues(); L.getRange(2, 1, nl - 1, 4).getDisplayValues().forEach((r, i) => {
    const p = by[normId_(r[2])]; if (!p || NOLB.indexOf(r[3]) >= 0) return;
    if (from) { const v = raw[i][0], ts = v instanceof Date ? v.getTime() : Date.parse(String(v).replace(' ', 'T') + ':00+03:00'); if (!(ts >= from)) return; }
    p.c++; if (r[0] > since) p.d++; if (r[3] === ACH) p.a++; p.k[r[3]] = (p.k[r[3]] || 0) + 1;
  }); }
  people.sort((a, b) => b.c - a.c || a.n.localeCompare(b.n, 'ar'));
  people.forEach((p, i) => p.r = i + 1);
  return people;
}

// نقطة الصفر لمؤشر الإنجاز (تُحفظ في «إعدادات البوابة» B3 حتى تتمكن الإدارة من تجديدها من الموقع)
function lbFrom_() { try { const sh = ss_().getSheetByName('إعدادات البوابة'); return sh ? (+sh.getRange(3, 2).getValue() || 0) : 0; } catch (e) { return 0; } }
// نقطة البداية لأسهم الترتيب: تُحفظ الآن ثم تتجدد يومياً مع الملخص المسائي
function resetLeaderboard_() {
  const ppl = lbCompute_(), m = {};
  ppl.forEach(p => m[p.id] = p.r);
  PropertiesService.getScriptProperties().setProperty('LB_SNAP', JSON.stringify({ at: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), r: m }));
  CacheService.getScriptCache().remove('lb2');
  Logger.log('✅ بدأ احتساب حركة الترتيب من الآن');
}

function leaderboard(tok) {
  // مؤشرات الإنجاز تظهر للمعلمين بعد الدخول فقط
  const s = sess_(tok); if (s.r !== 't') throw new Error('غير مسموح.');
  const C = CacheService.getScriptCache(), hit = C.get('lb2');
  if (hit) return JSON.parse(hit);
  if (!PropertiesService.getScriptProperties().getProperty('LB_SNAP')) resetLeaderboard_();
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

/** إخفاء ملف من قائمة المعلم فقط: لا يحذف الملف ولا يغيّر ما تراه الإدارة */
function myHide(tok, r, url) {
  const s = sess_(tok), lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const o = ownRow_(s, r, url);
    if (o.sh.getMaxColumns() < 13) o.sh.insertColumnsAfter(o.sh.getMaxColumns(), 13 - o.sh.getMaxColumns());
    if (!o.sh.getRange(1, 13).getDisplayValue()) {
      o.sh.getRange(1, 13).setValue('مخفي عند المعلم').setFontWeight('bold').setBackground('#0f5e57').setFontColor('#ffffff').setHorizontalAlignment('center');
    }
    o.sh.getRange(o.r, 13).setValue('نعم');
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
function reqSheet_(r) {
  const ss = ss_(), R = role_(r === 'a' ? 'a' : 't');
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
  const sh = reqSheet_(s.r), n = sh.getLastRow();
  const out = [];
  if (n > 1) sh.getRange(2, 1, n - 1, 10).getDisplayValues().forEach((v, i) => {
    if (v[0] && normId_(v[2]) === s.id) out.push({ r: i + 2, d: v[0], t: v[4], x: v[5], s: v[6], a: v[8], ad: v[9] });
  });
  return { ok: true, list: out.reverse() };
}
function sendRequest(tok, type, det) {
  rate_('rq_' + String(tok).slice(-16), 20, 3600);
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
    const sh = reqSheet_(s.r), r = sh.getLastRow() + 1;
    sh.getRange(r, 3).setNumberFormat('@');
    sh.getRange(r, 1, 1, 8).setValues([[Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), s.name, s.id, s.sub || '', type, det, 'جديد', '']]);
  } finally { lock.releaseLock(); }
  C.put(k, String(c + 1), 90000);
  return myRequests(tok);
}

/* =====================================================================
 * سجل متابعة الطلاب — المعلم يُدخل، والطالب وولي الأمر يتابعون، والإدارة تتحكم
 * ===================================================================== */
const TRK = {
  ROSTER: 'الطلاب وأولياء الأمور',
  RHEAD: ['الصف', 'الشعبة', 'اسم الطالب', 'هوية الطالب', 'هوية ولي الأمر', 'اسم ولي الأمر', 'جوال ولي الأمر', 'الطالب مفعّل', 'ولي الأمر مفعّل'],
  CFGS: 'إعداد متابعة المعلمين',
  DATA: 'سجل المتابعة',
  DHEAD: ['هوية المعلم', 'الفصل', 'الفترة', 'الصف', 'الشعبة', 'المادة', 'النوع', 'الأسبوع', 'البيانات', 'آخر تحديث'],
  TERMS: ['الأول', 'الثاني'], YEARS: Array.from({ length: 14 }, (_, i) => String(1447 + i).replace(/\d/g, d => '٠١٢٣٤٥٦٧٨٩'[d]) + ' هـ'), PERIODS: ['الأولى', 'الثانية'], TYPES: ['تكويني', 'ختامي'],
  // توزيع الدرجات
  SCHEME: {
    'تكويني': [['p', 'المشاركة', 10, 0], ['w', 'أوراق العمل', 10, 0], ['h', 'الواجبات', 10, 0], ['b', 'السلوك', 10, 0], ['r', 'البحوث والمشاريع', 20, 0], ['q', 'الاختبارات القصيرة', 40, 0]],
    'ختامي': [['p', 'المشاركة', 10, 0], ['h', 'الواجبات', 10, 0], ['w', 'أوراق العمل', 10, 0], ['b', 'السلوك', 10, 0], ['t', 'الاختبارات الفترية', 20, 0]]
  }
};
function trkSh_(name, head, widths) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); head_(sh, head.length, widths || head.map(() => 120)); }
  return sh;
}
function roster_(force) {
  const C = CacheService.getScriptCache();
  if (!force) { const c = C.get('roster'); if (c) return JSON.parse(c); }
  const sh = trkSh_(TRK.ROSTER, TRK.RHEAD, [110, 70, 220, 120, 120, 200, 120, 90, 90]);
  sh.getRange('D:E').setNumberFormat('@'); sh.getRange('G:G').setNumberFormat('@');
  const n = sh.getLastRow();
  if (!String(sh.getRange(1, 10).getDisplayValue()).trim()) { sh.getRange(1, 10).setValue('الرمز السري لولي الأمر').setFontWeight('bold'); sh.getRange('J:J').setNumberFormat('@'); }
  const L = n > 1 ? sh.getRange(2, 1, n - 1, 10).getDisplayValues().map((x, i) => ({
    r: i + 2, g: x[0].trim(), sec: x[1].trim(), n: x[2].trim(), sid: normId_(x[3]), gid: normId_(x[4]), gn: x[5].trim(), gp: normId_(x[6]),
    son: !/^\s*لا\s*$/.test(x[7]), gon: !/^\s*لا\s*$/.test(x[8]), gc: normId_(x[9]) })).filter(x => x.sid) : [];
  try { C.put('roster', JSON.stringify(L), 120); } catch (e) {}
  return L;
}
// الرمز السري لولي الأمر: ما تحدده الإدارة، وإلا فالافتراضي آخر 4 أرقام من جواله
function gCode_(kids) { const k = kids.filter(x => x.gc)[0]; return k ? k.gc : String((kids[0] || {}).gp || '').slice(-4); }
function trkTeacher_(tok) {
  const s = sess_(tok);
  if (s.r !== 't') throw new Error('هذه الخدمة للمعلمين فقط.');
  return s;
}

/* ===================== ضبط إعدادات البوابات (من الإدارة) =====================
   العام الدراسي + الفصل الدراسي + تاريخ أول يوم من الأسبوع الأول — تسري على البوابات الثلاث */
const SUBJ_ = {
  'الأول|الأول': [['القرآن الكريم وتفسيره', 'تكويني'], ['الرياضيات', 'ختامي'], ['اللغة الإنجليزية', 'ختامي'], ['الكيمياء', 'ختامي'], ['الأحياء', 'ختامي'], ['التقنية الرقمية', 'تكويني'], ['الكفايات اللغوية', 'ختامي'], ['التفكير الناقد', 'تكويني'], ['التربية الصحية والبدنية', 'تكويني']],
  'الأول|الثاني': [['المعرفة المالية', 'تكويني'], ['الرياضيات', 'ختامي'], ['اللغة الإنجليزية', 'ختامي'], ['الحديث', 'تكويني'], ['علم البيئة', 'ختامي'], ['التقنية الرقمية', 'تكويني'], ['الكفايات اللغوية', 'ختامي'], ['الفيزياء', 'ختامي'], ['التربية الصحية والبدنية', 'تكويني'], ['التربية المهنية', 'تكويني'], ['الدراسات الاجتماعية', 'ختامي']],
  'الثاني|الأول': [['الرياضيات', 'ختامي'], ['اللغة الإنجليزية', 'ختامي'], ['الكيمياء', 'ختامي'], ['الأحياء', 'ختامي'], ['التاريخ', 'تكويني'], ['الكفايات اللغوية', 'ختامي'], ['الفيزياء', 'ختامي']],
  'الثاني|الثاني': [['الرياضيات', 'ختامي'], ['اللغة الإنجليزية', 'ختامي'], ['التوحيد', 'تكويني'], ['الأحياء', 'ختامي'], ['التقنية الرقمية', 'تكويني'], ['الكيمياء', 'ختامي'], ['الفنون', 'تكويني'], ['اللياقة والثقافة الصحية', 'تكويني']],
  'الثالث|الأول': [['الرياضيات', 'ختامي'], ['اللغة الإنجليزية', 'ختامي'], ['الكيمياء', 'ختامي'], ['علوم الأرض والفضاء', 'ختامي'], ['التقنية الرقمية', 'تكويني'], ['التصميم الرقمي', 'تكويني'], ['المهارات الإدارية', 'تكويني'], ['الفيزياء', 'ختامي'], ['التربية الصحية والبدنية', 'تكويني'], ['البحث ومصادر المعلومات', 'تكويني']],
  'الثالث|الثاني': [['الرياضيات', 'ختامي'], ['اللغة الإنجليزية', 'ختامي'], ['الفقه', 'تكويني'], ['علوم الأرض والفضاء', 'ختامي'], ['الدراسات الأدبية', 'تكويني'], ['التصميم الرقمي', 'تكويني'], ['المهارات الإدارية', 'تكويني'], ['الفيزياء', 'ختامي'], ['الدراسات النفسية والاجتماعية', 'ختامي'], ['المواطنة الرقمية', 'تكويني'], ['الجغرافيا', 'تكويني'], ['المهارات الحياتية', 'تكويني']]
};
function gradeKey_(g) { g = String(g || ''); return /الثالث|3|٣/.test(g) ? 'الثالث' : /الثاني|2|٢/.test(g) ? 'الثاني' : /الأول|الاول|1|١/.test(g) ? 'الأول' : ''; }
/* قوائم المواد والفصول قابلة للتعديل من الإدارة (تُحفظ في SUBJ_CFG)، والافتراضي SUBJ_ و TRK.TERMS */
let SUBJ_C_ = null;
function subjCfg_() {
  if (SUBJ_C_) return SUBJ_C_;
  let o = null; try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('SUBJ_CFG') || 'null'); } catch (e) {}
  o = o || {}; o.terms = Array.isArray(o.terms) && o.terms.length ? o.terms : TRK.TERMS.slice(); o.subj = o.subj || JSON.parse(JSON.stringify(SUBJ_));
  return (SUBJ_C_ = o);
}
function subjCfgSave_(o) { PropertiesService.getScriptProperties().setProperty('SUBJ_CFG', JSON.stringify({ terms: o.terms, subj: o.subj })); SUBJ_C_ = o; try { CacheService.getScriptCache().remove('roster'); } catch (e) {} }
function terms_() { return subjCfg_().terms; }
// توحيد كتابة العام الدراسي (أرقام عربية + «هـ») حتى لا تتفرق سجلات الفصل بسبب اختلاف الكتابة
function yearNorm_(y) { y = clean_(y, 30).replace(/[0-9]/g, d => '٠١٢٣٤٥٦٧٨٩'[d]).replace(/[۰-۹]/g, d => '٠١٢٣٤٥٦٧٨٩'['۰۱۲۳۴۵۶۷۸۹'.indexOf(d)]).replace(/\s*(هـ|ه)\.?\s*$/, '').trim(); return /^[٠-٩]{4}$/.test(y) ? y + ' هـ' : y; }
function subjFor_(g, term) { return (subjCfg_().subj[gradeKey_(g) + '|' + term] || []).map(x => ({ subj: x[0], type: x[1] })); }
function pset_() { const P = PropertiesService.getScriptProperties(); return { year: P.getProperty('SET_YEAR') || '', term: P.getProperty('SET_TERM') || '', start: P.getProperty('SET_START') || '' }; }
function wkStart_(start, w) { if (!/^\d{4}-\d{2}-\d{2}$/.test(start || '') || !(w >= 1)) return ''; const d = new Date(start + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + 7 * (w - 1)); return d.toISOString().slice(0, 10); }
function trkCfg_(tid) {
  const sh = trkSh_(TRK.CFGS, ['هوية المعلم', 'اسم المعلم', 'الإعداد', 'آخر تحديث'], [120, 200, 500, 140]);
  sh.getRange('A:A').setNumberFormat('@');
  const n = sh.getLastRow();
  if (n > 1) { const v = sh.getRange(2, 1, n - 1, 3).getDisplayValues(); for (let i = 0; i < v.length; i++) if (normId_(v[i][0]) === tid) { try { return { row: i + 2, cfg: psetApply_(JSON.parse(v[i][2])) }; } catch (e) { return { row: i + 2, cfg: null }; } } }
  return { row: 0, cfg: null };
}
// الفصل والعام يُثبَّتان من إعدادات الإدارة (لا يغيّرهما المعلم)؛ ويُحفظ إعداد كل فصل منفصلاً
function psetApply_(c) { if (!c) return c; const P = pset_(); if (!P.term) return c;
  const k = P.term + '|' + P.year; c.byTerm = c.byTerm || {};
  if (c.term && (c.term + '|' + (c.year || '')) !== k && !c.byTerm[c.term + '|' + (c.year || '')]) c.byTerm[c.term + '|' + (c.year || '')] = c.classes || [];
  c.classes = c.byTerm[k] || (c.term === P.term && (c.year || '') === P.year ? c.classes : []) || [];
  c.year = P.year; c.term = P.term; c.period = c.period || TRK.PERIODS[0]; c.fixed = 1; return c; }
/** بيانات البداية: إعداد المعلم + الصفوف والشعب المسجلة */
function trkInit(tok) {
  const s = trkTeacher_(tok);
  const R = roster_(), G = {};
  R.forEach(x => { if (!x.g) return; (G[x.g] = G[x.g] || {}); G[x.g][x.sec] = (G[x.g][x.sec] || 0) + 1; });
  const grades = Object.keys(G).sort().map(g => ({ g: g, secs: Object.keys(G[g]).sort((a, b) => a.localeCompare(b, 'ar', { numeric: true })).map(sec => ({ sec: sec, n: G[g][sec] })) }));
  const P = pset_(), subj = {}; grades.forEach(x => subj[x.g] = subjFor_(x.g, P.term));
  let cfg = trkCfg_(s.id).cfg; if (!cfg && P.term) cfg = { year: P.year, term: P.term, period: TRK.PERIODS[0], classes: [], fixed: 1 };
  return { ok: true, cfg: cfg, grades: grades, terms: terms_(), years: TRK.YEARS, periods: TRK.PERIODS, scheme: TRK.SCHEME, sub: s.sub || '', pset: P, subj: subj };
}
function trkSaveCfg(tok, cfg) {
  const s = trkTeacher_(tok);
  cfg = cfg || {};
  const P = pset_(), old = trkCfg_(s.id).cfg;
  if (P.term) throw new Error('تُسند الصفوف والشعب والمواد من إدارة المدرسة.');
  let term = terms_().indexOf(cfg.term) >= 0 ? cfg.term : '', per = TRK.PERIODS.indexOf(cfg.period) >= 0 ? cfg.period : '';
  let year = clean_(cfg.year, 30);
  if (P.term) { term = P.term; year = P.year; per = (old && old.period) || per || TRK.PERIODS[0]; }
  if (!per) per = TRK.PERIODS[0];
  if (!year || !term) throw new Error('اختر العام الدراسي والفصل الدراسي.');
  const seen = {}, cls = [];
  (cfg.classes || []).slice(0, 40).forEach(c => {
    const g = clean_(c.g, 40), sec = clean_(c.sec, 20); let subj = clean_(c.subj, 60).replace(/\s+/g, ' '), type = TRK.TYPES.indexOf(c.type) >= 0 ? c.type : '';
    if (P.term) { const L = subjFor_(g, P.term), m = L.filter(z => z.subj === subj)[0], o = m ? null : ((old && old.classes) || []).filter(z => z.g === g && z.sec === sec && z.subj === subj)[0]; if (!m && !o) return; type = m ? m.type : o.type; }
    if (!g || !sec || !subj || !type) return;
    const k = [g, sec, subj].join('|');
    if (seen[k]) return; seen[k] = 1;
    cls.push({ g: g, sec: sec, subj: subj, type: type });
  });
  if (!cls.length) throw new Error('أضف صفاً وشعبة ومادة واحدة على الأقل.');
  const out = { year: year, term: term, period: per, classes: cls };
  if (P.term) { out.byTerm = (old && old.byTerm) || {}; out.byTerm[P.term + '|' + P.year] = cls; }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = trkSh_(TRK.CFGS, ['هوية المعلم', 'اسم المعلم', 'الإعداد', 'آخر تحديث'], [120, 200, 500, 140]);
    const cur = trkCfg_(s.id), row = cur.row || sh.getLastRow() + 1;
    sh.getRange(row, 1).setNumberFormat('@');
    sh.getRange(row, 1, 1, 4).setValues([[s.id, s.name, JSON.stringify(out), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]);
  } finally { lock.releaseLock(); }
  return { ok: true, cfg: trkCfg_(s.id).cfg };
}
function trkClassOf_(tid, ci) {
  const c = trkCfg_(tid).cfg;
  if (!c || !c.classes || !c.classes[ci]) throw new Error('هذا الصف غير موجود في إعدادك، حدّث الصفحة.');
  return { cfg: c, cl: c.classes[ci] };
}
// صفوف السجل لهذا المعلم/الصف/المادة في الفصل والفترة الحاليين
function trkRows_(sh, tid, cfg, cl) {
  const n = sh.getLastRow(), out = {};
  if (n < 2) return out;
  const v = sh.getRange(2, 1, n - 1, 8).getDisplayValues();
  for (let i = 0; i < v.length; i++) {
    const x = v[i];
    if (normId_(x[0]) === tid && x[1] === termKey_(cfg) && x[2] === cfg.period && x[3] === cl.g && x[4] === cl.sec && x[5] === cl.subj) out[+x[7]] = i + 2;
  }
  return out;
}
function trkStudents_(cl) {
  return roster_().filter(x => x.g === cl.g && x.sec === cl.sec).map(x => ({ sid: x.sid, n: x.n }))
    .sort((a, b) => a.n.localeCompare(b.n, 'ar'));
}
function trkScore_(weeks, sid, scheme) {
  // المقام = عدد الحصص التي سجّل فيها المعلم هذا البند لأي طالب في الشعبة؛ ما لم يُسجَّل للطالب لا يُحسب له إيجاباً
  const held = {}, pos = {};
  Object.keys(weeks).forEach(w => {
    if (+w < 1) return;
    const D = weeks[w].d || {}, mine = D[sid] || {};
    for (let day = 0; day < 5; day++) {
      ['p', 'h', 'w', 'b'].forEach(c => {
        const any = Object.keys(D).some(k => { const v = (D[k] || {})[day]; return v && v[c] != null && v[c] !== ''; });
        if (!any) return;
        held[c] = (held[c] || 0) + 1;
        const v = (mine[day] || {})[c];
        if (c === 'b' ? v === 'ok' : v === 1 || v === '1') pos[c] = (pos[c] || 0) + 1;
      });
    }
  });
  const man = ((weeks[0] || {}).d || {})[sid] || {}, res = {};
  let tot = 0, any = false;
  scheme.forEach(s => {
    let val = null;
    if (s[3]) { if (held[s[0]]) val = Math.round(s[2] * (pos[s[0]] || 0) / held[s[0]] * 10) / 10; }
    else if (man[s[0]] !== undefined && man[s[0]] !== '') val = Math.max(0, Math.min(s[2], +man[s[0]] || 0));
    res[s[0]] = val;
    if (val != null) { tot += val; any = true; }
  });
  res.total = any ? Math.round(tot * 10) / 10 : null;
  return res;
}
/** فتح صف: الطلاب + بيانات أسبوع + الدرجات */
function trkClass(tok, ci, week) {
  const s = trkTeacher_(tok), o = trkClassOf_(s.id, +ci);
  week = Math.max(1, Math.min(20, +week || 1));
  const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]);
  const rows = trkRows_(sh, s.id, o.cfg, o.cl), W = {};
  Object.keys(rows).forEach(w => { try { W[w] = JSON.parse(sh.getRange(rows[w], 9).getValue() || '{}'); } catch (e) { W[w] = {}; } });
  const studs = trkStudents_(o.cl), scheme = TRK.SCHEME[o.cl.type];
  const scores = {}; studs.forEach(x => scores[x.sid] = trkScore_(W, x.sid, scheme));
  const weeks = {}; Object.keys(W).forEach(w => { if (+w > 0) weeks[w] = (W[w].m || {}); });
  const all = {}; Object.keys(W).forEach(w => { if (+w > 0) all[w] = W[w]; });
  return { ok: true, cfg: o.cfg, cl: o.cl, ci: +ci, week: week, students: studs, data: W[week] || { m: {}, d: {} }, all: all, manual: (W[0] || {}).d || {}, gp: ((W[0] || {}).m || {}).gp || '', scores: scores, scheme: scheme, weeks: weeks };
}
/** السجل الكامل لكل الأسابيع — للمعاينة والطباعة والتحميل */
function trkFull(tok, ci) {
  const s = trkTeacher_(tok), o = trkClassOf_(s.id, +ci);
  const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]);
  const rows = trkRows_(sh, s.id, o.cfg, o.cl), W = {};
  Object.keys(rows).forEach(w => { try { W[w] = JSON.parse(sh.getRange(rows[w], 9).getValue() || '{}'); } catch (e) { W[w] = {}; } });
  const studs = trkStudents_(o.cl), scheme = TRK.SCHEME[o.cl.type], scores = {};
  studs.forEach(x => scores[x.sid] = trkScore_(W, x.sid, scheme));
  return { ok: true, teacher: s.name, cfg: o.cfg, cl: o.cl, students: studs, weeks: W, scores: scores, scheme: scheme, at: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm') };
}
/** حفظ تلقائي: patch = {m:{from,to}} أو {sid,day,v:{p,h,w,b,n}} أو {sid,man:{r,q,t}} */
function trkSave(tok, ci, week, patch) {
  const s = trkTeacher_(tok), o = trkClassOf_(s.id, +ci);
  week = +week; if (!(week >= 0 && week <= 20)) throw new Error('رقم الأسبوع غير صحيح.');
  patch = patch || {};
  const studs = {}; trkStudents_(o.cl).forEach(x => studs[x.sid] = 1);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]);
    const rows = trkRows_(sh, s.id, o.cfg, o.cl);
    let row = rows[week], data = { m: {}, d: {} };
    if (row) { try { data = JSON.parse(sh.getRange(row, 9).getValue() || '{}'); } catch (e) {} data.m = data.m || {}; data.d = data.d || {}; }
    const old_ = JSON.parse(JSON.stringify(data.d || {}));
    if (patch.m) { data.m.from = clean_(patch.m.from, 20); data.m.to = clean_(patch.m.to, 20); }
    if (patch.m) data.m.gf = /^\d{4}-\d{2}-\d{2}$/.test(patch.m.gf || '') ? patch.m.gf : '';
    { const ps = pset_(), gf = wkStart_(ps.start, week); if (gf) { data.m.gf = gf; data.m.auto = 1; } }
    if ('gp' in patch && week === 0) data.m.gp = ['الأولى', 'الثانية'].indexOf(patch.gp) >= 0 ? patch.gp : '';
    if (Array.isArray(patch.bulk) && week > 0) patch.bulk.slice(0, 200).forEach(x => {
      const id = normId_(x.sid), day = +x.day; if (!studs[id] || !(day >= 0 && day <= 4)) return;
      data.d[id] = data.d[id] || {}; const cur = data.d[id][day] || {}, v = x.v || {};
      ['p', 'h', 'w'].forEach(c => { if (c in v) cur[c] = v[c] === '' || v[c] == null ? '' : (+v[c] ? 1 : 0); });
      if ('b' in v) cur.b = ['ok', 'talk', 'mess', 'sleep'].indexOf(v.b) >= 0 ? v.b : '';
      data.d[id][day] = cur;
    });
    const sid = normId_(patch.sid);
    if (sid) {
      if (!studs[sid]) throw new Error('الطالب ليس في هذه الشعبة.');
      data.d[sid] = data.d[sid] || {};
      if (patch.man && week === 0) {
        const sc = TRK.SCHEME[o.cl.type];
        Object.keys(patch.man).forEach(k => { const d = sc.filter(z => z[0] === k && !z[3])[0]; if (!d) return; const v = String(patch.man[k]).trim();
          data.d[sid][k] = v === '' ? '' : Math.max(0, Math.min(d[2], Math.round((+v || 0) * 10) / 10)); });
      } else if (patch.v && week > 0) {
        const day = +patch.day; if (!(day >= 0 && day <= 4)) throw new Error('اليوم غير صحيح.');
        const v = patch.v, cur = data.d[sid][day] || {};
        ['p', 'h', 'w'].forEach(c => { if (c in v) cur[c] = v[c] === '' || v[c] == null ? '' : (+v[c] ? 1 : 0); });
        if ('b' in v) cur.b = ['ok', 'talk', 'mess', 'sleep'].indexOf(v.b) >= 0 ? v.b : '';
        if ('n' in v) cur.n = clean_(v.n, 300);
        data.d[sid][day] = cur;
      }
    }
    const vals = [s.id, termKey_(o.cfg), o.cfg.period, o.cl.g, o.cl.sec, o.cl.subj, o.cl.type, week, JSON.stringify(data), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')];
    if (!row) { row = sh.getLastRow() + 1; sh.getRange(row, 1).setNumberFormat('@'); }
    sh.getRange(row, 1, 1, 10).setValues([vals]);
    try { trkNotify_(old_, data.d, o.cl, week); } catch (e) {}
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function attSet_(q) {
  const out = o => o;
      const T = attToday_(), sid = normId_(q.sid), st = ATT_ST[q.st] ? q.st : '', z = roster_().filter(x => x.sid === sid)[0];
      if (!z) return out({ ok: false, error: 'الطالب غير موجود' });
      if (['الجمعة', 'السبت'].indexOf(T.dow) >= 0 && st) return out({ ok: false, error: 'اليوم إجازة نهاية الأسبوع.' });
      // التأخر التلقائي: الوقت يُسجَّل من ساعة الخادم بتوقيت السعودية لحظة التأكيد، ويبقى ثابتاً بعد ذلك
      const autoT = st === 'late' && q.auto ? Utilities.formatDate(new Date(), CFG.TZ, 'HH:mm') : '';
      let t = st === 'late' ? (autoT || (/^(0?[6-9]|1[01]):[0-5]\d$/.test(String(q.t || '')) ? String(q.t) : '')) : '';
      if (autoT) { const old = attRows_().filter(x => x.sid === sid && x.d === T.iso)[0]; if (old && old.st === ATT_ST.late && old.t) return out({ ok: true, date: T.iso, t: old.t, kept: true }); }
      if (st === 'late' && !t) return out({ ok: false, error: 'أدخل وقت الحضور — لا يُحسب التأخر بدون وقت (من 6:00 إلى 11:59).' });
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const sh = attSheet_(), ex = attRows_().filter(x => x.sid === sid && x.d === T.iso)[0];
        const vals = [T.iso, T.dow, sid, z.n, z.g, z.sec, st ? ATT_ST[st] : '', t, clean_(q.by, 60), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')];
        if (ex) { if (st) sh.getRange(ex.r, 1, 1, 10).setValues([vals]); else sh.deleteRow(ex.r); }
        else if (st) { const r = sh.getLastRow() + 1; sh.getRange(r, 1, 1, 10).setNumberFormat('@').setValues([vals]); }
      } finally { lock.releaseLock(); }
      try { ntAdd_([[sid, 'A|' + sid + '|' + T.iso, st === 'late' ? 'late' : st ? 'abs' : '', st === 'late' ? 'تم تسجيل حالة تأخر اليوم' + (t ? ' (' + t + ')' : '') + ' — راجع الصفحة الرئيسية (التأخر)' : st ? 'تم تسجيل حالة غياب اليوم' + (st === 'absx' ? ' بعذر' : '') + ' — راجع الصفحة الرئيسية (الغياب)' : '']]); } catch (e) {}
      return out({ ok: true, date: T.iso, t: t });
    }
function attDay_() {
  const out = o => o;
      const T = attToday_(), A = attRows_(), rec = {}, cum = {};
      A.forEach(x => { const k = attKey_(x.st); if (!k) return; const c = cum[x.sid] = cum[x.sid] || [0, 0]; if (k === 'late') c[1]++; else c[0]++; if (x.d === T.iso) rec[x.sid] = { st: k, t: x.t, by: x.by }; });
      const R0 = roster_(true).map(z => ({ sid: z.sid, n: z.n, g: z.g, sec: z.sec }));
      return out({ ok: true, date: T.iso, dow: T.dow, roster: R0, rec: rec, cum: cum });
    }
/** بوابة الإداريين: الرصد اليومي للغياب والتأخر بنفس عمل الموقع */
function staffUser_(tok) { const s = sess_(tok); if (s.r !== 'a') throw new Error('غير مسموح.'); return s; }
function stAttDay(tok) { staffUser_(tok); return attDay_(); }
function stAttSet(tok, q) { const s = staffUser_(tok); q = q || {}; rate_('as_' + s.id, 600, 3600); return attSet_({ sid: q.sid, st: q.st, t: q.t, auto: q.auto, by: s.name }); }

/* ===================== الإشعارات (للطالب وولي الأمر) =====================
   كل حركة جديدة تُسجَّل للطالب (غياب، تأخر، مشاركة، واجب، أوراق عمل، سلوك، ملاحظة، درجة، مهمة واجب)
   تُكتب سطراً في ورقة «الإشعارات»، وتُقرأ لاحقاً للطالب ولولي أمره. */
const NT_SH = 'الإشعارات', NT_HEAD = ['الوقت', 'الهدف', 'المفتاح', 'النوع', 'النص'];
function ntSheet_() { const sh = trkSh_(NT_SH, NT_HEAD, [140, 160, 260, 70, 460]); sh.getRange('A:C').setNumberFormat('@'); return sh; }
function ntAdd_(rows) {
  rows = (rows || []).filter(x => x && x[0] && x[1]); if (!rows.length) return;
  const sh = ntSheet_(), now = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm:ss'), r = sh.getLastRow() + 1;
  sh.getRange(r, 1, rows.length, 5).setNumberFormat('@').setValues(rows.map(x => [now, String(x[0]), String(x[1]), String(x[2] || ''), String(x[3] || '')]));
  // تنظيف: الإبقاء على آخر ٦٠ يوماً فقط
  if (r > 6000) { try { const n = sh.getLastRow(), A = sh.getRange(2, 1, n - 1, 1).getDisplayValues(), lim = Utilities.formatDate(new Date(Date.now() - 60 * 864e5), CFG.TZ, 'yyyy-MM-dd'); let k = 0; while (k < A.length && A[k][0] < lim) k++; if (k > 0) sh.deleteRows(2, k); } catch (e) {} }
}
const NT_F = { p: ['مشاركة إيجابية', 'عدم مشاركة'], h: ['حل الواجب', 'عدم حل الواجب'], w: ['حل أوراق العمل', 'عدم حل أوراق العمل'] };
const NT_B = { ok: 'سلوك إيجابي', talk: 'ملاحظة سلوكية (كثرة الكلام)', mess: 'ملاحظة سلوكية (عدم الانضباط)', sleep: 'ملاحظة سلوكية (النوم)' };
function trkNotify_(old, nw, cl, week) {
  const rows = [], sub = ' في مادة ' + cl.subj + ' — راجع أيقونة المادة في الصفحة الرئيسية';
  const SC = {}; (TRK.SCHEME[cl.type] || []).forEach(z => SC[z[0]] = z[1]);
  Object.keys(nw || {}).forEach(sid => {
    const A = (old || {})[sid] || {}, B = nw[sid] || {};
    if (week === 0) { Object.keys(B).forEach(k => { if (typeof B[k] === 'object') return; const a = A[k] == null ? '' : String(A[k]), b = B[k] == null ? '' : String(B[k]); if (a === b) return;
      rows.push([sid, 'G|' + sid + '|' + cl.subj + '|' + k, 'grade', b === '' ? '' : 'تم رصد درجة ' + (SC[k] || '') + ' (' + b + ')' + sub]); }); return; }
    Object.keys(B).forEach(day => { const a = A[day] || {}, b = B[day] || {}; if (typeof b !== 'object') return;
      const base = 'T|' + sid + '|' + cl.subj + '|' + week + '|' + day + '|';
      ['p', 'h', 'w'].forEach(f => { const x = a[f] == null ? '' : a[f], y = b[f] == null ? '' : b[f]; if (x === y) return;
        rows.push([sid, base + f, y === 1 ? 'pos' : y === 0 ? 'neg' : '', y === '' ? '' : 'تم تسجيل ' + (y === 1 ? 'إيجابية: ' : 'سلبية: ') + NT_F[f][y === 1 ? 0 : 1] + sub]); });
      if ((a.b || '') !== (b.b || '')) rows.push([sid, base + 'b', b.b === 'ok' ? 'pos' : b.b ? 'neg' : '', b.b ? 'تم تسجيل ' + (b.b === 'ok' ? 'إيجابية: ' : 'سلبية: ') + NT_B[b.b] + sub : '']);
      if ((a.n || '') !== (b.n || '')) rows.push([sid, base + 'n', 'note', b.n ? 'تم تسجيل ملاحظة من معلم المادة' + sub : '']);
    });
  });
  if (rows.length) ntAdd_(rows.slice(0, 400));
}
/** إشعارات الطالب أو أبناء ولي الأمر — آخر ٣٠ يوماً، مع دمج تعديلات نفس الحركة (آخر قيمة فقط) */
function notif(tok) {
  const s = sess_(tok, 1), R = roster_();
  let kids = [];
  if (s.r === 'st') kids = R.filter(x => x.sid === s.id);
  else if (s.r === 'g') kids = R.filter(x => (s.kids || []).indexOf(x.sid) >= 0);
  const out = [];
  if (kids.length) {
    const T = {}; kids.forEach(k => { T[k.sid] = k; T['C:' + k.g + '|' + k.sec] = T['C:' + k.g + '|' + k.sec] || []; T['C:' + k.g + '|' + k.sec].push(k); });
    const sh = ntSheet_(), n = sh.getLastRow(), lim = Utilities.formatDate(new Date(Date.now() - 30 * 864e5), CFG.TZ, 'yyyy-MM-dd');
    if (n > 1) { const L = sh.getRange(2, 1, n - 1, 5).getDisplayValues(), last = {};
      L.forEach(x => { if (x[0] < lim || !T[x[1]]) return; last[x[1] + '§' + x[2]] = x; });
      Object.keys(last).forEach(k => { const x = last[k]; if (!x[4]) return; const who = Array.isArray(T[x[1]]) ? T[x[1]] : [T[x[1]]];
        who.forEach(st => out.push({ id: x[2] + '|' + x[0], ts: x[0], c: x[3], t: x[4], sid: st.sid, n: st.n })); });
    }
  }
  out.sort((a, b) => a.ts < b.ts ? 1 : -1);
  return { ok: true, list: out.slice(0, 120), msg: msgInbox_(s).length };
}

/* ===================== الرسائل: من الإدارة إلى المستخدمين، ومن المستخدمين إلى الإدارة ===================== */
const MS_SH = 'الرسائل', MS_HEAD = ['المعرف', 'الوقت', 'من', 'اسم المرسل', 'البوابة', 'إلى', 'النص', 'رد الإدارة', 'وقت الرد', 'تفاصيل'];
function msSheet_() { const sh = trkSh_(MS_SH, MS_HEAD, [120, 140, 120, 170, 70, 220, 420, 320, 140, 200]); sh.getRange('A:F').setNumberFormat('@'); return sh; }
function msRows_() { const sh = msSheet_(), n = sh.getLastRow(); return n > 1 ? sh.getRange(2, 1, n - 1, 10).getDisplayValues().map((x, i) => ({ r: i + 2, id: x[0], ts: x[1], from: x[2], fn: x[3], role: x[4], to: x[5], t: x[6], rep: x[7], rts: x[8], ex: x[9] })).filter(x => x.id) : []; }
function msRole_(s) { if (s.r === 'st') return 's'; if (s.r === 'g') return 'g'; if ((s.r === 't' || s.r === 'a') && /^[12]\d{9}$/.test(String(s.id || ''))) return s.r; throw new Error('غير مسموح.'); }
function msFrom_() { try { return PropertiesService.getScriptProperties().getProperty('MSG_FROM') || ''; } catch (e) { return ''; } }
function msgInbox_(s) { const r = msRole_(s), me = String(s.id), fr = msFrom_();
  return msRows_().filter(x => x.from === 'admin' && x.role === r && (!fr || x.ts >= fr) && (x.to === '*' || x.to.split(',').indexOf(me) >= 0)); }
function msgInbox(tok) { const s = sess_(tok, 1); return { ok: true, list: msgInbox_(s).reverse().slice(0, 100).map(x => ({ id: x.id, ts: x.ts, t: x.t, fn: x.fn })) }; }
function msgMine(tok) { const s = sess_(tok, 1), r = msRole_(s), fr = msFrom_();
  return { ok: true, list: msRows_().filter(x => x.from === String(s.id) && x.role === r && x.to === 'admin' && (!fr || x.ts >= fr)).reverse().slice(0, 100).map(x => ({ id: x.id, ts: x.ts, t: x.t, rep: x.rep, rts: x.rts })) }; }
function msgSend(tok, textRaw) {
  const s = sess_(tok, 1), r = msRole_(s); rate_('ms_' + s.id, 20, 3600);
  const t = clean_(textRaw, 1500); if (t.length < 3) throw new Error('اكتب نص الرسالة.');
  let ex = '';
  if (r === 's') { const st = roster_().filter(x => x.sid === s.id)[0]; ex = st ? st.g + ' / ' + st.sec : ''; }
  if (r === 'g') { ex = roster_().filter(x => (s.kids || []).indexOf(x.sid) >= 0).map(x => x.n + ' (' + x.g + ' / ' + x.sec + ')').join('، '); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const sh = msSheet_(), row = sh.getLastRow() + 1; sh.getRange(row, 1, 1, 10).setNumberFormat('@').setValues([['m' + Date.now().toString(36) + Math.floor(Math.random() * 1e4).toString(36), Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), String(s.id), s.name || '', r, 'admin', t, '', '', ex]]); }
  finally { lock.releaseLock(); }
  return msgMine(tok);
}

/** حذف سجل الشعبة كاملاً (جميع الأسابيع) — يتطلب رمز دخول المعلم */
function trkDelete(tok, ci, codeRaw) {
  const s = trkTeacher_(tok), t = findPerson_('t', s.id);
  if (!t || !t.code || normCode_(codeRaw) !== t.code) throw new Error('رمز الدخول غير صحيح.');
  const o = trkClassOf_(s.id, +ci), lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]);
    const rows = Object.values(trkRows_(sh, s.id, o.cfg, o.cl)).sort((a, b) => b - a);
    rows.forEach(r => sh.deleteRow(r));
    return { ok: true, n: rows.length };
  } finally { lock.releaseLock(); }
}

/* ---------- الطالب وولي الأمر: متابعة فقط ---------- */
function stuLogin(idRaw) {
  const id = normId_(idRaw);
  if (!/^[12]\d{9}$/.test(id)) return { ok: false, msg: 'رقم الهوية أو الإقامة يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' };
  const C = CacheService.getScriptCache(), fails = +(C.get('sfails') || 0);
  if (fails >= 600) return { ok: false, msg: 'محاولات كثيرة غير صحيحة. حاول بعد 10 دقائق.' };
  const st = roster_().filter(x => x.sid === id)[0];
  if (!st) { C.put('sfails', String(fails + 1), 600); return { ok: false, msg: 'رقم الهوية غير مسجّل لدى المدرسة. تواصل مع إدارة المدرسة.' }; }
  if (!st.son || offMap_()['SUSP_s']) return { ok: false, msg: OFF_MSG };
  const tok = mkTok_('st', id);
  putSess_(tok, { id: id, name: st.n, r: 'st' });
  try { PropertiesService.getScriptProperties().setProperty('LST_' + id, String(Date.now())); } catch (e) {}
  return { ok: true, token: tok, name: st.n, g: st.g, sec: st.sec };
}
function gLogin(idRaw, codeRaw) {
  const id = normId_(idRaw), code = normId_(codeRaw);
  if (!/^[12]\d{9}$/.test(id)) return { ok: false, msg: 'رقم الهوية أو الإقامة يتكون من 10 أرقام ويبدأ بـ 1 أو 2.' };
  if (!/^\d{4,8}$/.test(code)) return { ok: false, msg: 'أدخل الرمز السري (من 4 إلى 8 أرقام).' };
  const C = CacheService.getScriptCache(), fk = 'gf_' + id, fails = +(C.get(fk) || 0), all = +(C.get('gfails') || 0);
  if (fails >= 5 || all >= 600) return { ok: false, msg: 'محاولات كثيرة غير صحيحة. حاول بعد 15 دقيقة.' };
  const kids = roster_().filter(x => x.gid === id);
  const want = kids.length ? gCode_(kids) : '';
  if (!kids.length || !want || want !== code) {
    C.put(fk, String(fails + 1), 900); C.put('gfails', String(all + 1), 600);
    return { ok: false, msg: 'رقم الهوية أو الرمز السري غير صحيح. تواصل مع إدارة المدرسة إذا لم يكن رقمك مسجلاً.' };
  }
  if (!kids.some(k => k.gon) || offMap_()['SUSP_g']) return { ok: false, msg: OFF_MSG };
  C.remove(fk);
  const cf = codeFp_('g|' + want), tok = mkTok_('g', id, cf);
  putSess_(tok, { id: id, name: kids[0].gn, r: 'g', kids: kids.filter(k => k.gon).map(k => k.sid), c: cf });
  try { PropertiesService.getScriptProperties().setProperty('LSG_' + id, String(Date.now())); } catch (e) {}
  return { ok: true, token: tok, name: kids[0].gn, kids: kids.filter(k => k.gon).map(k => ({ sid: k.sid, n: k.n, g: k.g, sec: k.sec })) };
}
/** بيانات ولي الأمر وأبنائه المحدّثة من الجدول (الاسم والصف والشعبة) */
function gMe(tok) {
  const s = sess_(tok, 1); if (s.r !== 'g') throw new Error('غير مسموح.');
  const kids = roster_().filter(x => x.gid === s.id && x.gon);
  if (!kids.length) throw new Error('انتهت الجلسة، سجّل الدخول من جديد.');
  return { ok: true, name: kids[0].gn, kids: kids.map(k => ({ sid: k.sid, n: k.n, g: k.g, sec: k.sec })) };
}
/** تقدّم الطالب في كل مواده (للطالب نفسه أو لولي أمره) */
function myTrack(tok, sidRaw) {
  const s = sess_(tok, 1);
  let sid = '';
  if (s.r === 'st') sid = s.id;
  else if (s.r === 'g') { sid = normId_(sidRaw); if ((s.kids || []).indexOf(sid) < 0) throw new Error('غير مسموح.'); }
  else throw new Error('غير مسموح.');
  const st = roster_().filter(x => x.sid === sid)[0];
  if (!st) throw new Error('الطالب غير مسجّل.');
  const sh = trkSh_(TRK.DATA, TRK.DHEAD, [110, 70, 70, 110, 70, 140, 70, 60, 600, 140]), n = sh.getLastRow();
  const by = {};
  if (n > 1) {
    const v = sh.getRange(2, 1, n - 1, 10).getDisplayValues();
    v.forEach(x => {
      if (String(x[3]) !== st.g || String(x[4]) !== st.sec) return;
      const k = [normId_(x[0]), x[1], x[2], x[5], x[6]].join('|');
      let d = {}; try { d = JSON.parse(x[8] || '{}'); } catch (e) {}
      d.up = String(x[9] || '').slice(0, 10);
      (by[k] = by[k] || { tid: normId_(x[0]), term: x[1], period: x[2], subj: String(x[5]), type: String(x[6]), W: {} }).W[+x[7]] = d;
    });
  }
  const T = {}; const tsh = ss_().getSheetByName(role_('t').sheet);
  if (tsh && tsh.getLastRow() > 1) tsh.getRange(2, 1, tsh.getLastRow() - 1, 2).getDisplayValues().forEach(x => T[normId_(x[1])] = x[0]);
  const subjects = Object.keys(by).map(k => {
    const o = by[k], scheme = TRK.SCHEME[o.type] || TRK.SCHEME['تكويني'], weeks = {};
    Object.keys(o.W).forEach(w => { if (+w < 1) return; const d = (o.W[w].d || {})[sid]; const m = o.W[w].m || {}; if (d && Object.keys(d).length) weeks[w] = { m: m, d: d }; });
    // تُحفظ وتظهر متابعة الفصل الدراسي كاملاً (حسب ضبط الإدارة للفصل) — لا حذف بعد ٣ أسابيع
    // لا تُرسل درجات المتابعة للطالب وولي الأمر — مؤشرات (عدد مرات الإيجاب والسلب) + درجات الاختبارات فقط
    const cnt = { p: [0, 0], h: [0, 0], w: [0, 0], b: [0, 0] };
    Object.keys(weeks).forEach(w => Object.keys(weeks[w].d || {}).forEach(day => { const v = weeks[w].d[day] || {};
      ['p', 'h', 'w'].forEach(c => { if (v[c] === 1) cnt[c][0]++; else if (v[c] === 0) cnt[c][1]++; });
      if (v.b) cnt.b[v.b === 'ok' ? 0 : 1]++; }));
    const sc = trkScore_(o.W, sid, scheme), gp = (((o.W[0] || {}).m) || {}).gp || '', tests = scheme.filter(z => z[0] === 'q' || z[0] === 't').map(z => ({ n: z[1], max: z[2], v: sc[z[0]], p: z[0] === 't' ? gp : '' }));
    return { subj: o.subj, type: o.type, term: o.term, period: o.period, cnt: cnt, tests: tests, weeks: weeks };
  }).sort((a, b) => a.subj.localeCompare(b.subj, 'ar'));
  const P = pset_();
  let subjects2 = subjects;
  if (P.term) { const tk = termKey_(P), L = subjFor_(st.g, P.term);
    const okS = {}; L.forEach(z => okS[z.subj] = 1);
    subjects2 = subjects.filter(x => x.term === tk && okS[x.subj]);
    const have = {}; subjects2.forEach(x => have[x.subj] = 1);
    // ترتيب المواد حسب قائمة الفصل، والمادة التي لم يُدخل لها معلمها بعد تظهر فارغة
    const ord = {}; L.forEach((z, i) => ord[z.subj] = i);
    L.forEach(z => { if (!have[z.subj]) subjects2.push({ subj: z.subj, type: z.type, term: tk, period: '', cnt: { p: [0, 0], h: [0, 0], w: [0, 0], b: [0, 0] }, tests: [], weeks: {}, empty: 1 }); });
    subjects2.sort((a, b) => (a.subj in ord ? ord[a.subj] : 99) - (b.subj in ord ? ord[b.subj] : 99)); }
  if (s.r === 'g') try { PropertiesService.getScriptProperties().setProperty('LSG_' + s.id, String(Date.now())); } catch (e) {}
  const ev = []; Object.keys(by).forEach(k => Object.keys(by[k].W).forEach(w => { if (+w < 1) return; const W = by[k].W[w] || {}; ev.push.apply(ev, trkEvents_(W, sid)); }));
  return { ok: true, student: { n: st.n, g: st.g, sec: st.sec }, badge: trkBadge_(ev), subjects: subjects2, pset: P, att: attOf_(sid), hw: hwOf_(st.g, st.sec) };
}

/** رسائل التعزيز من الإدارة للمعلم — ورقة «تعزيز المعلمين» */
function prSheet_() { const sh = trkSh_('تعزيز المعلمين', ['التاريخ', 'هوية المعلم', 'الرسالة', 'مقروءة'], [140, 120, 420, 80]); sh.getRange('B:B').setNumberFormat('@'); return sh; }
function prRows_() { const sh = prSheet_(), n = sh.getLastRow(); return n > 1 ? sh.getRange(2, 1, n - 1, 4).getDisplayValues().map((x, i) => ({ r: i + 2, d: x[0], tid: normId_(x[1]), m: x[2], s: x[3] ? 1 : 0 })).filter(x => x.tid && x.m) : []; }
function myPraise(tok, seen) {
  const s = trkTeacher_(tok), L = prRows_().filter(x => x.tid === s.id).reverse();
  if (seen) { const sh = prSheet_(); L.filter(x => !x.s).forEach(x => sh.getRange(x.r, 4).setValue('نعم')); }
  return { ok: true, list: L.slice(0, 20).map(x => ({ m: x.m, d: x.d, s: x.s })) };
}

function termKey_(c) { return c.year ? c.term + ' — ' + c.year : c.term; }

/* ---------- مراسلة ولي الأمر لإدارة المدرسة ---------- */
const GM_SHEET = 'رسائل أولياء الأمور', GM_HEAD = ['التاريخ', 'هوية ولي الأمر', 'اسم ولي الأمر', 'الطالب', 'الصف / الشعبة', 'نوع الرسالة', 'الرسالة', 'الحالة', 'رد الإدارة', 'تاريخ الرد'];
const GM_TYPES = ['عذر طبي / رسمي', 'استفسار', 'ملاحظة', 'طلب', 'شكر', 'أخرى'];
function gmSheet_() { const sh = trkSh_(GM_SHEET, GM_HEAD.concat(['المرفقات']), [140, 120, 180, 200, 140, 90, 420, 90, 300, 140, 300]); sh.getRange('B:B').setNumberFormat('@'); if (!sh.getRange(1, 11).getDisplayValue()) sh.getRange(1, 11).setValue('المرفقات').setFontWeight('bold'); return sh; }
function gSend(tok, sidRaw, type, textRaw, files) {
  const s = sess_(tok, 1); if (s.r !== 'g') throw new Error('غير مسموح.');
  rate_('gs_' + s.id, 20, 3600);
  const text = clean_(textRaw, 1000), t = GM_TYPES.indexOf(type) >= 0 ? type : 'أخرى';
  if (text.length < 5) throw new Error('اكتب نص الرسالة.');
  const att = (Array.isArray(files) ? files : []).slice(0, 5).map(x => String(x || '').trim()).filter(u => /^https:\/\/(drive|docs)\.google\.com\//.test(u)).join('\n');
  const C = CacheService.getScriptCache(), k = 'gm_' + s.id, n = +(C.get(k) || 0);
  if (n >= 10) throw new Error('وصلت للحد اليومي للرسائل (10). حاول غداً أو تواصل عبر واتساب إدارة المدرسة.');
  const sid = normId_(sidRaw), st = sid && (s.kids || []).indexOf(sid) >= 0 ? roster_().filter(x => x.sid === sid)[0] : null;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const sh = gmSheet_(), r = sh.getLastRow() + 1; sh.getRange(r, 2).setNumberFormat('@');
    sh.getRange(r, 1, 1, 11).setValues([[Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'), s.id, s.name, st ? st.n : '', st ? st.g + ' / ' + st.sec : '', t, text, 'جديدة', '', '', att]]); }
  finally { lock.releaseLock(); }
  C.put(k, String(n + 1), 86400);
  return gMine(tok);
}
function gMine(tok) {
  const s = sess_(tok, 1); if (s.r !== 'g') throw new Error('غير مسموح.');
  const sh = gmSheet_(), n = sh.getLastRow(); if (n < 2) return { ok: true, list: [] };
  const L = sh.getRange(2, 1, n - 1, 11).getDisplayValues().filter(x => normId_(x[1]) === s.id).map(x => ({ d: x[0], st: x[3], t: x[5], x: x[6], s: x[7], a: x[8], ad: x[9], f: x[10] ? x[10].split('\n').length : 0 })).reverse();
  return { ok: true, list: L.slice(0, 50) };
}

/** رفع عذر طبي أو ورقة رسمية من ولي الأمر — يُحفظ في مجلد الطالب ويظهر في سجل رفع الطلاب */
function gUpload(tok, sidRaw, titleRaw, f) {
  const s = sess_(tok, 1); if (s.r !== 'g') throw new Error('غير مسموح.');
  rate_('gu_' + s.id, 30, 3600);
  const sid = normId_(sidRaw); if ((s.kids || []).indexOf(sid) < 0) throw new Error('اختر الابن الذي يخصه المرفق.');
  const st = roster_().filter(x => x.sid === sid)[0]; if (!st) throw new Error('الطالب غير مسجّل.');
  const C = CacheService.getScriptCache(), k = 'gu_' + s.id, n = +(C.get(k) || 0);
  if (n >= 15) throw new Error('وصلت للحد اليومي للمرفقات. حاول غداً.');
  if (!f || !f.data) throw new Error('لم يصل الملف.');
  const mime = String(f.mime || '').toLowerCase();
  if (CFG.TYPES.indexOf(mime) < 0) throw new Error('نوع الملف غير مسموح. المسموح: PDF أو صورة.');
  const bytes = Utilities.base64Decode(String(f.data));
  if (!bytes.length) throw new Error('الملف فارغ.');
  if (bytes.length > CFG.MAX_MB * 1048576) throw new Error('حجم الملف أكبر من ' + CFG.MAX_MB + ' ميجابايت.');
  if (!sniff_(bytes, mime)) throw new Error('محتوى الملف لا يطابق نوعه.');
  const kind = role_('s').kinds.exc, title = (clean_(titleRaw, 100) || 'عذر / ورقة رسمية') + ' (من ولي الأمر)';
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  let folder; try { folder = sub_(sub_(sub_(sub_(root_(), role_('s').folder), st.g), safeName_(st.n)), kind); } finally { lock.releaseLock(); }
  const now = new Date(), nm = Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HHmm') + ' - ' + safeName_(title) + '.' + EXT_[mime];
  const file = folder.createFile(Utilities.newBlob(bytes, mime, nm));
  file.setDescription(title + '\nولي الأمر: ' + s.name);
  try { ss_().getSheetByName(role_('s').log).appendRow([Utilities.formatDate(now, CFG.TZ, 'yyyy-MM-dd HH:mm'), st.n + ' — ' + st.g, sid, kind, title, 'مرفوع من ولي الأمر: ' + s.name, nm, Math.round(bytes.length / 1024), file.getUrl()]); } catch (e) {}
  C.put(k, String(n + 1), 86400);
  return { ok: true, url: file.getUrl(), name: nm };
}

/* ---------- وسام التميز ---------- */
function trkEvents_(W, sid) {
  const D = (W.d || {})[sid] || {}, m = W.m || {}, out = [];
  Object.keys(D).forEach(day => {
    const v = D[day] || {}; let dt = '';
    if (/^\d{4}-\d{2}-\d{2}$/.test(m.gf || '')) { const t = new Date(m.gf + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() + (+day || 0)); dt = t.toISOString().slice(0, 10); }
    else dt = W.up || '';
    out.push({ dt: dt, p: v.p === 1, h: v.h === 1, w: v.w === 1, pos: v.p === 1 || v.h === 1 || v.w === 1 || v.b === 'ok' });
  });
  return out;
}
/** وسام التميز: مجموع ما سجّله كل المعلمين — مشارك ١٠ + حل الواجب ١٠ + حل أوراق العمل ١٠ (= ٣٠)؛ أسبوع بلا إيجابيات = تنبيه، وبعده بيوم يُفقد */
const BADGE_NEED = 10;
function trkBadge_(ev) {
  const N = BADGE_NEED, p = ev.filter(e => e.p).length, h = ev.filter(e => e.h).length, w = ev.filter(e => e.w).length;
  const last = ev.filter(e => e.pos && e.dt).map(e => e.dt).sort().pop() || '';
  const res = { p: Math.min(p, N), h: Math.min(h, N), w: Math.min(w, N), need: N, last: last, st: 'none' };
  if (p >= N && h >= N && w >= N) {
    const today = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd');
    const days = last ? Math.floor((new Date(today + 'T12:00:00Z') - new Date(last + 'T12:00:00Z')) / 864e5) : 0;
    res.days = days; res.st = days > 8 ? 'lost' : days > 7 ? 'warn' : 'on';
  }
  return res;
}

/* ---------- الغياب والتأخر (الرصد اليومي من الموقع) ---------- */
const ATT_SH = 'الغياب والتأخر', ATT_HEAD = ['التاريخ', 'اليوم', 'هوية الطالب', 'اسم الطالب', 'الصف', 'الشعبة', 'الحالة', 'وقت الحضور', 'المسجِّل', 'آخر تحديث'];
const ATT_ST = { late: 'متأخر', abs: 'غائب بدون عذر', absx: 'غائب بعذر' }, ATT_DAYS = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
function attSheet_() { const sh = trkSh_(ATT_SH, ATT_HEAD, [100, 80, 120, 220, 120, 70, 120, 90, 140, 140]); sh.getRange('A:A').setNumberFormat('@'); sh.getRange('C:C').setNumberFormat('@'); sh.getRange('H:H').setNumberFormat('@'); return sh; }
function attToday_() { const d = new Date(); return { iso: Utilities.formatDate(d, CFG.TZ, 'yyyy-MM-dd'), dow: ATT_DAYS[+Utilities.formatDate(d, CFG.TZ, 'u') % 7] }; }
function attRows_() { const sh = attSheet_(), n = sh.getLastRow(); return n > 1 ? sh.getRange(2, 1, n - 1, 10).getDisplayValues().map((x, i) => ({ r: i + 2, d: x[0], dow: x[1], sid: normId_(x[2]), st: x[6], t: x[7], by: x[8] })) : []; }
function attKey_(lbl) { return Object.keys(ATT_ST).filter(k => ATT_ST[k] === lbl)[0] || ''; }
function attOf_(sid) {
  try {
    const L = attRows_().filter(x => x.sid === sid && x.d).map(x => ({ d: x.d, dow: x.dow, st: attKey_(x.st), t: x.t })).filter(x => x.st).sort((a, b) => a.d < b.d ? 1 : -1);
    return { list: L.slice(0, 200), abs: L.filter(x => x.st === 'abs').length, absx: L.filter(x => x.st === 'absx').length, late: L.filter(x => x.st === 'late').length, lim: { abs: 15, late: 40 } };
  } catch (e) { return { list: [], abs: 0, absx: 0, late: 0, lim: { abs: 15, late: 40 } }; }
}

/* ---------- استئذان المعلمين ---------- */
const LV_SH = 'استئذان المعلمين', LV_HEAD = ['تاريخ الطلب', 'هوية المعلم', 'اسم المعلم', 'يوم الاستئذان', 'وقت الاستئذان', 'وقت العودة', 'سبب الاستئذان', 'تأمين الحصص', 'تأمين الإشراف والمناوبة', 'الحالة', 'رد الإدارة', 'تاريخ الرد'];
function lvSheet_(r) { const sh = trkSh_(r === 'a' ? 'استئذان الإداريين' : LV_SH, LV_HEAD, [130, 110, 180, 150, 80, 80, 260, 300, 240, 110, 240, 130]); sh.getRange('B:B').setNumberFormat('@'); sh.getRange('E:F').setNumberFormat('@'); return sh; }
function sendLeave(tok, q) {
  rate_('lv_' + String(tok).slice(-16), 20, 3600);
  const s = sess_(tok); if (s.r !== 't' && s.r !== 'a') throw new Error('غير مسموح.');
  q = q || {};
  const tm = v => /^\d{1,2}:\d{2}$/.test(String(v || '')) ? String(v) : '';
  const from = tm(q.from), to = tm(q.to), why = clean_(q.why, 500);
  if (!from) throw new Error('حدّد وقت الاستئذان.');
  if (!to) throw new Error('حدّد وقت العودة.');
  if (why.length < 3) throw new Error('اكتب سبب الاستئذان.');
  const cls = (Array.isArray(q.cls) ? q.cls : []).slice(0, 8).map(c => [clean_(c.g, 40), clean_(c.sec, 10), clean_(c.sub, 80)]).filter(c => c[0] && c[2]).map(c => c[0] + (c[1] ? ' / ' + c[1] : '') + ' ← ' + c[2]).join('\n');
  const sup = (Array.isArray(q.sup) ? q.sup : []).slice(0, 4).map(c => [clean_(c.p, 60), clean_(c.sub, 80)]).filter(c => c[0] && c[1]).map(c => c[0] + ' ← ' + c[1]).join('\n');
  const C = CacheService.getScriptCache(), k = 'lv_' + s.id, n = +(C.get(k) || 0);
  if (n >= 5) throw new Error('وصلت للحد اليومي لطلبات الاستئذان.');
  const d = new Date(), day = ATT_DAYS[+Utilities.formatDate(d, CFG.TZ, 'u') % 7] + ' ' + Utilities.formatDate(d, CFG.TZ, 'yyyy-MM-dd');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const sh = lvSheet_(s.r), r = sh.getLastRow() + 1; sh.getRange(r, 1, 1, 12).setNumberFormat('@').setValues([[Utilities.formatDate(d, CFG.TZ, 'yyyy-MM-dd HH:mm'), s.id, s.name, day, from, to, why, cls, sup, 'بانتظار الموافقة', '', '']]); }
  finally { lock.releaseLock(); }
  C.put(k, String(n + 1), 86400);
  return myLeaves(tok);
}
function myLeaves(tok) {
  const s = sess_(tok); if (s.r !== 't' && s.r !== 'a') throw new Error('غير مسموح.');
  const sh = lvSheet_(s.r), n = sh.getLastRow(); if (n < 2) return { ok: true, list: [] };
  return { ok: true, list: sh.getRange(2, 1, n - 1, 12).getDisplayValues().filter(x => normId_(x[1]) === s.id).map(x => ({ d: x[0], day: x[3], f: x[4], t: x[5], w: x[6], c: x[7], p: x[8], s: x[9], a: x[10], ad: x[11] })).reverse().slice(0, 30) };
}

/* ---------- الواجبات: يحددها المعلم وتظهر للطالب وولي الأمر كإشعار ---------- */
const HW_SH = 'الواجبات', HW_HEAD = ['تاريخ الإسناد', 'هوية المعلم', 'اسم المعلم', 'الصف', 'الشعبة', 'المادة', 'الواجب', 'موعد التسليم', 'تاريخ الإنشاء'];
function hwSheet_() { const sh = trkSh_(HW_SH, HW_HEAD, [110, 110, 170, 120, 70, 140, 380, 110, 140]); sh.getRange('A:B').setNumberFormat('@'); sh.getRange('H:H').setNumberFormat('@'); return sh; }
function hwRows_() { const sh = hwSheet_(), n = sh.getLastRow(); return n > 1 ? sh.getRange(2, 1, n - 1, 9).getDisplayValues().map((x, i) => ({ r: i + 2, a: x[0], tid: normId_(x[1]), g: x[3], sec: x[4], subj: x[5], t: x[6], due: x[7], c: x[8] })).filter(x => x.tid && x.t) : []; }
function hwAdd(tok, q) {
  const s = trkTeacher_(tok); q = q || {};
  const cfg = trkCfg_(s.id).cfg, cl = cfg && cfg.classes ? cfg.classes[+q.ci] : null;
  if (!cl) throw new Error('اختر الصف والمادة من إعداد سجل المتابعة أولاً.');
  const t = clean_(q.t, 600), iso = d => /^\d{4}-\d{2}-\d{2}$/.test(String(d || '')) ? String(d) : '';
  const today = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd'), a = iso(q.a) || today, due = iso(q.due);
  if (t.length < 3) throw new Error('اكتب نص الواجب.');
  if (!due) throw new Error('حدّد موعد التسليم.');
  if (due < a) throw new Error('موعد التسليم يجب أن يكون بعد تاريخ الإسناد.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let hr = 0;
  try { const sh = hwSheet_(), r = sh.getLastRow() + 1; hr = r; sh.getRange(r, 1, 1, 9).setNumberFormat('@').setValues([[a, s.id, s.name, cl.g, cl.sec, cl.subj, t, due, Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]); }
  finally { lock.releaseLock(); }
  try { ntAdd_([['C:' + cl.g + '|' + cl.sec, 'H|' + hr + '|' + Date.now(), 'hw', 'تم تسجيل مهمة واجب في مادة ' + cl.subj + ' (التسليم ' + due + ') — راجع الصفحة الرئيسية (الواجبات)']]); } catch (e) {}
  return hwMine(tok);
}
function hwMine(tok) { const s = trkTeacher_(tok); return { ok: true, list: hwRows_().filter(x => x.tid === s.id).reverse().slice(0, 60) }; }
function hwDel(tok, r, c) {
  const s = trkTeacher_(tok), x = hwRows_().filter(z => z.r === +r)[0];
  if (!x || x.tid !== s.id || x.c !== String(c || '')) throw new Error('الواجب غير موجود، حدّث الصفحة.');
  hwSheet_().getRange(x.r, 1, 1, 9).clearContent();
  return hwMine(tok);
}
function hwOf_(g, sec) {
  try { const cut = new Date(Date.now() - 7 * 864e5).toISOString().slice(0, 10);
    return hwRows_().filter(x => x.g === g && x.sec === sec && x.due >= cut).map(x => ({ a: x.a, subj: x.subj, t: x.t, due: x.due })).sort((a, b) => a.due < b.due ? -1 : 1); } catch (e) { return []; }
}


/* ---------- المساءلات والتنبيهات: من إدارة المدرسة إلى المعلم — الاطلاع والرد والتوقيع ---------- */
const QA_SH = 'المساءلات والتنبيهات', QA_HEAD = ['التاريخ', 'الرقم', 'هوية المعلم', 'اسم المعلم', 'النوع', 'الموضوع', 'النص', 'المرسل', 'الحالة', 'تاريخ الاطلاع', 'الرد', 'تاريخ الرد', 'التوقيع'];
const QA_TYPES = ['مساءلة', 'تنبيه', 'لفت نظر'];
function qaSheet_() { const sh = trkSh_(QA_SH, QA_HEAD, [130, 70, 110, 180, 90, 220, 420, 160, 90, 130, 380, 130, 160]); sh.getRange('B:C').setNumberFormat('@'); return sh; }
function qaRows_() {
  const sh = qaSheet_(), n = sh.getLastRow();
  return n > 1 ? sh.getRange(2, 1, n - 1, 13).getDisplayValues().map((x, i) => ({ r: i + 2, d: x[0], no: x[1], tid: normId_(x[2]), tn: x[3], type: x[4], subj: x[5], body: x[6], from: x[7], st: x[8] || 'جديدة', seen: x[9], rep: x[10], repd: x[11], sig: x[12] })).filter(x => x.tid && x.body) : [];
}
function qaUser_(tok) { const s = sess_(tok); if (s.r !== 't' && s.r !== 'a') throw new Error('غير مسموح.'); return s; }
function myQ(tok) {
  const s = qaUser_(tok);
  return { ok: true, list: qaRows_().filter(x => x.tid === s.id).reverse().map(x => { delete x.tid; return x; }) };
}
function qSeen(tok, r) {
  const s = qaUser_(tok), sh = qaSheet_(); r = +r;
  if (r < 2 || r > sh.getLastRow()) return { ok: false };
  const x = sh.getRange(r, 1, 1, 13).getDisplayValues()[0];
  if (normId_(x[2]) !== s.id) return { ok: false };
  if (!x[9]) sh.getRange(r, 9, 1, 2).setValues([[x[8] === 'تم الرد' ? x[8] : 'تم الاطلاع', Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm')]]);
  return { ok: true };
}
function qReply(tok, r, textRaw, sig) {
  const s = qaUser_(tok), sh = qaSheet_(); r = +r;
  const text = clean_(textRaw, 3000);
  if (text.length < 3) throw new Error('اكتب ردّك قبل الإرسال.');
  sig = String(sig || '');
  if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(sig) || sig.length < 400) throw new Error('وقّع في لوحة التوقيع قبل الإرسال.');
  if (sig.length > 48000) throw new Error('التوقيع كبير جداً، امسحه ووقّع مرة أخرى.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (r < 2 || r > sh.getLastRow()) throw new Error('المساءلة غير موجودة.');
    const x = sh.getRange(r, 1, 1, 13).getDisplayValues()[0];
    if (normId_(x[2]) !== s.id) throw new Error('غير مسموح.');
    if (x[10]) throw new Error('تم إرسال الرد مسبقاً.');
    const now = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm');
    sh.getRange(r, 9, 1, 5).setValues([['تم الرد', x[9] || now, text, now, sig]]);
  } finally { lock.releaseLock(); }
  return myQ(tok);
}
