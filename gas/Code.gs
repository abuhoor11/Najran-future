// قاعدة بيانات موقع ثانوية مستقبل نجران — Google Apps Script
// ١) غيّر الرمز أدناه إلى رمز سري تختاره (أحرف إنجليزية وأرقام فقط، ٨ خانات فأكثر)
const TOKEN = 'CHANGE-ME';
const SHEET_ID = '1HmW_ncMAQHwyRT4Jblc70-Hw_IN0H58seQ3RYzp8O2Q';

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return out_({ ok: true, msg: 'قاعدة بيانات موقع مستقبل نجران تعمل' });
}
// ٣) رموز الموظفين: كل رمز يفتح أقسامًا محددة فقط (يطبَّق في الخادم نفسه)
// المفتاح = الرمز، والقيمة = أقسام الموقع المسموحة (edu=وكيل الشؤون التعليمية، stu=شؤون الطلاب، act=رائد النشاط،
// gif=الموهوبين والاختبارات الوطنية، spt=الأنشطة الرياضية، gui=الموجه الطلابي، hlt=الموجه الصحي، sec=الأمن والسلامة)
const SCOPED = {
  'CHANGE-ME-1': ['edu', 'stu', 'act', 'gif', 'spt'],
  'CHANGE-ME-2': ['gui', 'hlt', 'sec']
};
// وثائق مشتركة تُسمح للرموز المحدودة (عناوين السجلات وترتيبها): بعد فك ترميز اسم الوثيقة
const SHARED_OK_ = /^(gmo_cfg|[a-z]+rk_rows)$/;

function who_(tok) {
  tok = String(tok || '');
  if (TOKEN && TOKEN !== 'CHANGE-ME' && TOKEN !== 'PUT-YOUR-CURRENT-TOKEN' && tok === TOKEN) return { all: true };
  if (tok.length >= 8 && !/^CHANGE-ME/.test(tok) && Object.prototype.hasOwnProperty.call(SCOPED, tok)) return { secs: SCOPED[tok] };
  return null;
}
function dec_(k) {
  const m = /^q((?:[a-z]{2})+)_0$/.exec(k);
  if (!m) return null;
  let o = '';
  for (let i = 0; i < m[1].length; i += 2) o += String.fromCharCode(((m[1].charCodeAt(i) - 97) << 4) | (m[1].charCodeAt(i + 1) - 97));
  return o;
}
function allow_(w, key) {
  if (w.all) return true;
  key = String(key);
  const m = /^([a-z]+)_\d+$/.exec(key);
  if (m && !/^q([a-z]{2})+_0$/.test(key)) return w.secs.indexOf(m[1]) >= 0;
  const d = dec_(key);
  if (d === null) return false;
  const g = /^gmrk_([a-z]+)\d+$/.exec(d);
  if (g) return w.secs.indexOf(g[1]) >= 0;
  return SHARED_OK_.test(d);
}
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'bad_request' }); }
  // حدّ للمحاولات الخاطئة: بعد ٦٠ رمزًا خاطئًا خلال ١٠ دقائق يُغلق الدخول مؤقتًا (يمنع تخمين الرمز)
  const C_ = CacheService.getScriptCache(), bad_ = Number(C_.get('badtok') || 0);
  if (bad_ >= 60) return out_({ ok: false, error: 'locked' });
  const w = who_(b.token);
  if (!w) { C_.put('badtok', String(bad_ + 1), 600); return out_({ ok: false, error: 'unauthorized' }); }
  // الفحص السريع قبل القفل وقراءة الجدول: لا ينتظر ازدحام الطلبات الأخرى
  if (b.action === 'ping') return out_(w.all ? { ok: true } : { ok: true, scope: w.secs });
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (x) { return out_({ ok: false, error: 'busy' }); }
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName('entries'), hs = ss.getSheetByName('history');
    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    const doc = r => ({ id: String(r[0]), ts: Number(r[1]) || 0, json: String(r[2]) });
    if (b.action === 'file') {
      const id = String(b.id || '');
      if (!w.all && !data.some(r => allow_(w, r[0]) && String(r[2]).indexOf(id) >= 0)) return out_({ ok: false, error: 'forbidden' });
      return file_(id);
    }
    if (b.action === 'ping') return out_(w.all ? { ok: true } : { ok: true, scope: w.secs });
    // القراءة مفتوحة لكل الرموز (للوحة البيانات والإحصائيات المشتركة)؛ الكتابة والملفات مقيّدة بالأقسام
    if (b.action === 'list') return out_({ ok: true, docs: data.map(doc) });
    if (b.action === 'get') {
      const r = data.find(x => String(x[0]) === b.key);
      return out_({ ok: true, doc: r ? doc(r) : null });
    }
    if (b.action === 'set') {
      if (!/^[a-z]+_\d+$/.test(String(b.key))) return out_({ ok: false, error: 'bad_key' });
      if (!allow_(w, b.key)) return out_({ ok: false, error: 'forbidden' });
      let arr;
      try { arr = JSON.parse(b.json); } catch (x) { arr = null; }
      if (!Array.isArray(arr) || String(b.json).length > 45000) return out_({ ok: false, error: 'bad_json' });
      const i = data.findIndex(x => String(x[0]) === b.key);
      const ts = Number(b.ts) || Date.now();
      if (i >= 0) {
        if ((Number(data[i][1]) || 0) > ts) return out_({ ok: true, stale: true });
        hs.appendRow([new Date(), data[i][0], data[i][1], data[i][2], (w.all ? 'المدير' : 'قسم:' + w.secs.join(',')) + ' | ' + String(b.dev || '').slice(0, 80)]);
        if (hs.getLastRow() > 3000) hs.deleteRows(2, 500);
        sh.getRange(i + 2, 1, 1, 3).setValues([[b.key, ts, b.json]]);
      } else {
        sh.appendRow([b.key, ts, b.json]);
      }
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'unknown_action' });
  } finally {
    lock.releaseLock();
  }
}

// ٢) طباعة الملفات من الموقع: يجلب الملف من Drive ويعيده للموقع (PDF أو صورة)
const OFFICE_ = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'application/vnd.google-apps.document',
  'application/msword': 'application/vnd.google-apps.document',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'application/vnd.google-apps.spreadsheet',
  'application/vnd.ms-excel': 'application/vnd.google-apps.spreadsheet',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'application/vnd.google-apps.presentation',
  'application/vnd.ms-powerpoint': 'application/vnd.google-apps.presentation'
};
function file_(id) {
  if (!/^[\w-]{20,}$/.test(id)) return out_({ ok: false, error: 'bad_id' });
  let f;
  try { f = DriveApp.getFileById(id); } catch (x) { return out_({ ok: false, error: 'not_found' }); }
  const mt = f.getMimeType();
  let blob, tmp = null;
  try {
    if (mt === 'application/pdf' || /^image\//.test(mt)) blob = f.getBlob();
    else if (/^application\/vnd\.google-apps\.(document|spreadsheet|presentation|drawing)$/.test(mt)) blob = f.getAs('application/pdf');
    else if (OFFICE_[mt]) {
      const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/copy', {
        method: 'post', contentType: 'application/json',
        payload: JSON.stringify({ name: 'tmp-print-' + Date.now(), mimeType: OFFICE_[mt] }),
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
      });
      tmp = DriveApp.getFileById(JSON.parse(r.getContentText()).id);
      blob = tmp.getAs('application/pdf');
    } else return out_({ ok: false, error: 'unsupported' });
    const bytes = blob.getBytes();
    if (bytes.length > 25 * 1024 * 1024) return out_({ ok: false, error: 'too_large' });
    return out_({ ok: true, mime: blob.getContentType() || mt, name: f.getName(), b64: Utilities.base64Encode(bytes) });
  } catch (x) {
    return out_({ ok: false, error: 'convert_failed' });
  } finally {
    if (tmp) try { tmp.setTrashed(true); } catch (x) {}
  }
}
