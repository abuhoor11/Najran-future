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
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'bad_request' }); }
  if (!TOKEN || TOKEN === 'CHANGE-ME' || b.token !== TOKEN) return out_({ ok: false, error: 'unauthorized' });
  if (b.action === 'file') return file_(String(b.id || ''));
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName('entries'), hs = ss.getSheetByName('history');
    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    const doc = r => ({ id: String(r[0]), ts: Number(r[1]) || 0, json: String(r[2]) });
    if (b.action === 'ping') return out_({ ok: true });
    if (b.action === 'list') return out_({ ok: true, docs: data.map(doc) });
    if (b.action === 'get') {
      const r = data.find(x => String(x[0]) === b.key);
      return out_({ ok: true, doc: r ? doc(r) : null });
    }
    if (b.action === 'set') {
      if (!/^[a-z]+_\d+$/.test(String(b.key))) return out_({ ok: false, error: 'bad_key' });
      let arr;
      try { arr = JSON.parse(b.json); } catch (x) { arr = null; }
      if (!Array.isArray(arr) || String(b.json).length > 45000) return out_({ ok: false, error: 'bad_json' });
      const i = data.findIndex(x => String(x[0]) === b.key);
      const ts = Number(b.ts) || Date.now();
      if (i >= 0) {
        if ((Number(data[i][1]) || 0) > ts) return out_({ ok: true, stale: true });
        hs.appendRow([new Date(), data[i][0], data[i][1], data[i][2]]);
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
