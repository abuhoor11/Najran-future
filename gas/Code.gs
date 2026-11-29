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
