/* 세이지 일정표 - 구글 시트 연동 (Apps Script)
 * 시트의 [확장 프로그램 > Apps Script]에 붙여넣고 웹 앱으로 배포하세요. */
const SHEET = '일정';
const COLS = ['id', 'date', 'time', 'client', 'counselor', 'type', 'status', 'memo'];

function sh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.getRange(2, 1, sh.getMaxRows() - 1, COLS.length).setNumberFormat('@'); // 날짜·시간을 문자로 유지
    sh.setFrozenRows(1);
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  const sh = sh_(), n = sh.getLastRow();
  if (n < 2) return out_({ ok: true, entries: [] });
  const rows = sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues();
  const entries = rows.filter(r => r[0]).map(r => { const o = {}; COLS.forEach((c, i) => o[c] = r[i]); return o; });
  return out_({ ok: true, entries });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents), sh = sh_();
    const ids = () => sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
    if (b.op === 'add') {
      const r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, COLS.length).setNumberFormat('@').setValues([COLS.map(c => String(b.e[c] == null ? '' : b.e[c]))]);
    } else if (b.op === 'upd') {
      const i = ids().indexOf(String(b.id));
      if (i >= 0) COLS.forEach((c, k) => { if (k > 0 && c in b.p) sh.getRange(i + 2, k + 1).setNumberFormat('@').setValue(String(b.p[c])); });
    } else if (b.op === 'del') {
      const i = ids().indexOf(String(b.id));
      if (i >= 0) sh.deleteRow(i + 2);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}
