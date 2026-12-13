const PASSWORD = 'CHANGE_ME';   // admin password — অবশ্যই বদলাবে
const HEAD = ['id','status','name','year','dept','roll','section','startedAt','updatedAt','score','total','correct','wrong','skipped','used','reason','detail'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Results');
  if (!sh) { sh = ss.insertSheet('Results'); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}
// formula injection আটকানো
const safe_ = v => typeof v === 'string' ? (/^[=+\-@]/.test(v) ? "'" + v : v).slice(0, 49000) : (v === undefined ? '' : v);
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'list') {
      if (d.password !== PASSWORD) return out_({ ok: false, error: 'password' });
      const rows = sheet_().getDataRange().getValues().slice(1);
      return out_({ ok: true, rows: rows.map(r => Object.fromEntries(HEAD.map((h, i) => [h, r[i]]))) });
    }
    if (d.action !== 'save' || !d.id || !d.info) return out_({ ok: false });
    lock.waitLock(20000);
    const sh = sheet_();
    const rec = Object.assign({}, d, d.info, { updatedAt: Date.now(), detail: d.detail ? JSON.stringify(d.detail) : '' });
    const row = HEAD.map(h => safe_(rec[h]));
    const ids = sh.getDataRange().getValues().map(r => String(r[0]));
    const at = ids.indexOf(String(row[0]));
    if (at < 0) sh.appendRow(row);
    else if (sh.getRange(at + 1, 2).getValue() !== 'submitted') sh.getRange(at + 1, 1, 1, HEAD.length).setValues([row]);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
