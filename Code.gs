/**
 * 金舞吉撲滿 — Google 試算表雲端資料庫
 * 用法：貼到 Apps Script（獨立專案用 SHEET_ID 指向試算表） → 部署 → 新增部署作業 → 網頁應用程式
 *       執行身分：我；誰可以存取：所有人 → 複製 /exec 網址貼到 App 的「設定」。
 */
var SHEET_ID = '請填入你的試算表ID'; // 金舞吉撲滿帳本
var SHEET_NAME = '帳本';
var HEAD = ['id', 'date', 'type', 'item', 'amount', 'person', 'settled', 'settledDate', 'note', 'createdAt', 'updatedAt', 'deleted', 'category'];

function getSheet_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  if (s.getLastColumn() < HEAD.length) s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  return s;
}

function readAll_() {
  var s = getSheet_();
  var n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, HEAD.length).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) {
      var o = {};
      HEAD.forEach(function (h, i) { o[h] = r[i]; });
      o.amount = Number(String(o.amount).replace(/,/g, '')) || 0;
      o.settled = String(o.settled).toLowerCase() === 'true';
      o.deleted = String(o.deleted).toLowerCase() === 'true';
      return o;
    });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try { return json_({ ok: true, rows: readAll_() }); }
  catch (err) { return json_({ ok: false, error: String(err) }); }
}

/** 接收 {rows:[...]}，依 id 新增或更新（較新的 updatedAt 才覆蓋），刪除為軟刪除 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var rows = body.rows || [];
    var s = getSheet_();
    var n = s.getLastRow();
    var ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
    var upd = n > 1 ? s.getRange(2, 11, n - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
    rows.forEach(function (r) {
      if (!r || !r.id) return;
      var line = HEAD.map(function (h) { var v = r[h]; return v === undefined || v === null ? '' : String(v); });
      var i = ids.indexOf(String(r.id));
      if (i >= 0) {
        if (String(r.updatedAt || '') >= String(upd[i] || '')) {
          s.getRange(i + 2, 1, 1, HEAD.length).setNumberFormat('@').setValues([line]);
          upd[i] = String(r.updatedAt || '');
        }
      } else {
        var row = s.getLastRow() + 1;
        s.getRange(row, 1, 1, HEAD.length).setNumberFormat('@').setValues([line]);
        ids.push(String(r.id));
        upd.push(String(r.updatedAt || ''));
      }
    });
    return json_({ ok: true, rows: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
