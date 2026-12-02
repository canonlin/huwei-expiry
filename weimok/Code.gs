/**
 * Weimok 兒童口服懸液劑臨調紀錄・貼紙套印・庫存
 * Google Apps Script 伺服器端程式（貼到 Apps Script 的 Code.gs）
 *
 * 資料存在「這份 Google 試算表」的兩個工作表：
 *   調配紀錄  — 每一批臨調
 *   庫存異動  — 入庫、期初、調撥、報廢、盤點
 * 庫存結餘 = 庫存異動加總 − 調配紀錄耗用（網頁自動計算）
 */

var SHEETS = {
  records: {
    name: '調配紀錄',
    cols: ['_id', 'campus', 'prepDate', 'budDate', 'volume', 'tablets', 'oraSweet', 'oraPlus',
           'drugLot', 'waterLot', 'baseLot', 'maker', 'checker', 'createdAt'],
    head: ['ID', '院區', '調配日期', '保存期限BUD', '總量(mL)', '藥錠(錠)', 'Ora-Sweet(mL)', 'Ora-Plus(mL)',
           '藥錠批號/效期', '無菌水批號', '基劑批號', '調製者', '覆核者', '建立時間']
  },
  stock: {
    name: '庫存異動',
    cols: ['_id', 'campus', 'date', 'kind', 'item', 'qty', 'note', 'createdAt'],
    head: ['ID', '院區', '日期', '類別', '品項(tab/sweet/plus)', '數量(+增/-減)', '批號/備註', '建立時間']
  }
};
var NUM = { volume: 1, tablets: 1, oraSweet: 1, oraPlus: 1, qty: 1, createdAt: 1 };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Weimok 臨調紀錄與庫存')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_(key) {
  var def = SHEETS[key];
  if (!def) throw new Error('未知的資料表');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold').setBackground('#e2e8f0');
    sh.setFrozenRows(1);
    // 全部設成純文字，避免日期被試算表自動轉格式
    sh.getRange(2, 1, sh.getMaxRows() - 1, def.head.length).setNumberFormat('@');
  }
  return sh;
}

function rows_(key) {
  var sh = sheet_(key), def = SHEETS[key], last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, def.cols.length).getValues();
  return vals.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {};
    def.cols.forEach(function (c, i) {
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy/MM/dd');
      o[c] = NUM[c] ? Number(v) || 0 : String(v);
    });
    return o;
  });
}

function getAll() {
  return {
    records: rows_('records'),
    stock: rows_('stock'),
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl()
  };
}

function rowOf_(o, key) {
  return SHEETS[key].cols.map(function (c) {
    var v = o[c];
    if (NUM[c]) return Number(v) || 0;
    return String(v == null ? '' : v).slice(0, 300);
  });
}

/** 新增（id 空白）或還原（帶原本 id） */
function upsert(key, id, obj) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(key);
    obj = obj || {};
    obj._id = id || Utilities.getUuid();
    if (!obj.createdAt) obj.createdAt = Date.now();
    var found = findRow_(sh, obj._id);
    var row = rowOf_(obj, key);
    if (found) sh.getRange(found, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return obj._id;
  } finally { lock.releaseLock(); }
}

function remove(key, id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(key), r = findRow_(sh, id);
    if (r) sh.deleteRow(r);
    return !!r;
  } finally { lock.releaseLock(); }
}

/** 匯入舊版 JSON 備份，相同 ID 略過 */
function bulkImport(recs, stock) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var n = 0;
    [['records', recs || []], ['stock', stock || []]].forEach(function (p) {
      var sh = sheet_(p[0]), last = sh.getLastRow();
      var have = {};
      if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { have[String(r[0])] = 1; });
      var add = [];
      p[1].forEach(function (o) {
        if (!o._id || have[o._id]) { if (o._id) return; o._id = Utilities.getUuid(); }
        have[o._id] = 1;
        add.push(rowOf_(o, p[0]));
      });
      if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setNumberFormat('@').setValues(add);
      n += add.length;
    });
    return n;
  } finally { lock.releaseLock(); }
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2 || !id) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
