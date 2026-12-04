/**
 * MKPA 綜合保單檢視：Google Sheet 接駁器（Google Apps Script）
 *
 * 用法（詳見 repo 嘅 CLAUDE.md「Google Sheet 接駁器」）：
 * 1. 開一個新 Google Sheet → 擴充功能 → Apps Script → 貼上呢個檔案全部內容 → 儲存。
 * 2. 專案設定 → 指令碼屬性 → 新增 PASSCODE（自己定，最少 12 個字元）。
 * 3. 部署 → 新增部署作業 → 網頁應用程式；執行身分「我」；存取權「所有人」→ 部署 → 授權。
 * 4. 將網頁應用程式網址同 PASSCODE 填入工具嘅「Google Sheet 設定」。
 *
 * 密碼只放喺 Script Properties，唔好寫入呢個檔案，亦唔好 commit 入 repo。
 * 改完呢個檔案要「管理部署作業 → 編輯 → 新版本」先生效。
 */

var SHEET_CLIENTS = '客戶';
var SHEET_LOG = '修改記錄';
var SHEET_DEL = '已刪除';
var HEAD = ['客戶編號', '稱呼', '年齡', '年收入（港元）', '保單數目', '保險公司', '每年保費（港元）', '最後更新', '資料（JSON，請勿手動修改）'];
var LOG_HEAD = ['時間', '客戶編號', '稱呼', '動作', '保單數目'];
var MAX_JSON = 49000; // Google Sheet 每格上限 50,000 字元

function doGet() {
  return out({ ok: true, msg: 'MKPA 綜合保單檢視接駁器運作中。工具會用 POST 連接。' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: '請求格式錯誤' }); }
  var pass = PropertiesService.getScriptProperties().getProperty('PASSCODE');
  if (!pass) return out({ ok: false, error: '接駁器未設定 PASSCODE' });
  if (String(req.pass || '') !== pass) { Utilities.sleep(800); return out({ ok: false, error: '密碼錯誤' }); }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (req.action) {
      case 'ping': return out({ ok: true });
      case 'list': return out({ ok: true, clients: listClients() });
      case 'get': return out({ ok: true, client: getClient(req.id) });
      case 'save': return out(saveClient(req.client, req.summary));
      case 'delete': deleteClient(req.id); return out({ ok: true });
    }
    return out({ ok: false, error: '未知動作' });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet(name, head) {
  var ss = SpreadsheetApp.getActive();
  var s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#0E5E57').setFontColor('#FFFFFF');
  }
  return s;
}

function findRow(s, id) {
  var n = s.getLastRow() - 1;
  if (n < 1 || !id) return 0;
  var ids = s.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

/* 防止儲存格被當成公式（例如稱呼以 = 開頭） */
function safe(v) {
  var s = v == null ? '' : String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function listClients() {
  var s = sheet(SHEET_CLIENTS, HEAD);
  var n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, 8).getValues().map(function (r) {
    return { id: String(r[0]), name: String(r[1]), age: r[2], income: r[3], policies: r[4], companies: String(r[5]), premium: r[6], updatedAt: r[7] instanceof Date ? r[7].getTime() : Number(r[7]) || 0 };
  }).filter(function (c) { return c.id; });
}

function getClient(id) {
  var s = sheet(SHEET_CLIENTS, HEAD);
  var row = findRow(s, id);
  if (!row) return null;
  return JSON.parse(s.getRange(row, 9).getValue() || 'null');
}

function saveClient(c, sum) {
  if (!c || !c.id) return { ok: false, error: '缺少客戶編號' };
  var json = JSON.stringify(c);
  if (json.length > MAX_JSON) return { ok: false, error: '資料太大（超過 Google Sheet 一格上限），請刪減備註' };
  sum = sum || {};
  var s = sheet(SHEET_CLIENTS, HEAD);
  var values = [[safe(c.id), safe(sum.name), safe(sum.age), sum.income || '', sum.policies || 0, safe(sum.companies), sum.premium || 0, new Date(c.updatedAt || Date.now()), json]];
  var row = findRow(s, c.id);
  var isNew = !row;
  if (isNew) row = s.getLastRow() + 1;
  s.getRange(row, 1, 1, HEAD.length).setValues(values);
  s.getRange(row, 8).setNumberFormat('yyyy-mm-dd hh:mm');
  log(c.id, sum.name, isNew ? '新增' : '更新', sum.policies);
  return { ok: true, updatedAt: c.updatedAt };
}

function deleteClient(id) {
  var s = sheet(SHEET_CLIENTS, HEAD);
  var row = findRow(s, id);
  if (!row) return;
  var vals = s.getRange(row, 1, 1, HEAD.length).getValues();
  var d = sheet(SHEET_DEL, HEAD);
  d.getRange(d.getLastRow() + 1, 1, 1, HEAD.length).setValues(vals);
  s.deleteRow(row);
  log(id, vals[0][1], '刪除（已移到「已刪除」）', vals[0][4]);
}

function log(id, name, action, n) {
  var l = sheet(SHEET_LOG, LOG_HEAD);
  l.appendRow([new Date(), safe(id), safe(name), action, n || 0]);
}
