/**
 * 雙人記帳本 — 方案一（Google 帳號權限把關版 · HtmlService）
 *
 * 安全性說明：
 * - 部署時選擇：
 *     執行身分：「存取網頁應用程式的使用者」
 *     誰可以存取：「任何擁有 Google 帳戶的使用者」
 * - 並將 Google 試算表「只共用給指定對方的 Email（編輯者）」。
 * - 任何沒有試算表權限的 Google 帳號，連讀寫資料都會直接被 Google 擋掉！
 * - 下方 ALLOWED_EMAILS 可額外再填寫兩人的 Email 當雙重保險（留空則僅依試算表共用權限判斷）。
 */

const SPREADSHEET_ID = '16HXNs7kaMbsPWz9cUNGjYJ9fpl_YanaAdHnfSpRhYn8';

// 選填：雙重保險白名單，填入允許使用的 Gmail（小寫），例如 ['a@gmail.com', 'b@gmail.com']
// 留空陣列 [] 則直接以 Google 試算表的共用權限作為唯一名單
const ALLOWED_EMAILS = [];

const SHEET_RECORDS = '明細';
const SHEET_SETTINGS = '設定';
const TIMEZONE = 'Asia/Taipei';
const HEADERS = ['id', '日期', '項目名稱', '金額', '付款人', '分攤方式', '狀態', '更新時間'];

function getCurrentUserEmail() {
  try {
    return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {
    return '';
  }
}

function isEmailAllowed(email) {
  if (!ALLOWED_EMAILS || ALLOWED_EMAILS.length === 0) return true;
  if (!email) return false;
  return ALLOWED_EMAILS.some(function (e) {
    return String(e || '').trim().toLowerCase() === email;
  });
}

function getSpreadsheet() {
  var ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    ss = null;
  }
  if (!ss) {
    ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return ss;
}

function getAuthorizedContext() {
  var email = getCurrentUserEmail();
  if (!isEmailAllowed(email)) {
    throw new Error('這個 Google 帳號（' + (email || '未取得') + '）不在允許使用的名單中。');
  }
  var ss;
  try {
    ss = getSpreadsheet();
    // 實際讀取一下名稱，確保 Google 權限真的有效
    ss.getName();
  } catch (e) {
    throw new Error('你的 Google 帳號沒有這份試算表的存取權限，請擁有者在試算表「共用」中加入你的 Email。');
  }

  var recSheet = ss.getSheetByName(SHEET_RECORDS);
  if (!recSheet) {
    recSheet = ss.insertSheet(SHEET_RECORDS);
    recSheet.appendRow(HEADERS);
    recSheet.setFrozenRows(1);
  }
  var setSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!setSheet) {
    setSheet = ss.insertSheet(SHEET_SETTINGS);
    setSheet.getRange('A1:B3').setValues([
      ['設定項目', '內容'],
      ['成員一', '我'],
      ['成員二', '你']
    ]);
  }
  return { ss: ss, recSheet: recSheet, setSheet: setSheet, email: email };
}

function readNames(setSheet) {
  var vals = setSheet.getRange('B2:B3').getValues();
  var a = String(vals[0][0] || '我').trim() || '我';
  var b = String(vals[1][0] || '你').trim() || '你';
  return { A: a, B: b };
}

function formatCellDate(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function formatNow() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function safeText(val) {
  var s = String(val == null ? '' : val);
  if (/^[=+\-@]/.test(s)) return "'" + s;
  return s;
}

function splitToLabel(split) {
  if (split === 'other') return '幫對方付';
  if (split === 'self') return '自己付';
  return '各付一半';
}

function labelToSplit(label) {
  var s = String(label || '').trim();
  if (s === '幫對方付' || s === 'other') return 'other';
  if (s === '自己付' || s === 'self') return 'self';
  return 'equal';
}

function readRecords(recSheet, names) {
  var lastRow = recSheet.getLastRow();
  if (lastRow < 2) return [];
  var rows = recSheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var result = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var id = String(r[0] || '').trim();
    var date = formatCellDate(r[1]);
    var name = String(r[2] || '').trim();
    var amount = Number(r[3]);
    if (!id || !date || !name || !isFinite(amount) || amount <= 0) continue;
    var payerLabel = String(r[4] || '').trim();
    var payer = (payerLabel === names.B || payerLabel === 'B') ? 'B' : 'A';
    var split = labelToSplit(r[5]);
    var settled = String(r[6] || '').trim() === '已結清';
    result.push({
      id: id,
      date: date,
      name: name,
      amount: Math.round(amount * 100) / 100,
      payer: payer,
      split: split,
      settled: settled
    });
  }
  return result;
}

function recordToRow(rec, names) {
  var payerName = rec.payer === 'B' ? names.B : names.A;
  return [
    String(rec.id),
    "'" + String(rec.date),
    safeText(rec.name),
    Math.round(Number(rec.amount) * 100) / 100,
    safeText(payerName),
    splitToLabel(rec.split),
    rec.settled ? '已結清' : '未結清',
    formatNow()
  ];
}

function findRowById(recSheet, id) {
  var lastRow = recSheet.getLastRow();
  if (lastRow < 2) return -1;
  var ids = recSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var target = String(id).trim();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === target) return i + 2;
  }
  return -1;
}

function getLock() {
  try {
    return LockService.getDocumentLock() || LockService.getScriptLock();
  } catch (e) {
    return LockService.getScriptLock();
  }
}

function buildStatePayload(ctx, names) {
  return {
    ok: true,
    email: ctx.email,
    names: names,
    records: readRecords(ctx.recSheet, names),
    sheetUrl: 'https://docs.google.com/spreadsheets/d/' + ctx.ss.getId() + '/edit',
    updatedAt: formatNow()
  };
}

function runWithLock(fn) {
  var lock = getLock();
  try {
    lock.waitLock(10000);
    return fn();
  } catch (err) {
    var msg = String(err && err.message ? err.message : err);
    if (/permission|權限|view|read-only|保護/i.test(msg)) {
      msg = '目前帳號沒有寫入權限，請確認試算表共用權限已設為「編輯者」。';
    }
    return { ok: false, error: msg };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function escapeHtmlServer(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function doGet() {
  try {
    getAuthorizedContext();
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('雙人記帳本')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  } catch (err) {
    var msg = escapeHtmlServer(err && err.message ? err.message : err);
    var html =
      '<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="UTF-8">' +
      '<meta name="viewport" content="width=device-width, initial-scale=1.0">' +
      '<title>無法存取 — 雙人記帳本</title>' +
      '<style>body{margin:0;padding:24px;font-family:-apple-system,BlinkMacSystemFont,"PingFang TC","Noto Sans TC",sans-serif;background:#f6f4ef;color:#1f2421;display:flex;align-items:center;justify-content:center;min-height:90vh;box-sizing:border-box;}' +
      '.box{max-width:420px;background:#fff;border:1px solid #e3dfd6;border-radius:14px;padding:28px 24px;text-align:center;box-shadow:0 4px 16px rgba(0,0,0,.06);}' +
      'h1{margin:0 0 10px;font-size:19px;}p{margin:0;font-size:14px;color:#5f6661;line-height:1.65;}</style>' +
      '</head><body><div class="box"><h1>無法存取這份記帳本</h1><p>' + msg + '</p></div></body></html>';
    return HtmlService.createHtmlOutput(html)
      .setTitle('無法存取 — 雙人記帳本')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  }
}

// ===== 前端透過 google.script.run 呼叫的 API =====

function apiGetState() {
  try {
    var ctx = getAuthorizedContext();
    var names = readNames(ctx.setSheet);
    return buildStatePayload(ctx, names);
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function apiAddRecord(record) {
  return runWithLock(function () {
    var ctx = getAuthorizedContext();
    var names = readNames(ctx.setSheet);
    if (!record || !record.id || !record.date || !record.name || Number(record.amount) <= 0) {
      throw new Error('資料格式不正確');
    }
    var existing = findRowById(ctx.recSheet, record.id);
    var rowData = recordToRow(record, names);
    if (existing > 0) {
      ctx.recSheet.getRange(existing, 1, 1, 8).setValues([rowData]);
    } else {
      ctx.recSheet.appendRow(rowData);
    }
    return buildStatePayload(ctx, names);
  });
}

function apiUpdateRecord(record) {
  return apiAddRecord(record);
}

function apiDeleteRecord(id) {
  return runWithLock(function () {
    var ctx = getAuthorizedContext();
    var names = readNames(ctx.setSheet);
    var rowIdx = findRowById(ctx.recSheet, id);
    if (rowIdx > 0) {
      ctx.recSheet.deleteRow(rowIdx);
    }
    return buildStatePayload(ctx, names);
  });
}

function apiToggleSettled(id, settled) {
  return runWithLock(function () {
    var ctx = getAuthorizedContext();
    var names = readNames(ctx.setSheet);
    var rowIdx = findRowById(ctx.recSheet, id);
    if (rowIdx > 0) {
      ctx.recSheet.getRange(rowIdx, 7, 1, 2).setValues([[settled ? '已結清' : '未結清', formatNow()]]);
    }
    return buildStatePayload(ctx, names);
  });
}

function apiSettleBatch(ids) {
  return runWithLock(function () {
    var ctx = getAuthorizedContext();
    var names = readNames(ctx.setSheet);
    if (!Array.isArray(ids) || ids.length === 0) return buildStatePayload(ctx, names);
    var idSet = {};
    for (var k = 0; k < ids.length; k++) idSet[String(ids[k]).trim()] = true;
    var lastRow = ctx.recSheet.getLastRow();
    if (lastRow >= 2) {
      var vals = ctx.recSheet.getRange(2, 1, lastRow - 1, 8).getValues();
      var now = formatNow();
      var changed = false;
      for (var i = 0; i < vals.length; i++) {
        if (idSet[String(vals[i][0]).trim()]) {
          vals[i][6] = '已結清';
          vals[i][7] = now;
          changed = true;
        }
      }
      if (changed) {
        ctx.recSheet.getRange(2, 1, vals.length, 8).setValues(vals);
      }
    }
    return buildStatePayload(ctx, names);
  });
}

function apiSaveNames(newNames) {
  return runWithLock(function () {
    var ctx = getAuthorizedContext();
    var oldNames = readNames(ctx.setSheet);
    var newA = String(newNames && newNames.A || '我').trim() || '我';
    var newB = String(newNames && newNames.B || '你').trim() || '你';
    ctx.setSheet.getRange('B2:B3').setValues([[safeText(newA)], [safeText(newB)]]);

    var lastRow = ctx.recSheet.getLastRow();
    if (lastRow >= 2 && (oldNames.A !== newA || oldNames.B !== newB)) {
      var payerRange = ctx.recSheet.getRange(2, 5, lastRow - 1, 1);
      var payerVals = payerRange.getValues();
      var changed = false;
      for (var i = 0; i < payerVals.length; i++) {
        var cur = String(payerVals[i][0] || '').trim();
        if (cur === oldNames.A) { payerVals[i][0] = safeText(newA); changed = true; }
        else if (cur === oldNames.B) { payerVals[i][0] = safeText(newB); changed = true; }
      }
      if (changed) payerRange.setValues(payerVals);
    }

    return buildStatePayload(ctx, { A: newA, B: newB });
  });
}

function apiReplaceAll(payload) {
  return runWithLock(function () {
    var ctx = getAuthorizedContext();
    var names = readNames(ctx.setSheet);
    if (payload && payload.names) {
      var newA = String(payload.names.A || '我').trim() || '我';
      var newB = String(payload.names.B || '你').trim() || '你';
      ctx.setSheet.getRange('B2:B3').setValues([[safeText(newA)], [safeText(newB)]]);
      names = { A: newA, B: newB };
    }
    var lastRow = ctx.recSheet.getLastRow();
    if (lastRow >= 2) {
      ctx.recSheet.deleteRows(2, lastRow - 1);
    }
    var list = payload && Array.isArray(payload.records) ? payload.records : [];
    if (list.length > 0) {
      var rows = [];
      for (var i = 0; i < list.length; i++) {
        var r = list[i];
        if (r && r.id && r.date && r.name && Number(r.amount) > 0) {
          rows.push(recordToRow(r, names));
        }
      }
      if (rows.length > 0) {
        ctx.recSheet.getRange(2, 1, rows.length, 8).setValues(rows);
      }
    }
    return buildStatePayload(ctx, names);
  });
}
