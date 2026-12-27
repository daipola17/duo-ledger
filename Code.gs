/**
 * 雙人記帳本 — Google Apps Script 雲端同步橋接程式
 *
 * 部署步驟：
 * 1. 開啟試算表 → 上方選單「擴充功能」→「Apps Script」
 * 2. 刪除編輯器中預設的程式碼，完整貼上本檔案內容並按「儲存」
 * 3. 點右上角「部署」→「新增部署作業」
 * 4. 類型選擇「網頁應用程式」：
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 按「部署」→ 授權存取 → 複製產生的「網頁應用程式網址」（結尾為 /exec）
 * 6. 回到雙人記帳本網頁 → 右上角「成員設定」→ 貼上該網址 → 按「儲存並同步」
 */

// 選填：若想加上簡易密碼保護，可在引號內填入自訂字串（留空則不檢查）
const API_TOKEN = '';

const SHEET_RECORDS = '明細';
const SHEET_SETTINGS = '設定';
const TIMEZONE = 'Asia/Taipei';

const HEADERS = ['id', '日期', '項目名稱', '金額', '付款人', '分攤方式', '狀態', '更新時間'];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets() {
  const ss = getSpreadsheet();
  let recSheet = ss.getSheetByName(SHEET_RECORDS);
  if (!recSheet) {
    recSheet = ss.insertSheet(SHEET_RECORDS);
    recSheet.appendRow(HEADERS);
    recSheet.setFrozenRows(1);
  }
  let setSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!setSheet) {
    setSheet = ss.insertSheet(SHEET_SETTINGS);
    setSheet.getRange('A1:B3').setValues([
      ['設定項目', '內容'],
      ['成員一', '我'],
      ['成員二', '你']
    ]);
  }
  return { recSheet, setSheet };
}

function readNames(setSheet) {
  const vals = setSheet.getRange('B2:B3').getValues();
  const a = String(vals[0][0] || '我').trim() || '我';
  const b = String(vals[1][0] || '你').trim() || '你';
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
  const s = String(val ?? '');
  if (/^[=+\-@]/.test(s)) return "'" + s;
  return s;
}

function splitToLabel(split) {
  if (split === 'other') return '幫對方付';
  if (split === 'self') return '自己付';
  return '各付一半';
}

function labelToSplit(label) {
  const s = String(label || '').trim();
  if (s === '幫對方付' || s === 'other') return 'other';
  if (s === '自己付' || s === 'self') return 'self';
  return 'equal';
}

function readRecords(recSheet, names) {
  const lastRow = recSheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = recSheet.getRange(2, 1, lastRow - 1, 8).getValues();
  const result = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const id = String(r[0] || '').trim();
    const date = formatCellDate(r[1]);
    const name = String(r[2] || '').trim();
    const amount = Number(r[3]);
    if (!id || !date || !name || !isFinite(amount) || amount <= 0) continue;
    const payerLabel = String(r[4] || '').trim();
    const payer = (payerLabel === names.B || payerLabel === 'B') ? 'B' : 'A';
    const split = labelToSplit(r[5]);
    const settled = String(r[6] || '').trim() === '已結清';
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
  const payerName = rec.payer === 'B' ? names.B : names.A;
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
  const lastRow = recSheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = recSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(id).trim()) {
      return i + 2;
    }
  }
  return -1;
}

function checkToken(token) {
  if (!API_TOKEN) return true;
  return String(token || '') === API_TOKEN;
}

function doGet(e) {
  try {
    const token = e && e.parameter ? e.parameter.token : '';
    if (!checkToken(token)) {
      return jsonResponse({ ok: false, error: '同步密碼錯誤' });
    }
    const { recSheet, setSheet } = ensureSheets();
    const names = readNames(setSheet);
    const records = readRecords(recSheet, names);
    return jsonResponse({
      ok: true,
      names: names,
      records: records,
      updatedAt: formatNow()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = e && e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents)
      : {};

    if (!checkToken(body.token)) {
      return jsonResponse({ ok: false, error: '同步密碼錯誤' });
    }

    const { recSheet, setSheet } = ensureSheets();
    let names = readNames(setSheet);
    const action = String(body.action || '');

    if (action === 'ping') {
      return jsonResponse({ ok: true, message: 'pong', names: names });
    }

    if (action === 'add' && body.record) {
      const rec = body.record;
      const existing = findRowById(recSheet, rec.id);
      const rowData = recordToRow(rec, names);
      if (existing > 0) {
        recSheet.getRange(existing, 1, 1, 8).setValues([rowData]);
      } else {
        recSheet.appendRow(rowData);
      }
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    if (action === 'update' && body.record) {
      const rec = body.record;
      const rowIdx = findRowById(recSheet, rec.id);
      const rowData = recordToRow(rec, names);
      if (rowIdx > 0) {
        recSheet.getRange(rowIdx, 1, 1, 8).setValues([rowData]);
      } else {
        recSheet.appendRow(rowData);
      }
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    if (action === 'delete' && body.id) {
      const rowIdx = findRowById(recSheet, body.id);
      if (rowIdx > 0) {
        recSheet.deleteRow(rowIdx);
      }
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    if (action === 'toggleSettled' && body.id) {
      const rowIdx = findRowById(recSheet, body.id);
      if (rowIdx > 0) {
        recSheet.getRange(rowIdx, 7, 1, 2).setValues([[body.settled ? '已結清' : '未結清', formatNow()]]);
      }
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    if (action === 'settleBatch' && Array.isArray(body.ids)) {
      const idSet = {};
      body.ids.forEach(function(id) { idSet[String(id)] = true; });
      const lastRow = recSheet.getLastRow();
      if (lastRow >= 2) {
        const vals = recSheet.getRange(2, 1, lastRow - 1, 8).getValues();
        const now = formatNow();
        let changed = false;
        for (let i = 0; i < vals.length; i++) {
          if (idSet[String(vals[i][0]).trim()]) {
            vals[i][6] = '已結清';
            vals[i][7] = now;
            changed = true;
          }
        }
        if (changed) {
          recSheet.getRange(2, 1, vals.length, 8).setValues(vals);
        }
      }
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    if (action === 'saveNames' && body.names) {
      const oldA = names.A;
      const oldB = names.B;
      const newA = String(body.names.A || '我').trim() || '我';
      const newB = String(body.names.B || '你').trim() || '你';
      setSheet.getRange('B2:B3').setValues([[safeText(newA)], [safeText(newB)]]);

      const lastRow = recSheet.getLastRow();
      if (lastRow >= 2 && (oldA !== newA || oldB !== newB)) {
        const payerRange = recSheet.getRange(2, 5, lastRow - 1, 1);
        const payerVals = payerRange.getValues();
        let changed = false;
        for (let i = 0; i < payerVals.length; i++) {
          const cur = String(payerVals[i][0] || '').trim();
          if (cur === oldA) { payerVals[i][0] = safeText(newA); changed = true; }
          else if (cur === oldB) { payerVals[i][0] = safeText(newB); changed = true; }
        }
        if (changed) payerRange.setValues(payerVals);
      }

      names = { A: newA, B: newB };
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    if (action === 'replaceAll') {
      if (body.names) {
        const newA = String(body.names.A || '我').trim() || '我';
        const newB = String(body.names.B || '你').trim() || '你';
        setSheet.getRange('B2:B3').setValues([[safeText(newA)], [safeText(newB)]]);
        names = { A: newA, B: newB };
      }
      const lastRow = recSheet.getLastRow();
      if (lastRow >= 2) {
        recSheet.deleteRows(2, lastRow - 1);
      }
      const list = Array.isArray(body.records) ? body.records : [];
      if (list.length > 0) {
        const rows = list
          .filter(function(r) { return r && r.id && r.date && r.name && Number(r.amount) > 0; })
          .map(function(r) { return recordToRow(r, names); });
        if (rows.length > 0) {
          recSheet.getRange(2, 1, rows.length, 8).setValues(rows);
        }
      }
      return jsonResponse({ ok: true, names: names, records: readRecords(recSheet, names), updatedAt: formatNow() });
    }

    return jsonResponse({ ok: false, error: '不支援的操作：' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
