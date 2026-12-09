/**
 * 「A+教學」AI病歷審查程式－整體評分滿意度及意見回饋：Google Apps Script 後端
 *
 * 寫入目標：試算表 1enrvLQYVYgtQ0Fn2yIUQkiC-w0io4J4U02je6CavqNQ 的「滿意度及意見回饋」分頁
 *
 * 部署方式（建議從該試算表開啟，選單才會出現）：
 * 1. 開啟試算表 →「擴充功能 > Apps Script」，把本檔內容整份貼到 Code.gs 並儲存。
 * 2. 在編輯器選 setupSheet 執行一次（第一次會要求授權）：寫入／補齊表頭並把文字欄設為純文字。
 * 3. 右上「部署 > 新增部署作業」，類型選「網頁應用程式」：
 *      執行身分＝我、誰可以存取＝任何人 → 部署，複製結尾為 /exec 的網址。
 * 4. 把網址填入 index.html 的 CONFIG.ENDPOINT，commit 並 push。
 *
 * 提醒：選單函式（setupSheet、驗收測試、診斷、修復）只要儲存即可執行，不必重新部署；
 *      只有修改 doPost／doGet 時，才需要「管理部署作業 > 編輯 > 版本：新版本」。
 *
 * 規則：人事號、病歷號、住院日等文字欄，寫入前先 setNumberFormat('@') 再寫正規化值，
 *      不加撇號；所有寫入都經由 writeRange_()。表頭依欄名對應，欄位順序可自行調整。
 */

var SPREADSHEET_ID = '1enrvLQYVYgtQ0Fn2yIUQkiC-w0io4J4U02je6CavqNQ';
var SHEET_NAME = '滿意度及意見回饋';

var HEADERS = [
  '提交時間', '提交類型', '人事號', '審查醫師', '職稱', '科別',
  '病歷序', '病歷代碼', '季別', '審查月份', '病歷號', '病人姓名', '病人科別', '住院日',
  '主治醫師', '學員', '病歷指導評比', '整體評分滿意度', '滿意度說明', '意見回饋'
];
var NUMBER_COLS = ['病歷序', '病歷指導評比', '整體評分滿意度'];   // 其餘欄位一律純文字 '@'
var ID_COLS = ['人事號', '病歷號'];                              // 識別碼：normalizeId（轉大寫）
var TEXT_CHECK_COLS = ['人事號', '病歷號', '住院日', '審查月份'];  // 驗收、診斷的重點欄
var SAT_LABELS = { 1: '非常不滿意', 2: '不滿意', 3: '普通', 4: '滿意', 5: '非常滿意' };

var REVIEWERS = {
  '940977': { name: '甘偉志', title: '主任', dept: '內科' },
  'A80825': { name: '黃琪雅', title: '醫師', dept: '內科' },
  '940860': { name: '鄭立勤', title: '主任', dept: '外科' },
  'A308B5': { name: '温仁育', title: '醫師', dept: '婦產科' },
  'A408H5': { name: '郭思辰', title: '醫師', dept: '兒科' },
  '920839': { name: '葉敬淳', title: '醫師', dept: '外科' }
};

/** 與 index.html 使用同一個正規化函式 */
function normalizeId(v) {
  return String(v == null ? '' : v)
    .normalize('NFKC')                      // 全形轉半形：８６０７Ｅ７、＇
    .replace(/[​-‍﻿]/g, '')  // 移除零寬字元（複製貼上常夾帶）
    .trim()
    .replace(/^['‘’]+/, '')                 // 移除開頭撇號，含 iPhone 智慧型標點的彎撇號
    .trim()
    .toUpperCase();
}

/** 其餘文字欄：只去開頭撇號＋trim，不轉大寫 */
function cleanText_(v) {
  return String(v == null ? '' : v).replace(/^['‘’]+/, '').trim();
}

function formatFor_(header) {
  return NUMBER_COLS.indexOf(header) >= 0 ? '0' : '@';
}

/* ======================== 網頁應用程式 ======================== */

function doGet() {
  return json_({ ok: true, service: 'AI chart review feedback', sheet: SHEET_NAME });
}

function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var rec = buildRecord_(d);
    if (rec.error) return json_({ ok: false, error: rec.error });
    var row = appendRecord_(getSheet_(), rec.data);
    return json_({ ok: true, row: row });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

/** 把網頁送來的資料轉成「欄名 → 值」；人事號不在名單內或未選滿意度則回傳錯誤 */
function buildRecord_(d) {
  var id = normalizeId(d.reviewerId);
  var rv = REVIEWERS[id];
  if (!rv) return { error: '查無此人事號：' + id };
  var sat = Number(d.satisfaction);
  if (!(sat >= 1 && sat <= 5 && Math.floor(sat) === sat)) return { error: '請選擇整體評分滿意度（1–5）' };
  var guidance = Number(d.guidance);
  return {
    data: {
      '提交時間': Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
      '提交類型': cleanText_(d.submitType) || '首次',
      '人事號': id,
      '審查醫師': rv.name,
      '職稱': rv.title,
      '科別': rv.dept,
      '病歷序': Number(d.chartOrder) || '',
      '病歷代碼': cleanText_(d.chartId),
      '季別': cleanText_(d.quarter),
      '審查月份': cleanText_(d.month),
      '病歷號': normalizeId(d.chartNo),
      '病人姓名': cleanText_(d.patient),
      '病人科別': cleanText_(d.patientDept),
      '住院日': cleanText_(d.admitDate),
      '主治醫師': cleanText_(d.attending),
      '學員': cleanText_(d.student),
      '病歷指導評比': isFinite(guidance) && d.guidance !== '' && d.guidance != null ? guidance : '',
      '整體評分滿意度': sat,
      '滿意度說明': SAT_LABELS[sat],
      '意見回饋': String(d.feedback == null ? '' : d.feedback).trim().slice(0, 5000)
    }
  };
}

/* ======================== 共用寫入 ======================== */

/** 唯一的寫值函式：先設定格式，再寫值；文字格不加撇號 */
function writeRange_(range, values, formats) {
  range.setNumberFormats(formats);
  range.setValues(values.map(function (row, i) {
    return row.map(function (v, j) {
      if (formats[i][j] !== '@') return v;
      v = v == null ? '' : String(v);
      return /^=/.test(v) ? ' ' + v : v;          // 避免文字被當成公式
    });
  }));
}

/** 新增一列：鎖定 → 確認表頭 → 決定列號 → 設定格式 → 寫入 */
function appendRecord_(sh, data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var headers = ensureHeaders_(sh);
    var r = sh.getLastRow() + 1;
    var values = headers.map(function (h) { return Object.prototype.hasOwnProperty.call(data, h) ? data[h] : ''; });
    writeRange_(sh.getRange(r, 1, 1, headers.length), [values], [headers.map(formatFor_)]);
    SpreadsheetApp.flush();
    return r;
  } finally {
    lock.releaseLock();
  }
}

/** 讀取第 1 列表頭；空白則寫入預設表頭，缺少的欄位補在最右邊。回傳目前表頭陣列 */
function ensureHeaders_(sh) {
  var lastCol = sh.getLastColumn();
  var current = lastCol > 0
    ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return cleanText_(h); })
    : [];
  while (current.length && current[current.length - 1] === '') current.pop();
  if (!current.length) {
    writeRange_(sh.getRange(1, 1, 1, HEADERS.length), [HEADERS], [HEADERS.map(function () { return '@'; })]);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    return HEADERS.slice();
  }
  var missing = HEADERS.filter(function (h) { return current.indexOf(h) < 0; });
  if (missing.length) {
    writeRange_(sh.getRange(1, current.length + 1, 1, missing.length), [missing], [missing.map(function () { return '@'; })]);
    sh.getRange(1, current.length + 1, 1, missing.length).setFontWeight('bold');
    current = current.concat(missing);
  }
  return current;
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getSheet_() {
  var ss = getSpreadsheet_();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function colIndex_(headers, name) {
  return headers.indexOf(name) + 1;   // 0 = 不存在
}

/* ======================== 選單 ======================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('回饋表工具')
    .addItem('建立／檢查表頭', 'setupSheet')
    .addItem('驗收測試（8607E7／B41242）', 'runAcceptanceTest')
    .addItem('診斷文字欄', 'diagnoseTextColumns')
    .addItem('修復文字欄（可重複執行）', 'repairTextColumns')
    .addToUi();
}

/** 寫入／補齊表頭，並把各欄（第 2 列以下）設成對應格式。可重複執行 */
function setupSheet() {
  var sh = getSheet_();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var headers;
  try {
    headers = ensureHeaders_(sh);
    var rows = Math.max(sh.getMaxRows() - 1, 1);
    headers.forEach(function (h, i) { sh.getRange(2, i + 1, rows, 1).setNumberFormat(formatFor_(h)); });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  notify_('表頭已就緒（共 ' + headers.length + ' 欄）：\n' + headers.join('、'));
}

/**
 * 驗收：在暫存分頁用同一套寫入流程寫兩列（8607e7 全形／B41242），
 * 讀回確認 getNumberFormat()==='@'、typeof getValue()==='string'、getValue() 與 getDisplayValue() 都等於正規化值。
 * 完成後刪除暫存分頁，不影響正式資料。
 */
function runAcceptanceTest() {
  var ss = getSpreadsheet_();
  var tmpName = '_驗收測試_' + new Date().getTime();
  var sh = ss.insertSheet(tmpName);
  var lines = [];
  var pass = true;
  try {
    var cases = [
      { '人事號': normalizeId('８６０７ｅ７'), '病歷號': normalizeId(" '14516094"), '住院日': cleanText_('115/09/04'), '審查月份': '115年9月', '病歷序': 1, '整體評分滿意度': 4 },
      { '人事號': normalizeId('‘b41242 '), '病歷號': normalizeId('0012345'), '住院日': cleanText_("'115/10/01"), '審查月份': '115年10月', '病歷序': 2, '整體評分滿意度': 5 }
    ];
    var expect = [
      { '人事號': '8607E7', '病歷號': '14516094', '住院日': '115/09/04', '審查月份': '115年9月' },
      { '人事號': 'B41242', '病歷號': '0012345', '住院日': '115/10/01', '審查月份': '115年10月' }
    ];
    cases.forEach(function (c) { appendRecord_(sh, c); });
    var headers = ensureHeaders_(sh);
    expect.forEach(function (exp, i) {
      TEXT_CHECK_COLS.forEach(function (h) {
        var cell = sh.getRange(i + 2, colIndex_(headers, h));
        var v = cell.getValue(), dv = cell.getDisplayValue(), nf = cell.getNumberFormat();
        var ok = nf === '@' && typeof v === 'string' && v === exp[h] && dv === exp[h];
        if (!ok) pass = false;
        lines.push((ok ? '✔ ' : '✘ ') + h + '：value=' + v + '（' + typeof v + '）display=' + dv + ' format=' + nf);
      });
    });
  } catch (err) {
    pass = false;
    lines.push('✘ 發生錯誤：' + err);
  } finally {
    ss.deleteSheet(sh);
  }
  notify_((pass ? '驗收通過' : '驗收未通過') + '\n' + lines.join('\n'));
}

/** 列出文字欄的 getValue／getDisplayValue／getFormula／getNumberFormat，判斷撇號在值裡還是文字標記 */
function diagnoseTextColumns() {
  var sh = getSheet_();
  var headers = ensureHeaders_(sh);
  var n = sh.getLastRow() - 1;
  var out = [['列', '欄位', 'getValue', 'typeof', 'getDisplayValue', 'getFormula', 'getNumberFormat']];
  if (n > 0) {
    TEXT_CHECK_COLS.forEach(function (h) {
      var c = colIndex_(headers, h);
      if (!c) return;
      var rg = sh.getRange(2, c, n, 1);
      var v = rg.getValues(), dv = rg.getDisplayValues(), f = rg.getFormulas(), nf = rg.getNumberFormats();
      for (var i = 0; i < n; i++) out.push([i + 2, h, String(v[i][0]), typeof v[i][0], dv[i][0], f[i][0], nf[i][0]]);
    });
  }
  writeReport_('診斷', out);
}

/**
 * 修復：每個文字欄先整欄設為 '@'，再以正規化值重寫該欄所有文字儲存格（可重複執行）。
 * 已被轉成數字或日期的儲存格不自動推算還原，原值保留，列在「待人工修正」分頁，請對照人事資料修正。
 */
function repairTextColumns() {
  var sh = getSheet_();
  var manual = [['列', '欄位', '目前值', '顯示值']];
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var headers = ensureHeaders_(sh);
    var n = sh.getLastRow() - 1;
    if (n > 0) {
      headers.forEach(function (h, idx) {
        if (formatFor_(h) !== '@') return;
        var c = idx + 1;
        var v = sh.getRange(2, c, n, 1).getValues();
        var dv = sh.getRange(2, c, n, 1).getDisplayValues();
        sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
        for (var i = 0; i < n; i++) {
          var x = v[i][0];
          if (typeof x === 'number' || x instanceof Date) { manual.push([i + 2, h, String(x), dv[i][0]]); continue; }
          var fixed = ID_COLS.indexOf(h) >= 0 ? normalizeId(x) : (h === '意見回饋' ? String(x).trim() : cleanText_(x));
          writeRange_(sh.getRange(i + 2, c), [[fixed]], [['@']]);
        }
      });
      SpreadsheetApp.flush();
    }
  } finally {
    lock.releaseLock();
  }
  writeReport_('待人工修正', manual);
}

function writeReport_(name, rows) {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  writeRange_(sh.getRange(1, 1, rows.length, rows[0].length), rows,
    rows.map(function (r) { return r.map(function () { return '@'; }); }));
  ss.setActiveSheet(sh);
}

function notify_(msg) {
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* 從編輯器執行時沒有 UI，可看執行紀錄 */ }
}
