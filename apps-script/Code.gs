/**
 * 「A+教學」AI病歷審查程式－整體評分滿意度及意見回饋：Google Apps Script 後端
 *
 * 部署方式：
 * 1. 建立 Google 試算表 →「擴充功能 > Apps Script」，把本檔內容貼到 Code.gs 並儲存。
 * 2. 執行一次 setupSheet（授權後會建立「回饋」工作表與標題列）。
 * 3.「部署 > 新增部署作業 > 網頁應用程式」：執行身分＝我、存取權＝任何人，取得網址。
 * 4. 把網址貼到 index.html 的 CONFIG.ENDPOINT。
 *    之後修改 doPost 需「管理部署作業 > 編輯 > 新版本」；選單函式只要儲存即可執行。
 *
 * 文字欄（人事號、病歷號、住院日…）寫入前一律先 setNumberFormat('@') 再寫正規化值，
 * 不加撇號；所有寫入都經由 writeRow_()。
 */

var SHEET_NAME = '回饋';
var HEADERS = ['提交時間', '人事號', '審查醫師', '職稱', '科別', '病歷序', '病歷代碼', '季別', '審查月份',
  '病歷號', '病人姓名', '學員', '住院日', '病人科別', '主治醫師', '病歷指導評比', '整體評分滿意度', '滿意度說明', '意見回饋', '提交類型'];
var NUMBER_COLS = ['病歷序', '病歷指導評比', '整體評分滿意度'];
var ID_COLS = ['人事號', '病歷號'];            // 識別碼：normalizeId（轉大寫）
var REVIEWERS = { '940977': '甘偉志', 'A80825': '黃琪雅', '940860': '鄭立勤', 'A308B5': '温仁育', 'A408H5': '郭思辰' };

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

function doGet() {
  return json_({ ok: true, service: 'AI chart review feedback' });
}

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    var id = normalizeId(d.reviewerId);
    if (!REVIEWERS[id]) return json_({ ok: false, error: '查無此人事號' });
    var sat = Number(d.satisfaction);
    if (!(sat >= 1 && sat <= 5)) return json_({ ok: false, error: '請選擇整體評分滿意度' });
    var feedback = cleanText_(d.feedback).slice(0, 5000);
    if (/^[=+\-@]/.test(feedback)) feedback = ' ' + feedback;   // 避免被當成公式
    var rec = {
      '提交時間': Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
      '人事號': id,
      '審查醫師': REVIEWERS[id],
      '職稱': cleanText_(d.reviewerTitle),
      '科別': cleanText_(d.dept),
      '病歷序': Number(d.chartOrder) || '',
      '病歷代碼': cleanText_(d.chartId),
      '季別': cleanText_(d.quarter),
      '審查月份': cleanText_(d.month),
      '病歷號': normalizeId(d.chartNo),
      '病人姓名': cleanText_(d.patient),
      '學員': cleanText_(d.student),
      '住院日': cleanText_(d.admitDate),
      '病人科別': cleanText_(d.patientDept),
      '主治醫師': cleanText_(d.attending),
      '病歷指導評比': Number(d.guidance) || '',
      '整體評分滿意度': sat,
      '滿意度說明': cleanText_(d.satisfactionLabel),
      '意見回饋': feedback,
      '提交類型': cleanText_(d.submitType)
    };
    var row = writeRow_(rec);
    return json_({ ok: true, row: row });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/** 唯一的寫入入口：鎖定 → 決定列號 → 設定格式 → 寫入 */
function writeRow_(rec) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet_();
    var r = sh.getLastRow() + 1;
    var formats = HEADERS.map(function (h) { return NUMBER_COLS.indexOf(h) >= 0 ? '0' : '@'; });
    sh.getRange(r, 1, 1, HEADERS.length).setNumberFormats([formats]);
    sh.getRange(r, 1, 1, HEADERS.length).setValues([HEADERS.map(function (h) { return rec[h] == null ? '' : rec[h]; })]);
    SpreadsheetApp.flush();
    return r;
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setNumberFormat('@').setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ===================== 選單：建立、診斷、修復 ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('回饋表工具')
    .addItem('建立／檢查工作表', 'setupSheet')
    .addItem('診斷文字欄', 'diagnoseTextColumns')
    .addItem('修復文字欄（可重複執行）', 'repairTextColumns')
    .addToUi();
}

function setupSheet() {
  var sh = getSheet_();
  textColIndexes_().forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
}

function textColIndexes_() {
  var out = [];
  HEADERS.forEach(function (h, i) { if (NUMBER_COLS.indexOf(h) < 0) out.push(i + 1); });
  return out;
}

/** 列出文字欄的 getValue / getDisplayValue / getFormula / getNumberFormat，判斷撇號在值裡還是文字標記 */
function diagnoseTextColumns() {
  var sh = getSheet_();
  var n = sh.getLastRow() - 1;
  var out = [['列', '欄位', 'getValue', 'typeof', 'getDisplayValue', 'getFormula', 'getNumberFormat']];
  if (n > 0) {
    ['人事號', '病歷號', '住院日', '審查月份'].forEach(function (h) {
      var c = HEADERS.indexOf(h) + 1;
      var rg = sh.getRange(2, c, n, 1);
      var v = rg.getValues(), dv = rg.getDisplayValues(), f = rg.getFormulas(), nf = rg.getNumberFormats();
      for (var i = 0; i < n; i++) out.push([i + 2, h, String(v[i][0]), typeof v[i][0], dv[i][0], f[i][0], nf[i][0]]);
    });
  }
  writeReport_('診斷', out);
}

/**
 * 修復：整欄設為 '@'，再以正規化值重寫整欄。
 * 已被轉成數字的儲存格不自動推算還原，列在「待人工修正」工作表。
 */
function repairTextColumns() {
  var sh = getSheet_();
  var n = sh.getLastRow() - 1;
  var manual = [['列', '欄位', '目前值', '顯示值']];
  if (n > 0) {
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      textColIndexes_().forEach(function (c) {
        var h = HEADERS[c - 1];
        var rg = sh.getRange(2, c, n, 1);
        var v = rg.getValues(), dv = rg.getDisplayValues();
        var fixed = v.map(function (row, i) {
          var x = row[0];
          if (typeof x === 'number' || x instanceof Date) { manual.push([i + 2, h, String(x), dv[i][0]]); return [x]; }
          return [ID_COLS.indexOf(h) >= 0 ? normalizeId(x) : cleanText_(x)];
        });
        sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@');
        // 已成數字的儲存格原值不動（不推算還原），只列入「待人工修正」清單
        rg.setValues(fixed);
      });
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
  writeReport_('待人工修正', manual);
}

function writeReport_(name, rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  sh.getRange(1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows.map(function (r) { return r.map(function (x) { x = String(x); return /^[=+\-@]/.test(x) ? ' ' + x : x; }); }));
  ss.setActiveSheet(sh);
}
