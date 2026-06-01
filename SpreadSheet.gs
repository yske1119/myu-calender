/**
 * SpreadSheet.gs - データ操作ユーティリティ
 */

var SS_NAME    = 'myu-calender-data';
var SHEET_NAME = 'Tasks';

// ─── スプレッドシート取得（既存優先・新規作成は最終手段） ──────────
function getOrCreateSpreadsheet() {
  var props = PropertiesService.getScriptProperties();

  // 1) 旧キー 'SPREADSHEET_ID' または 新キー 'SS_ID' を両方確認
  var ssId = props.getProperty('SPREADSHEET_ID') || props.getProperty('SS_ID');

  if (ssId) {
    try {
      var ss = SpreadsheetApp.openById(ssId);
      // 統一キーに書き直し
      props.setProperty('SPREADSHEET_ID', ssId);
      Logger.log('[getOrCreateSpreadsheet] 既存シート使用: ' + ssId);
      return ss;
    } catch (e) {
      Logger.log('[getOrCreateSpreadsheet] openById失敗: ' + e.message);
      // IDをリセットして次の探索へ
      props.deleteProperty('SPREADSHEET_ID');
      props.deleteProperty('SS_ID');
    }
  }

  // 2) DriveApp でファイル名検索（既存を再利用）
  try {
    var files = DriveApp.getFilesByName(SS_NAME);
    if (files.hasNext()) {
      var file = files.next();
      var existingSs = SpreadsheetApp.openById(file.getId());
      props.setProperty('SPREADSHEET_ID', file.getId());
      Logger.log('[getOrCreateSpreadsheet] 名前検索で発見: ' + file.getId());
      return existingSs;
    }
  } catch (e) {
    Logger.log('[getOrCreateSpreadsheet] 名前検索失敗: ' + e.message);
  }

  // 3) それでも見つからない場合のみ新規作成
  Logger.log('[getOrCreateSpreadsheet] 新規作成します');
  var newSs = SpreadsheetApp.create(SS_NAME);
  props.setProperty('SPREADSHEET_ID', newSs.getId());
  return newSs;
}

// ─── Tasksシート取得 ─────────────────────────────────────────────
function getTaskSheet() {
  var ss    = getOrCreateSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = _initSheet(ss);
  }
  return sheet;
}

// ─── シート初期化（ヘッダーのみ・既存データは消さない） ────────────
function _initSheet(ss) {
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    // デフォルトシートをリネームするか新規挿入
    var sheets = ss.getSheets();
    var defaultSheet = null;
    for (var i = 0; i < sheets.length; i++) {
      var n = sheets[i].getName();
      if (n === 'シート1' || n === 'Sheet1' || n === 'Sheet 1') {
        defaultSheet = sheets[i];
        break;
      }
    }
    if (defaultSheet) {
      defaultSheet.setName(SHEET_NAME);
      sheet = defaultSheet;
    } else {
      sheet = ss.insertSheet(SHEET_NAME);
    }
  }

  // ヘッダーが未設定の場合のみ書き込む（既存データは保持）
  if (sheet.getLastRow() === 0) {
    var hdrs = ['日付','区分','タスク名','予定(分)','実績(分)','差分(分)','完了','登録日時'];
    sheet.getRange(1, 1, 1, hdrs.length).setValues([hdrs])
      .setBackground('#1e293b')
      .setFontColor('#94a3b8')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(3, 220);
    Logger.log('[_initSheet] ヘッダー初期化完了');
  }

  return sheet;
}

// ─── 診断用（GASエディタから実行して動作確認） ────────────────────
function diagnose() {
  var ss = getOrCreateSpreadsheet();
  var sheet = getTaskSheet();
  Logger.log('スプレッドシートURL: ' + ss.getUrl());
  Logger.log('シート名: ' + sheet.getName());
  Logger.log('最終行: ' + sheet.getLastRow());
}

// ─── 指定日のタスク一覧取得 ──────────────────────────────────────
function fetchTasksByDate(dateStr) {
  var sheet   = getTaskSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var data  = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var tasks = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (!row[2]) continue;

    var rowDate = row[0];
    if (rowDate instanceof Date) {
      rowDate = Utilities.formatDate(rowDate, 'Asia/Tokyo', 'yyyy-MM-dd');
    } else {
      rowDate = String(rowDate).trim();
    }

    if (rowDate !== dateStr) continue;

    var actualRaw = row[4];
    var hasActual = (actualRaw !== '' && actualRaw !== null && actualRaw !== undefined && !isNaN(Number(actualRaw)) && String(actualRaw) !== '');

    tasks.push({
      rowIndex:     i + 2,
      date:         rowDate,
      period:       String(row[1]),
      taskName:     String(row[2]),
      estimatedMin: Number(row[3]) || 0,
      actualMin:    hasActual ? Number(actualRaw) : '',
      diffMin:      hasActual ? Number(row[5]) : '',
      done:         row[6] === true || row[6] === 'TRUE'
    });
  }

  return tasks;
}

// ─── タスク追加 ──────────────────────────────────────────────────
function insertTask(dateStr, period, taskName, estimatedMin) {
  var sheet = getTaskSheet();
  var ts    = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  sheet.appendRow([dateStr, period, taskName, Number(estimatedMin), '', '', false, ts]);

  // 日付セルをテキスト書式にして Date 自動変換を防ぐ
  var newRow = sheet.getLastRow();
  sheet.getRange(newRow, 1).setNumberFormat('@STRING@');

  Logger.log('[insertTask] row=' + newRow + ' ' + period + ' "' + taskName + '"');
  return newRow;
}

// ─── タスク更新（実績・完了フラグ） ──────────────────────────────
function modifyTask(rowIndex, actualMin, done) {
  var sheet    = getTaskSheet();
  var estMin   = Number(sheet.getRange(rowIndex, 4).getValue());
  var hasActual = (actualMin !== '' && actualMin !== null && actualMin !== undefined && !isNaN(Number(actualMin)));
  var actVal   = hasActual ? Number(actualMin) : '';
  var diffVal  = hasActual ? (Number(actualMin) - estMin) : '';

  sheet.getRange(rowIndex, 5).setValue(actVal);
  sheet.getRange(rowIndex, 6).setValue(diffVal);
  sheet.getRange(rowIndex, 7).setValue(done === true || done === 'true');

  Logger.log('[modifyTask] row=' + rowIndex + ' actual=' + actVal + ' done=' + done);
}

// ─── タスク削除 ──────────────────────────────────────────────────
function removeTask(rowIndex) {
  getTaskSheet().deleteRow(rowIndex);
  Logger.log('[removeTask] row=' + rowIndex);
}

// ─── 過去N日の集計 ────────────────────────────────────────────────
function fetchHistoryData(days) {
  var sheet   = getTaskSheet();
  var lastRow = sheet.getLastRow();
  var now     = new Date();
  var map     = {};

  for (var d = days - 1; d >= 0; d--) {
    var dt  = new Date(now);
    dt.setDate(now.getDate() - d);
    var key = Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy-MM-dd');
    map[key] = { estimated: 0, actual: 0, taskCount: 0 };
  }

  if (lastRow > 1) {
    var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      if (!row[2]) continue;
      var rd = row[0] instanceof Date
        ? Utilities.formatDate(row[0], 'Asia/Tokyo', 'yyyy-MM-dd')
        : String(row[0]).trim();
      if (!map[rd]) continue;
      map[rd].estimated += Number(row[3]) || 0;
      map[rd].actual    += Number(row[4]) || 0;
      map[rd].taskCount += 1;
    }
  }

  return Object.keys(map).sort().map(function(k) {
    return { date: k, estimated: map[k].estimated, actual: map[k].actual, taskCount: map[k].taskCount };
  });
}

// ─── タスク名の更新 ──────────────────────────────────────────────
function updateTaskName(rowIndex, newName) {
  var sheet = getTaskSheet();
  sheet.getRange(rowIndex, 3).setValue(String(newName));
  Logger.log('[updateTaskName] row=' + rowIndex + ' name="' + newName + '"');
}

// ─── タスクの順番入れ替え（同じ日・同じ区分内で上下を入れ替え） ──────
function swapTasks(rowIndex1, rowIndex2) {
  var sheet = getTaskSheet();
  var cols = 8; // A〜H列
  var range1 = sheet.getRange(rowIndex1, 1, 1, cols);
  var range2 = sheet.getRange(rowIndex2, 1, 1, cols);
  var vals1 = range1.getValues();
  var vals2 = range2.getValues();
  range1.setValues(vals2);
  range2.setValues(vals1);
  Logger.log('[swapTasks] row ' + rowIndex1 + ' <-> row ' + rowIndex2);
}

// ─── 予定時間の更新 ──────────────────────────────────────────────
function updateEstimated(rowIndex, newEstMin) {
  var sheet = getTaskSheet();
  sheet.getRange(rowIndex, 4).setValue(Number(newEstMin));
  // 実績があれば差分も再計算
  var actVal = sheet.getRange(rowIndex, 5).getValue();
  if (actVal !== '' && actVal !== null && !isNaN(Number(actVal))) {
    sheet.getRange(rowIndex, 6).setValue(Number(actVal) - Number(newEstMin));
  }
  Logger.log('[updateEstimated] row=' + rowIndex + ' est=' + newEstMin);
}
