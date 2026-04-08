/**
 * シフト表 概要シート セットアップ
 *
 * 議事録に基づき、シフト表の概要シートを作成する。
 * 各案件の日付・車両・ドライバー情報を一覧管理し、
 * 日付入力時に詳細スケジュールシートを自動生成する。
 */

// ===== 定数 =====
var OVERVIEW_SHEET_NAME = 'シフト表_概要';

var VEHICLE_TYPES = [
  'デュトロ（自社トラック）',
  'キャラバン',
  'レンタルトラック1',
  'レンタルトラック2'
];

var OVERVIEW_HEADERS = [
  '日付',
  '案件名',
  '車両',
  '出発地',
  '到着地',
  '出発時刻',
  '到着予定時刻',
  'ドライバー',
  'アサイン状況',
  '備考'
];

var ASSIGN_STATUS_OPTIONS = ['未手配', '手配中', 'アサイン済み'];

/**
 * メニューにカスタムメニューを追加
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('シフト表管理')
    .addItem('概要シートを初期化', 'initOverviewSheet')
    .addSeparator()
    .addItem('全体運送計画を生成・更新', 'createConsolidatedSchedule')
    .addItem('選択日の詳細スケジュールを生成', 'generateSelectedDateSchedule')
    .addItem('全日程の詳細スケジュールを一括生成', 'generateAllSchedules')
    .addSeparator()
    .addItem('サンプルデータを投入', 'insertSampleData')
    .addItem('トリガーを設定（自動更新）', 'setupTriggers')
    .addToUi();
}

/**
 * 概要シートを初期化する
 */
function initOverviewSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(OVERVIEW_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(OVERVIEW_SHEET_NAME);
  } else {
    sheet.clear();
  }

  // ヘッダー設定
  var headerRange = sheet.getRange(1, 1, 1, OVERVIEW_HEADERS.length);
  headerRange.setValues([OVERVIEW_HEADERS]);
  headerRange.setBackground('#4a86c8');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('center');

  // 列幅設定
  var colWidths = [100, 150, 180, 120, 120, 100, 100, 100, 100, 200];
  for (var i = 0; i < colWidths.length; i++) {
    sheet.setColumnWidth(i + 1, colWidths[i]);
  }

  // 日付列のフォーマット
  sheet.getRange('A2:A100').setNumberFormat('yyyy/MM/dd');

  // 車両プルダウン
  var vehicleRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(VEHICLE_TYPES, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('C2:C100').setDataValidation(vehicleRule);

  // アサイン状況プルダウン
  var assignRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(ASSIGN_STATUS_OPTIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('I2:I100').setDataValidation(assignRule);

  // 時刻列のフォーマット
  sheet.getRange('F2:G100').setNumberFormat('HH:mm');

  // 条件付き書式: アサイン状況
  applyAssignStatusFormatting(sheet);

  // フィルター設定
  sheet.getRange(1, 1, 1, OVERVIEW_HEADERS.length).createFilter();

  // シートを保護（ヘッダー行）
  var protection = sheet.getRange(1, 1, 1, OVERVIEW_HEADERS.length).protect();
  protection.setDescription('ヘッダー行保護');
  protection.setWarningOnly(true);

  SpreadsheetApp.getUi().alert('概要シートを初期化しました。');
}

/**
 * アサイン状況に条件付き書式を適用
 */
function applyAssignStatusFormatting(sheet) {
  // 未手配: 赤背景
  var ruleRed = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('未手配')
    .setBackground('#f4cccc')
    .setFontColor('#cc0000')
    .setRanges([sheet.getRange('I2:I100')])
    .build();

  // 手配中: 黄背景
  var ruleYellow = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('手配中')
    .setBackground('#fff2cc')
    .setFontColor('#b45f06')
    .setRanges([sheet.getRange('I2:I100')])
    .build();

  // アサイン済み: 緑背景
  var ruleGreen = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('アサイン済み')
    .setBackground('#d9ead3')
    .setFontColor('#38761d')
    .setRanges([sheet.getRange('I2:I100')])
    .build();

  var rules = sheet.getConditionalFormatRules();
  rules.push(ruleRed);
  rules.push(ruleYellow);
  rules.push(ruleGreen);
  sheet.setConditionalFormatRules(rules);
}

/**
 * 概要シートからユニークな日付一覧を取得
 */
function getUniqueDates() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(OVERVIEW_SHEET_NAME);
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var uniqueDates = {};
  var result = [];

  for (var i = 0; i < dates.length; i++) {
    if (dates[i][0] instanceof Date) {
      var key = Utilities.formatDate(dates[i][0], 'Asia/Tokyo', 'yyyy-MM-dd');
      if (!uniqueDates[key]) {
        uniqueDates[key] = true;
        result.push(dates[i][0]);
      }
    }
  }

  result.sort(function(a, b) { return a - b; });
  return result;
}

/**
 * 指定日付の案件データを取得
 */
function getDataByDate(targetDate) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(OVERVIEW_SHEET_NAME);
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, OVERVIEW_HEADERS.length).getValues();
  var targetKey = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'yyyy-MM-dd');
  var result = [];

  for (var i = 0; i < data.length; i++) {
    if (data[i][0] instanceof Date) {
      var key = Utilities.formatDate(data[i][0], 'Asia/Tokyo', 'yyyy-MM-dd');
      if (key === targetKey) {
        result.push({
          date: data[i][0],
          projectName: data[i][1],
          vehicle: data[i][2],
          departure: data[i][3],
          destination: data[i][4],
          departureTime: data[i][5],
          arrivalTime: data[i][6],
          driver: data[i][7],
          assignStatus: data[i][8],
          note: data[i][9]
        });
      }
    }
  }

  return result;
}
