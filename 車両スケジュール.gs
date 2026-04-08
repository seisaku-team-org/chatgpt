/**
 * 車両スケジュール 詳細シート
 *
 * 議事録の要件:
 * - 左側に時間帯（5:00〜25:00、1時間単位）
 * - 車両列: デュトロ、キャラバン、レンタルトラック等
 * - 日付入力時に自動生成
 * - 案件名・行先・ドライバー情報を表示
 * - 車両の空き状況が一目でわかる
 */

// ===== 定数 =====
var SCHEDULE_PREFIX = '運送計画_';
var START_HOUR = 5;   // 5:00開始
var END_HOUR = 25;    // 25:00（翌1:00）まで
var TIME_SLOTS = END_HOUR - START_HOUR + 1; // 21スロット

/**
 * 指定日付の詳細スケジュールシートを生成
 */
function createDailyScheduleSheet(targetDate) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'yyyy-MM-dd');
  var displayDate = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'M月d日');
  var sheetName = SCHEDULE_PREFIX + dateStr;

  // 既存シートがあれば削除して再作成
  var existingSheet = ss.getSheetByName(sheetName);
  if (existingSheet) {
    ss.deleteSheet(existingSheet);
  }

  var sheet = ss.insertSheet(sheetName);

  // ----- ヘッダーエリア（1〜3行目） -----
  // タイトル行
  sheet.getRange(1, 1).setValue('運送計画 - ' + displayDate);
  sheet.getRange(1, 1, 1, VEHICLE_TYPES.length + 1).merge();
  sheet.getRange(1, 1)
    .setFontSize(14)
    .setFontWeight('bold')
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  // ドライバー情報行
  sheet.getRange(2, 1).setValue('ドライバー');
  sheet.getRange(2, 1)
    .setFontWeight('bold')
    .setBackground('#cfe2f3')
    .setHorizontalAlignment('center');

  // アサイン状況行
  sheet.getRange(3, 1).setValue('アサイン状況');
  sheet.getRange(3, 1)
    .setFontWeight('bold')
    .setBackground('#cfe2f3')
    .setHorizontalAlignment('center');

  // 車両ヘッダー（2〜3行目のB列以降）
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    var col = v + 2;
    sheet.getRange(2, col).setValue('');  // ドライバー名入力欄
    sheet.getRange(3, col).setValue('');  // アサイン状況入力欄
    sheet.getRange(2, col).setBackground('#ffffff');
    sheet.getRange(3, col).setBackground('#ffffff');
  }

  // ----- 車両名ヘッダー（4行目） -----
  sheet.getRange(4, 1).setValue('時間');
  sheet.getRange(4, 1)
    .setFontWeight('bold')
    .setBackground('#4a86c8')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    var col = v + 2;
    sheet.getRange(4, col).setValue(VEHICLE_TYPES[v]);
    sheet.getRange(4, col)
      .setFontWeight('bold')
      .setBackground('#4a86c8')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
  }

  // ----- 時間スロット（5行目〜） -----
  for (var h = 0; h < TIME_SLOTS; h++) {
    var hour = START_HOUR + h;
    var displayHour = hour < 24 ? hour : hour - 24;
    var timeLabel = ('0' + displayHour).slice(-2) + ':00';
    if (hour >= 24) {
      timeLabel = timeLabel + '(翌)';
    }
    var row = h + 5;

    sheet.getRange(row, 1).setValue(timeLabel);
    sheet.getRange(row, 1)
      .setFontWeight('bold')
      .setBackground('#e8f0fe')
      .setHorizontalAlignment('center');

    // 各車両列に空セルを用意（背景色を交互に）
    for (var v = 0; v < VEHICLE_TYPES.length; v++) {
      var col = v + 2;
      var bgColor = (h % 2 === 0) ? '#ffffff' : '#f8f9fa';
      sheet.getRange(row, col).setBackground(bgColor);
    }
  }

  // ----- 概要シートのデータを反映 -----
  var dayData = getDataByDate(targetDate);
  populateScheduleFromData(sheet, dayData);

  // ----- 書式設定 -----
  // 列幅
  sheet.setColumnWidth(1, 90);
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    sheet.setColumnWidth(v + 2, 200);
  }

  // 行の高さ
  for (var r = 5; r <= 5 + TIME_SLOTS - 1; r++) {
    sheet.setRowHeight(r, 40);
  }

  // 罫線
  var dataRange = sheet.getRange(4, 1, TIME_SLOTS + 1, VEHICLE_TYPES.length + 1);
  dataRange.setBorder(true, true, true, true, true, true,
    '#b7b7b7', SpreadsheetApp.BorderStyle.SOLID);

  // ヘッダーエリア罫線
  var headerRange = sheet.getRange(2, 1, 2, VEHICLE_TYPES.length + 1);
  headerRange.setBorder(true, true, true, true, true, true,
    '#b7b7b7', SpreadsheetApp.BorderStyle.SOLID);

  // アサイン状況のプルダウン
  var assignRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(ASSIGN_STATUS_OPTIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(3, 2, 1, VEHICLE_TYPES.length).setDataValidation(assignRule);

  // 凡例エリア（右端）
  addLegend(sheet);

  // フリーズ（時間列固定）
  sheet.setFrozenColumns(1);
  sheet.setFrozenRows(4);

  return sheet;
}

/**
 * 概要シートのデータを詳細スケジュールに反映
 */
function populateScheduleFromData(sheet, dayData) {
  if (!dayData || dayData.length === 0) return;

  // 車両ごとにデータをグループ化
  var vehicleData = {};
  for (var i = 0; i < dayData.length; i++) {
    var entry = dayData[i];
    var vehicle = entry.vehicle;
    if (!vehicleData[vehicle]) {
      vehicleData[vehicle] = [];
    }
    vehicleData[vehicle].push(entry);
  }

  // 各車両の情報を反映
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    var vehicleName = VEHICLE_TYPES[v];
    var col = v + 2;
    var entries = vehicleData[vehicleName];

    if (!entries || entries.length === 0) continue;

    // ドライバー名とアサイン状況を反映（最初のエントリから）
    var drivers = [];
    var statuses = [];
    for (var e = 0; e < entries.length; e++) {
      if (entries[e].driver && drivers.indexOf(entries[e].driver) === -1) {
        drivers.push(entries[e].driver);
      }
      if (entries[e].assignStatus && statuses.indexOf(entries[e].assignStatus) === -1) {
        statuses.push(entries[e].assignStatus);
      }
    }
    if (drivers.length > 0) {
      sheet.getRange(2, col).setValue(drivers.join(', '));
    }
    if (statuses.length > 0) {
      // 未手配が1つでもあれば未手配を優先表示
      if (statuses.indexOf('未手配') >= 0) {
        sheet.getRange(3, col).setValue('未手配');
      } else if (statuses.indexOf('手配中') >= 0) {
        sheet.getRange(3, col).setValue('手配中');
      } else {
        sheet.getRange(3, col).setValue('アサイン済み');
      }
    }

    // 時間帯にスケジュールを反映
    for (var e = 0; e < entries.length; e++) {
      var entry = entries[e];
      var depTime = parseTime(entry.departureTime);
      var arrTime = parseTime(entry.arrivalTime);

      if (depTime === null || arrTime === null) continue;

      var startSlot = Math.max(depTime - START_HOUR, 0);
      var endSlot = Math.min(arrTime - START_HOUR, TIME_SLOTS - 1);

      var cellText = entry.projectName;
      if (entry.departure && entry.destination) {
        cellText += '\n' + entry.departure + ' → ' + entry.destination;
      }

      for (var slot = startSlot; slot <= endSlot; slot++) {
        var row = slot + 5;
        var existingValue = sheet.getRange(row, col).getValue();
        if (existingValue) {
          sheet.getRange(row, col).setValue(existingValue + '\n---\n' + cellText);
        } else {
          sheet.getRange(row, col).setValue(cellText);
        }

        // 使用中セルの色付け
        sheet.getRange(row, col)
          .setBackground('#d9e2f3')
          .setVerticalAlignment('middle')
          .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
          .setFontSize(9);
      }
    }
  }
}

/**
 * 時刻をパースして時間（整数）を返す
 * Date/文字列/数値に対応
 */
function parseTime(timeValue) {
  if (timeValue === null || timeValue === undefined || timeValue === '') return null;

  if (timeValue instanceof Date) {
    return timeValue.getHours();
  }

  if (typeof timeValue === 'string') {
    var match = timeValue.match(/(\d{1,2}):?(\d{2})?/);
    if (match) {
      return parseInt(match[1], 10);
    }
  }

  if (typeof timeValue === 'number') {
    if (timeValue >= 0 && timeValue < 1) {
      return Math.floor(timeValue * 24);
    }
    if (timeValue >= 0 && timeValue <= 25) {
      return Math.floor(timeValue);
    }
  }

  return null;
}

/**
 * 凡例を追加
 */
function addLegend(sheet) {
  var legendCol = VEHICLE_TYPES.length + 3;

  sheet.getRange(4, legendCol).setValue('【凡例】');
  sheet.getRange(4, legendCol).setFontWeight('bold');

  sheet.getRange(5, legendCol).setValue('■ 使用中');
  sheet.getRange(5, legendCol).setBackground('#d9e2f3');

  sheet.getRange(6, legendCol).setValue('□ 空き');
  sheet.getRange(6, legendCol).setBackground('#ffffff');

  sheet.getRange(7, legendCol).setValue('');
  sheet.getRange(8, legendCol).setValue('【アサイン状況】');
  sheet.getRange(8, legendCol).setFontWeight('bold');

  sheet.getRange(9, legendCol).setValue('未手配');
  sheet.getRange(9, legendCol).setBackground('#f4cccc').setFontColor('#cc0000');

  sheet.getRange(10, legendCol).setValue('手配中');
  sheet.getRange(10, legendCol).setBackground('#fff2cc').setFontColor('#b45f06');

  sheet.getRange(11, legendCol).setValue('アサイン済み');
  sheet.getRange(11, legendCol).setBackground('#d9ead3').setFontColor('#38761d');

  sheet.setColumnWidth(legendCol, 140);
}

/**
 * 選択中のセルの日付で詳細スケジュールを生成
 */
function generateSelectedDateSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var activeSheet = ss.getActiveSheet();

  if (activeSheet.getName() !== OVERVIEW_SHEET_NAME) {
    SpreadsheetApp.getUi().alert('概要シートで日付セルを選択してから実行してください。');
    return;
  }

  var cell = ss.getActiveCell();
  if (cell.getColumn() !== 1 || cell.getRow() < 2) {
    SpreadsheetApp.getUi().alert('A列の日付セルを選択してください。');
    return;
  }

  var dateValue = cell.getValue();
  if (!(dateValue instanceof Date)) {
    SpreadsheetApp.getUi().alert('有効な日付を入力してください。');
    return;
  }

  var newSheet = createDailyScheduleSheet(dateValue);
  ss.setActiveSheet(newSheet);

  var displayDate = Utilities.formatDate(dateValue, 'Asia/Tokyo', 'M月d日');
  SpreadsheetApp.getUi().alert(displayDate + 'の運送計画シートを生成しました。');
}

/**
 * 全日程の詳細スケジュールを一括生成
 */
function generateAllSchedules() {
  var dates = getUniqueDates();

  if (dates.length === 0) {
    SpreadsheetApp.getUi().alert('概要シートに日付データがありません。');
    return;
  }

  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    '確認',
    dates.length + '日分のスケジュールシートを生成します。よろしいですか？',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) return;

  for (var i = 0; i < dates.length; i++) {
    createDailyScheduleSheet(dates[i]);
  }

  SpreadsheetApp.getUi().alert(dates.length + '日分の運送計画シートを生成しました。');
}
