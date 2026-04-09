/**
 * 車両スケジュール 詳細シート
 *
 * - 左側に時間帯（5:00〜25:00、1時間単位）
 * - 車両列: デュトロ、キャラバン、レンタルトラック等
 * - 日付入力時に自動生成
 * - バッチ処理で高速化
 */

// ===== 定数 =====
var SCHEDULE_PREFIX = '運送計画_';
var START_HOUR = 5;
var END_HOUR = 25;
var TIME_SLOTS = END_HOUR - START_HOUR + 1; // 21スロット

/**
 * 指定日付の詳細スケジュールシートを生成
 */
function createDailyScheduleSheet(targetDate) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'yyyy-MM-dd');
  var displayDate = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'M月d日');
  var sheetName = SCHEDULE_PREFIX + dateStr;

  var existingSheet = ss.getSheetByName(sheetName);
  if (existingSheet) {
    ss.deleteSheet(existingSheet);
  }

  var sheet = ss.insertSheet(sheetName);
  var numVehicles = VEHICLE_TYPES.length;
  var numCols = numVehicles + 1;

  // ===== 全データを配列で構築 =====
  var totalRows = 4 + TIME_SLOTS; // ヘッダー4行 + 時間スロット
  var values = [];
  var bgs = [];
  var colors = [];
  var weights = [];
  var aligns = [];

  // 1行目: タイトル
  var row1 = ['運送計画 - ' + displayDate];
  var bg1 = ['#1c4587'];
  var fc1 = ['#ffffff'];
  var fw1 = ['bold'];
  var al1 = ['center'];
  for (var i = 1; i < numCols; i++) {
    row1.push('');
    bg1.push('#1c4587');
    fc1.push('#ffffff');
    fw1.push('bold');
    al1.push('center');
  }
  values.push(row1);
  bgs.push(bg1);
  colors.push(fc1);
  weights.push(fw1);
  aligns.push(al1);

  // 2行目: ドライバー
  var row2 = ['ドライバー'];
  var bg2 = ['#cfe2f3'];
  for (var i = 1; i < numCols; i++) {
    row2.push('');
    bg2.push('#ffffff');
  }
  values.push(row2);
  bgs.push(bg2);
  colors.push(new Array(numCols).fill('#000000'));
  weights.push(['bold'].concat(new Array(numVehicles).fill('normal')));
  aligns.push(['center'].concat(new Array(numVehicles).fill('center')));

  // 3行目: アサイン状況
  var row3 = ['アサイン状況'];
  var bg3 = ['#cfe2f3'];
  for (var i = 1; i < numCols; i++) {
    row3.push('');
    bg3.push('#ffffff');
  }
  values.push(row3);
  bgs.push(bg3);
  colors.push(new Array(numCols).fill('#000000'));
  weights.push(['bold'].concat(new Array(numVehicles).fill('normal')));
  aligns.push(['center'].concat(new Array(numVehicles).fill('center')));

  // 4行目: 車両ヘッダー
  var row4 = ['時間'];
  var bg4 = ['#4a86c8'];
  var fc4 = ['#ffffff'];
  for (var v = 0; v < numVehicles; v++) {
    row4.push(VEHICLE_TYPES[v]);
    bg4.push('#4a86c8');
    fc4.push('#ffffff');
  }
  values.push(row4);
  bgs.push(bg4);
  colors.push(fc4);
  weights.push(new Array(numCols).fill('bold'));
  aligns.push(new Array(numCols).fill('center'));

  // 5行目〜: 時間スロット
  for (var h = 0; h < TIME_SLOTS; h++) {
    var hour = START_HOUR + h;
    var displayHour = hour < 24 ? hour : hour - 24;
    var timeLabel = ('0' + displayHour).slice(-2) + ':00';
    if (hour >= 24) timeLabel += '(翌)';

    var rowVal = [timeLabel];
    var rowBg = ['#e8f0fe'];
    for (var v = 0; v < numVehicles; v++) {
      rowVal.push('');
      rowBg.push((h % 2 === 0) ? '#ffffff' : '#f8f9fa');
    }
    values.push(rowVal);
    bgs.push(rowBg);
    colors.push(new Array(numCols).fill('#000000'));
    weights.push(['bold'].concat(new Array(numVehicles).fill('normal')));
    aligns.push(['center'].concat(new Array(numVehicles).fill('middle')));
  }

  // ===== 概要データを配列に反映 =====
  var dayData = getDataByDate(targetDate);
  if (dayData.length > 0) {
    var vehicleData = {};
    for (var i = 0; i < dayData.length; i++) {
      var v = dayData[i].vehicle;
      if (!vehicleData[v]) vehicleData[v] = [];
      vehicleData[v].push(dayData[i]);
    }

    for (var v = 0; v < numVehicles; v++) {
      var vehicleName = VEHICLE_TYPES[v];
      var col = v + 1; // 配列インデックス（0始まり）
      var entries = vehicleData[vehicleName];
      if (!entries || entries.length === 0) continue;

      // ドライバー・アサイン状況
      var drivers = [];
      var worstStatus = 'アサイン済み';
      for (var e = 0; e < entries.length; e++) {
        if (entries[e].driver && drivers.indexOf(entries[e].driver) === -1) {
          drivers.push(entries[e].driver);
        }
        var st = entries[e].assignStatus;
        if (st === '未手配') worstStatus = '未手配';
        else if (st === '手配中' && worstStatus !== '未手配') worstStatus = '手配中';
      }
      if (drivers.length > 0) values[1][col] = drivers.join(', ');
      if (worstStatus) values[2][col] = worstStatus;

      // 時間スロットに案件を反映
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
          var rowIdx = 4 + slot; // 配列インデックス
          var existing = values[rowIdx][col];
          if (existing) {
            values[rowIdx][col] = existing + '\n---\n' + cellText;
          } else {
            values[rowIdx][col] = cellText;
          }
          bgs[rowIdx][col] = '#d9e2f3';
        }
      }
    }
  }

  // ===== 一括書き込み =====
  var fullRange = sheet.getRange(1, 1, totalRows, numCols);
  fullRange.setValues(values);
  fullRange.setBackgrounds(bgs);
  fullRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  fullRange.setVerticalAlignment('middle');
  fullRange.setFontSize(9);

  // タイトル行マージ・フォントサイズ
  sheet.getRange(1, 1, 1, numCols).merge();
  sheet.getRange(1, 1).setFontSize(14);

  // 罫線
  sheet.getRange(4, 1, TIME_SLOTS + 1, numCols)
    .setBorder(true, true, true, true, true, true, '#b7b7b7', SpreadsheetApp.BorderStyle.SOLID);

  // 列幅・行高さ
  sheet.setColumnWidth(1, 90);
  for (var v = 0; v < numVehicles; v++) {
    sheet.setColumnWidth(v + 2, 200);
  }

  // フリーズ
  sheet.setFrozenColumns(1);
  sheet.setFrozenRows(4);

  SpreadsheetApp.flush();
  return sheet;
}

/**
 * 時刻をパースして時間（整数）を返す
 */
function parseTime(timeValue) {
  if (timeValue === null || timeValue === undefined || timeValue === '') return null;
  if (timeValue instanceof Date) return timeValue.getHours();
  if (typeof timeValue === 'string') {
    var match = timeValue.match(/(\d{1,2}):?(\d{2})?/);
    if (match) return parseInt(match[1], 10);
  }
  if (typeof timeValue === 'number') {
    if (timeValue >= 0 && timeValue < 1) return Math.floor(timeValue * 24);
    if (timeValue >= 0 && timeValue <= 25) return Math.floor(timeValue);
  }
  return null;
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
