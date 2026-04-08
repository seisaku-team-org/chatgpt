/**
 * 全体運送計画シート
 *
 * 全日程・全車両のスケジュールを1枚のシートに統合表示する。
 * 概要シートのデータから自動生成され、
 * 車両の空き状況や案件の重複が一目でわかる。
 *
 * レイアウト（日付ごとにセクションを縦に積む）:
 *   ┌────────────────────────────────────────────────┐
 *   │ ■ 4月13日（月）                                  │
 *   ├───────┬──────────┬─────────┬────────┬────────┤
 *   │ 時間   │ デュトロ   │ キャラバン │ レンタル1 │ レンタル2 │
 *   │ドライバー│          │          │         │         │
 *   │アサイン │ 未手配    │          │ 未手配   │         │
 *   ├───────┼──────────┼─────────┼────────┼────────┤
 *   │ 05:00  │          │          │         │         │
 *   │ 06:00  │ タイ人搬入 │          │         │         │
 *   │ ...    │          │          │         │         │
 *   └────────────────────────────────────────────────┘
 */

var CONSOLIDATED_SHEET_NAME = '全体運送計画';

// 案件ごとの色分け（案件名に部分一致で判定）
var PROJECT_COLORS = {
  'タイ人': '#c9daf8',
  'モノai': '#d9ead3',
  'モノAI': '#d9ead3',
  'クラフト': '#fce5cd',
  'PDR': '#d9d2e9',
  'pdr': '#d9d2e9',
  'W2': '#f4cccc',
  'w2': '#f4cccc',
  'アトラス': '#fff2cc',
  '梱包': '#ead1dc'
};
var DEFAULT_PROJECT_COLOR = '#e8e8e8';
var CONFLICT_COLOR = '#ff8a80';

/**
 * 全体運送計画シートを生成・更新
 */
function createConsolidatedSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var existing = ss.getSheetByName(CONSOLIDATED_SHEET_NAME);
  if (existing) {
    ss.deleteSheet(existing);
  }

  var sheet = ss.insertSheet(CONSOLIDATED_SHEET_NAME);

  var dates = getUniqueDates();
  if (dates.length === 0) {
    sheet.getRange(1, 1).setValue('概要シートにデータがありません。\nシフト表_概要に日付・案件を入力してください。');
    sheet.getRange(1, 1).setFontSize(12).setWrap(true);
    SpreadsheetApp.getUi().alert('概要シートにデータがありません。');
    return;
  }

  var numCols = VEHICLE_TYPES.length + 1;

  // タイトル行
  sheet.getRange(1, 1, 1, numCols).merge();
  sheet.getRange(1, 1)
    .setValue('全体運送計画')
    .setFontSize(16)
    .setFontWeight('bold')
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(1, 40);

  // 更新日時
  sheet.getRange(2, 1, 1, numCols).merge();
  sheet.getRange(2, 1)
    .setValue('最終更新: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'))
    .setFontSize(9)
    .setFontColor('#666666')
    .setHorizontalAlignment('right');

  var currentRow = 4;

  // 各日付のセクションを生成
  for (var d = 0; d < dates.length; d++) {
    currentRow = generateDateSection_(sheet, dates[d], currentRow);
    currentRow += 1; // 日付間の空行
  }

  // 列幅設定
  sheet.setColumnWidth(1, 80);
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    sheet.setColumnWidth(v + 2, 220);
  }

  // 凡例
  addConsolidatedLegend_(sheet);

  // フリーズ（時間列を固定）
  sheet.setFrozenColumns(1);

  SpreadsheetApp.getUi().alert(
    dates.length + '日分の全体運送計画を生成しました。\n' +
    '案件ごとに色分けされています。\n' +
    '重複がある場合は赤色で表示されます。'
  );
}

/**
 * 1日分のセクションを生成
 * @param {Sheet} sheet 対象シート
 * @param {Date} date 日付
 * @param {number} startRow 開始行
 * @returns {number} 次のセクション開始行
 */
function generateDateSection_(sheet, date, startRow) {
  var dateStr = Utilities.formatDate(date, 'Asia/Tokyo', 'M月d日(E)');
  var dayData = getDataByDate(date);
  var numCols = VEHICLE_TYPES.length + 1;

  // === 日付ヘッダー ===
  sheet.getRange(startRow, 1, 1, numCols).merge();
  sheet.getRange(startRow, 1)
    .setValue('■ ' + dateStr)
    .setFontSize(12)
    .setFontWeight('bold')
    .setBackground('#073763')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('left');
  sheet.setRowHeight(startRow, 32);

  // === 車両ヘッダー ===
  var headerRow = startRow + 1;
  sheet.getRange(headerRow, 1)
    .setValue('時間')
    .setFontWeight('bold')
    .setBackground('#4a86c8')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    sheet.getRange(headerRow, v + 2)
      .setValue(VEHICLE_TYPES[v])
      .setFontWeight('bold')
      .setBackground('#4a86c8')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
  }

  // === ドライバー行 ===
  var driverRow = startRow + 2;
  sheet.getRange(driverRow, 1)
    .setValue('ドライバー')
    .setFontWeight('bold')
    .setBackground('#cfe2f3')
    .setHorizontalAlignment('center')
    .setFontSize(9);

  // === アサイン状況行 ===
  var assignRow = startRow + 3;
  sheet.getRange(assignRow, 1)
    .setValue('アサイン')
    .setFontWeight('bold')
    .setBackground('#cfe2f3')
    .setHorizontalAlignment('center')
    .setFontSize(9);

  // 車両ごとにドライバー・アサイン情報を反映
  var vehicleData = groupByVehicle_(dayData);
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    var col = v + 2;
    var entries = vehicleData[VEHICLE_TYPES[v]];

    sheet.getRange(driverRow, col).setBackground('#ffffff');
    sheet.getRange(assignRow, col).setBackground('#f8f9fa');

    if (!entries || entries.length === 0) continue;

    // ドライバー名を集約
    var drivers = [];
    var worstStatus = 'アサイン済み';
    for (var e = 0; e < entries.length; e++) {
      if (entries[e].driver && drivers.indexOf(entries[e].driver) === -1) {
        drivers.push(entries[e].driver);
      }
      var st = entries[e].assignStatus;
      if (st === '未手配') {
        worstStatus = '未手配';
      } else if (st === '手配中' && worstStatus !== '未手配') {
        worstStatus = '手配中';
      }
    }

    if (drivers.length > 0) {
      sheet.getRange(driverRow, col).setValue(drivers.join(', '));
    }

    sheet.getRange(assignRow, col).setValue(worstStatus);
    applyAssignColor_(sheet, assignRow, col, worstStatus);
  }

  // アサイン状況プルダウン
  var assignValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(ASSIGN_STATUS_OPTIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(assignRow, 2, 1, VEHICLE_TYPES.length).setDataValidation(assignValidation);

  // === 時間スロット ===
  var timeStartRow = startRow + 4;
  for (var h = 0; h < TIME_SLOTS; h++) {
    var hour = START_HOUR + h;
    var displayHour = hour < 24 ? hour : hour - 24;
    var timeLabel = ('0' + displayHour).slice(-2) + ':00';
    if (hour >= 24) timeLabel += '(翌)';

    var row = timeStartRow + h;
    sheet.getRange(row, 1)
      .setValue(timeLabel)
      .setFontWeight('bold')
      .setBackground('#e8f0fe')
      .setHorizontalAlignment('center')
      .setFontSize(9);
    sheet.setRowHeight(row, 32);

    // 交互の背景色
    for (var v = 0; v < VEHICLE_TYPES.length; v++) {
      var bgColor = (h % 2 === 0) ? '#ffffff' : '#f8f9fa';
      sheet.getRange(row, v + 2).setBackground(bgColor);
    }
  }

  // データを時間スロットに反映
  populateConsolidatedData_(sheet, vehicleData, timeStartRow);

  // 罫線
  var sectionRange = sheet.getRange(headerRow, 1, TIME_SLOTS + 3, numCols);
  sectionRange.setBorder(true, true, true, true, true, true,
    '#b7b7b7', SpreadsheetApp.BorderStyle.SOLID);

  // ヘッダー下の太線
  sheet.getRange(headerRow, 1, 1, numCols).setBorder(
    null, null, true, null, null, null,
    '#4a86c8', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  return timeStartRow + TIME_SLOTS;
}

/**
 * データを車両ごとにグループ化
 */
function groupByVehicle_(dayData) {
  var result = {};
  for (var i = 0; i < dayData.length; i++) {
    var vehicle = dayData[i].vehicle;
    if (!result[vehicle]) result[vehicle] = [];
    result[vehicle].push(dayData[i]);
  }
  return result;
}

/**
 * 時間スロットにデータを反映
 */
function populateConsolidatedData_(sheet, vehicleData, timeStartRow) {
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    var vehicleName = VEHICLE_TYPES[v];
    var col = v + 2;
    var entries = vehicleData[vehicleName];

    if (!entries || entries.length === 0) continue;

    for (var e = 0; e < entries.length; e++) {
      var entry = entries[e];
      var depHour = parseTimeValue_(entry.departureTime);
      var arrHour = parseTimeValue_(entry.arrivalTime);

      if (depHour === null || arrHour === null) continue;

      var startSlot = Math.max(Math.floor(depHour) - START_HOUR, 0);
      var endSlot = Math.min(Math.ceil(arrHour) - START_HOUR, TIME_SLOTS - 1);

      // 半端な到着時刻（例: 21:30 → 21時台まで表示）
      if (arrHour !== Math.floor(arrHour)) {
        endSlot = Math.min(Math.floor(arrHour) - START_HOUR, TIME_SLOTS - 1);
      }

      var color = getProjectColor_(entry.projectName);

      for (var slot = startSlot; slot <= endSlot; slot++) {
        var row = timeStartRow + slot;
        var existing = sheet.getRange(row, col).getValue();

        var cellText;
        if (slot === startSlot) {
          cellText = entry.projectName;
          if (entry.departure && entry.destination) {
            cellText += '\n' + entry.departure + '→' + entry.destination;
          }
        } else {
          cellText = '↓';
        }

        // 重複チェック
        if (existing && existing !== '' && existing !== '↓') {
          cellText = existing + '\n' + entry.projectName;
          color = CONFLICT_COLOR; // 重複は赤で警告
        } else if (existing === '↓') {
          // 前の案件の続きと新しい案件が重複
          cellText = '↓ / ' + entry.projectName;
          color = CONFLICT_COLOR;
        }

        sheet.getRange(row, col)
          .setValue(cellText)
          .setBackground(color)
          .setVerticalAlignment('middle')
          .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
          .setFontSize(9);
      }
    }
  }
}

/**
 * 時刻値を数値（時間）にパース
 * Date/文字列/数値に対応
 */
function parseTimeValue_(timeValue) {
  if (timeValue === null || timeValue === undefined || timeValue === '') return null;

  // Date オブジェクト
  if (timeValue instanceof Date) {
    var h = timeValue.getHours();
    var m = timeValue.getMinutes();
    return h + m / 60;
  }

  // 文字列 "06:00", "21:30" 等
  if (typeof timeValue === 'string') {
    var match = timeValue.match(/(\d{1,2}):(\d{2})/);
    if (match) {
      return parseInt(match[1], 10) + parseInt(match[2], 10) / 60;
    }
    // 時間のみ "6", "21" 等
    var hourOnly = timeValue.match(/^(\d{1,2})$/);
    if (hourOnly) {
      return parseInt(hourOnly[1], 10);
    }
  }

  // 数値（日付のシリアル値や時刻の小数）
  if (typeof timeValue === 'number') {
    if (timeValue >= 0 && timeValue < 1) {
      // 時刻のシリアル値（0.25 = 6:00, 0.5 = 12:00）
      return timeValue * 24;
    }
    if (timeValue >= 0 && timeValue <= 25) {
      return timeValue;
    }
  }

  return null;
}

/**
 * 案件名から色を取得（部分一致）
 */
function getProjectColor_(projectName) {
  if (!projectName) return DEFAULT_PROJECT_COLOR;

  var name = String(projectName);
  for (var key in PROJECT_COLORS) {
    if (name.indexOf(key) >= 0) {
      return PROJECT_COLORS[key];
    }
  }
  return DEFAULT_PROJECT_COLOR;
}

/**
 * アサイン状況に応じたセル色を適用
 */
function applyAssignColor_(sheet, row, col, status) {
  if (status === '未手配') {
    sheet.getRange(row, col)
      .setBackground('#f4cccc')
      .setFontColor('#cc0000')
      .setFontWeight('bold');
  } else if (status === '手配中') {
    sheet.getRange(row, col)
      .setBackground('#fff2cc')
      .setFontColor('#b45f06')
      .setFontWeight('bold');
  } else if (status === 'アサイン済み') {
    sheet.getRange(row, col)
      .setBackground('#d9ead3')
      .setFontColor('#38761d')
      .setFontWeight('bold');
  }
}

/**
 * 統合スケジュールの凡例を追加
 */
function addConsolidatedLegend_(sheet) {
  var legendCol = VEHICLE_TYPES.length + 3;
  var row = 4;

  sheet.getRange(row, legendCol).setValue('【凡例：案件カラー】');
  sheet.getRange(row, legendCol).setFontWeight('bold').setFontSize(10);
  sheet.setColumnWidth(legendCol, 160);
  row++;

  var displayNames = {
    'タイ人': 'タイ人様',
    'モノai': 'モノai様',
    'クラフト': 'クラフトフィックス',
    'PDR': 'PDR',
    'W2': 'W2様',
    'アトラス': 'アトラス（トラス）',
    '梱包': '梱包資材'
  };

  for (var key in PROJECT_COLORS) {
    // 同じ色のエイリアスはスキップ
    if (key === 'モノAI' || key === 'pdr' || key === 'w2') continue;

    var label = displayNames[key] || key;
    sheet.getRange(row, legendCol)
      .setValue(label)
      .setBackground(PROJECT_COLORS[key])
      .setFontSize(9);
    row++;
  }

  row++;
  sheet.getRange(row, legendCol)
    .setValue('重複（要確認）')
    .setBackground(CONFLICT_COLOR)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(9);
  row += 2;

  sheet.getRange(row, legendCol).setValue('【アサイン状況】');
  sheet.getRange(row, legendCol).setFontWeight('bold').setFontSize(10);
  row++;

  sheet.getRange(row, legendCol).setValue('未手配')
    .setBackground('#f4cccc').setFontColor('#cc0000').setFontSize(9);
  row++;
  sheet.getRange(row, legendCol).setValue('手配中')
    .setBackground('#fff2cc').setFontColor('#b45f06').setFontSize(9);
  row++;
  sheet.getRange(row, legendCol).setValue('アサイン済み')
    .setBackground('#d9ead3').setFontColor('#38761d').setFontSize(9);
}

/**
 * 全体運送計画を再生成（メニューやトリガーから呼び出し用）
 */
function refreshConsolidatedSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existing = ss.getSheetByName(CONSOLIDATED_SHEET_NAME);
  if (!existing) return; // シートが存在しない場合はスキップ

  // 既存データを確認
  var dates = getUniqueDates();
  if (dates.length === 0) return;

  // サイレント再生成（アラートなし）
  ss.deleteSheet(existing);
  var sheet = ss.insertSheet(CONSOLIDATED_SHEET_NAME);

  var numCols = VEHICLE_TYPES.length + 1;

  sheet.getRange(1, 1, 1, numCols).merge();
  sheet.getRange(1, 1)
    .setValue('全体運送計画')
    .setFontSize(16)
    .setFontWeight('bold')
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(1, 40);

  sheet.getRange(2, 1, 1, numCols).merge();
  sheet.getRange(2, 1)
    .setValue('最終更新: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'))
    .setFontSize(9)
    .setFontColor('#666666')
    .setHorizontalAlignment('right');

  var currentRow = 4;
  for (var d = 0; d < dates.length; d++) {
    currentRow = generateDateSection_(sheet, dates[d], currentRow);
    currentRow += 1;
  }

  sheet.setColumnWidth(1, 80);
  for (var v = 0; v < VEHICLE_TYPES.length; v++) {
    sheet.setColumnWidth(v + 2, 220);
  }

  addConsolidatedLegend_(sheet);
  sheet.setFrozenColumns(1);
}
