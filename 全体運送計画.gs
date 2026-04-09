/**
 * 全体運送計画シート
 *
 * 全日程・全車両のスケジュールを1枚のシートに統合表示する。
 * バッチ処理で高速化。
 */

var CONSOLIDATED_SHEET_NAME = '全体運送計画';
var USED_COLOR = '#d9e2f3';
var CONFLICT_COLOR = '#ff8a80';

/**
 * 全体運送計画シートを生成・更新
 */
function createConsolidatedSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var existing = ss.getSheetByName(CONSOLIDATED_SHEET_NAME);
  if (existing) ss.deleteSheet(existing);

  var sheet = ss.insertSheet(CONSOLIDATED_SHEET_NAME);

  var dates = getUniqueDates();
  if (dates.length === 0) {
    sheet.getRange(1, 1).setValue('概要シートにデータがありません。');
    SpreadsheetApp.getUi().alert('概要シートにデータがありません。');
    return;
  }

  var numVehicles = VEHICLE_TYPES.length;
  var numCols = numVehicles + 1;

  // ===== 全データを配列で一括構築 =====
  var allValues = [];
  var allBgs = [];

  // タイトル行
  var titleRow = ['全体運送計画'];
  var titleBg = ['#1c4587'];
  for (var i = 1; i < numCols; i++) { titleRow.push(''); titleBg.push('#1c4587'); }
  allValues.push(titleRow);
  allBgs.push(titleBg);

  // 更新日時行
  var updateRow = ['最終更新: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')];
  var updateBg = ['#ffffff'];
  for (var i = 1; i < numCols; i++) { updateRow.push(''); updateBg.push('#ffffff'); }
  allValues.push(updateRow);
  allBgs.push(updateBg);

  // 空行
  var emptyRow = new Array(numCols).fill('');
  var emptyBg = new Array(numCols).fill('#ffffff');
  allValues.push(emptyRow.slice());
  allBgs.push(emptyBg.slice());

  // 各日付のセクション
  for (var d = 0; d < dates.length; d++) {
    var date = dates[d];
    var dateStr = Utilities.formatDate(date, 'Asia/Tokyo', 'M月d日(E)');
    var dayData = getDataByDate(date);

    // 日付ヘッダー行
    var dateRow = ['■ ' + dateStr];
    var dateBg = ['#073763'];
    for (var i = 1; i < numCols; i++) { dateRow.push(''); dateBg.push('#073763'); }
    allValues.push(dateRow);
    allBgs.push(dateBg);

    // 車両ヘッダー行
    var vehRow = ['時間'];
    var vehBg = ['#4a86c8'];
    for (var v = 0; v < numVehicles; v++) {
      vehRow.push(VEHICLE_TYPES[v]);
      vehBg.push('#4a86c8');
    }
    allValues.push(vehRow);
    allBgs.push(vehBg);

    // ドライバー行
    var drvRow = ['ドライバー'];
    var drvBg = ['#cfe2f3'];
    for (var v = 0; v < numVehicles; v++) { drvRow.push(''); drvBg.push('#ffffff'); }
    allValues.push(drvRow);
    allBgs.push(drvBg);

    // アサイン行
    var asnRow = ['アサイン'];
    var asnBg = ['#cfe2f3'];
    for (var v = 0; v < numVehicles; v++) { asnRow.push(''); asnBg.push('#f8f9fa'); }
    allValues.push(asnRow);
    allBgs.push(asnBg);

    // 車両データをグループ化
    var vehicleData = {};
    for (var i = 0; i < dayData.length; i++) {
      var veh = dayData[i].vehicle;
      if (!vehicleData[veh]) vehicleData[veh] = [];
      vehicleData[veh].push(dayData[i]);
    }

    // ドライバー・アサイン情報を反映（配列の末尾4行前のdrvRow, asnRow）
    var drvRowIdx = allValues.length - 2;
    var asnRowIdx = allValues.length - 1;
    for (var v = 0; v < numVehicles; v++) {
      var entries = vehicleData[VEHICLE_TYPES[v]];
      if (!entries || entries.length === 0) continue;

      var drivers = [];
      var worstStatus = 'アサイン済み';
      for (var e = 0; e < entries.length; e++) {
        if (entries[e].driver && drivers.indexOf(entries[e].driver) === -1)
          drivers.push(entries[e].driver);
        var st = entries[e].assignStatus;
        if (st === '未手配') worstStatus = '未手配';
        else if (st === '手配中' && worstStatus !== '未手配') worstStatus = '手配中';
      }
      if (drivers.length > 0) allValues[drvRowIdx][v + 1] = drivers.join(', ');
      allValues[asnRowIdx][v + 1] = worstStatus;

      if (worstStatus === '未手配') allBgs[asnRowIdx][v + 1] = '#f4cccc';
      else if (worstStatus === '手配中') allBgs[asnRowIdx][v + 1] = '#fff2cc';
      else allBgs[asnRowIdx][v + 1] = '#d9ead3';
    }

    // 時間スロット行
    var timeStartIdx = allValues.length;
    for (var h = 0; h < TIME_SLOTS; h++) {
      var hour = START_HOUR + h;
      var displayHour = hour < 24 ? hour : hour - 24;
      var timeLabel = ('0' + displayHour).slice(-2) + ':00';
      if (hour >= 24) timeLabel += '(翌)';

      var tRow = [timeLabel];
      var tBg = ['#e8f0fe'];
      for (var v = 0; v < numVehicles; v++) {
        tRow.push('');
        tBg.push((h % 2 === 0) ? '#ffffff' : '#f8f9fa');
      }
      allValues.push(tRow);
      allBgs.push(tBg);
    }

    // 時間スロットにデータを反映
    for (var v = 0; v < numVehicles; v++) {
      var entries = vehicleData[VEHICLE_TYPES[v]];
      if (!entries || entries.length === 0) continue;

      for (var e = 0; e < entries.length; e++) {
        var entry = entries[e];
        var depHour = parseTimeValue_(entry.departureTime);
        var arrHour = parseTimeValue_(entry.arrivalTime);
        if (depHour === null || arrHour === null) continue;

        var startSlot = Math.max(Math.floor(depHour) - START_HOUR, 0);
        var endSlot = Math.min(Math.ceil(arrHour) - START_HOUR, TIME_SLOTS - 1);
        if (arrHour !== Math.floor(arrHour)) {
          endSlot = Math.min(Math.floor(arrHour) - START_HOUR, TIME_SLOTS - 1);
        }

        for (var slot = startSlot; slot <= endSlot; slot++) {
          var rowIdx = timeStartIdx + slot;
          var colIdx = v + 1;
          var existing = allValues[rowIdx][colIdx];
          var color = USED_COLOR;

          var cellText;
          if (slot === startSlot) {
            cellText = entry.projectName;
            if (entry.departure && entry.destination) {
              cellText += '\n' + entry.departure + '→' + entry.destination;
            }
          } else {
            cellText = '↓';
          }

          if (existing && existing !== '' && existing !== '↓') {
            cellText = existing + '\n' + entry.projectName;
            color = CONFLICT_COLOR;
          } else if (existing === '↓') {
            cellText = '↓ / ' + entry.projectName;
            color = CONFLICT_COLOR;
          }

          allValues[rowIdx][colIdx] = cellText;
          allBgs[rowIdx][colIdx] = color;
        }
      }
    }

    // 日付間の空行
    if (d < dates.length - 1) {
      allValues.push(emptyRow.slice());
      allBgs.push(emptyBg.slice());
    }
  }

  // ===== 一括書き込み =====
  var totalRows = allValues.length;
  var fullRange = sheet.getRange(1, 1, totalRows, numCols);
  fullRange.setValues(allValues);
  fullRange.setBackgrounds(allBgs);
  fullRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  fullRange.setVerticalAlignment('middle');
  fullRange.setFontSize(9);

  // タイトル行のマージとスタイル
  sheet.getRange(1, 1, 1, numCols).merge();
  sheet.getRange(1, 1).setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setHorizontalAlignment('center');

  // 更新日時行のマージ
  sheet.getRange(2, 1, 1, numCols).merge();
  sheet.getRange(2, 1).setFontColor('#666666').setHorizontalAlignment('right');

  // 列幅
  sheet.setColumnWidth(1, 80);
  for (var v = 0; v < numVehicles; v++) {
    sheet.setColumnWidth(v + 2, 220);
  }

  sheet.setFrozenColumns(1);
  SpreadsheetApp.flush();

  SpreadsheetApp.getUi().alert(
    dates.length + '日分の全体運送計画を生成しました。\n' +
    '重複がある場合は赤色で表示されます。'
  );
}

/**
 * 時刻値を数値にパース（分単位の精度）
 */
function parseTimeValue_(timeValue) {
  if (timeValue === null || timeValue === undefined || timeValue === '') return null;
  if (timeValue instanceof Date) return timeValue.getHours() + timeValue.getMinutes() / 60;
  if (typeof timeValue === 'string') {
    var match = timeValue.match(/(\d{1,2}):(\d{2})/);
    if (match) return parseInt(match[1], 10) + parseInt(match[2], 10) / 60;
    var hourOnly = timeValue.match(/^(\d{1,2})$/);
    if (hourOnly) return parseInt(hourOnly[1], 10);
  }
  if (typeof timeValue === 'number') {
    if (timeValue >= 0 && timeValue < 1) return timeValue * 24;
    if (timeValue >= 0 && timeValue <= 25) return timeValue;
  }
  return null;
}

/**
 * 全体運送計画を再生成（トリガーから呼び出し用・アラートなし）
 */
function refreshConsolidatedSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existing = ss.getSheetByName(CONSOLIDATED_SHEET_NAME);
  if (!existing) return;

  var dates = getUniqueDates();
  if (dates.length === 0) return;

  // deleteして再作成するとトリガーからは重いので、
  // メニューからの手動更新を推奨
  ss.deleteSheet(existing);

  var sheet = ss.insertSheet(CONSOLIDATED_SHEET_NAME);
  var numVehicles = VEHICLE_TYPES.length;
  var numCols = numVehicles + 1;

  // createConsolidatedScheduleと同じロジックだがアラートなし
  var allValues = [];
  var allBgs = [];

  var titleRow = ['全体運送計画'];
  var titleBg = ['#1c4587'];
  for (var i = 1; i < numCols; i++) { titleRow.push(''); titleBg.push('#1c4587'); }
  allValues.push(titleRow);
  allBgs.push(titleBg);

  var updateRow = ['最終更新: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')];
  var updateBg = ['#ffffff'];
  for (var i = 1; i < numCols; i++) { updateRow.push(''); updateBg.push('#ffffff'); }
  allValues.push(updateRow);
  allBgs.push(updateBg);

  var emptyRow = new Array(numCols).fill('');
  var emptyBg = new Array(numCols).fill('#ffffff');
  allValues.push(emptyRow.slice());
  allBgs.push(emptyBg.slice());

  for (var d = 0; d < dates.length; d++) {
    buildDateSection_(dates[d], allValues, allBgs, numCols, numVehicles, emptyRow, emptyBg, d < dates.length - 1);
  }

  var totalRows = allValues.length;
  var fullRange = sheet.getRange(1, 1, totalRows, numCols);
  fullRange.setValues(allValues);
  fullRange.setBackgrounds(allBgs);
  fullRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  fullRange.setVerticalAlignment('middle');
  fullRange.setFontSize(9);

  sheet.getRange(1, 1, 1, numCols).merge();
  sheet.getRange(1, 1).setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setHorizontalAlignment('center');
  sheet.getRange(2, 1, 1, numCols).merge();
  sheet.getRange(2, 1).setFontColor('#666666').setHorizontalAlignment('right');

  sheet.setColumnWidth(1, 80);
  for (var v = 0; v < numVehicles; v++) {
    sheet.setColumnWidth(v + 2, 220);
  }
  sheet.setFrozenColumns(1);
  SpreadsheetApp.flush();
}

/**
 * 1日分のセクションを配列に追加（内部用）
 */
function buildDateSection_(date, allValues, allBgs, numCols, numVehicles, emptyRow, emptyBg, addSeparator) {
  var dateStr = Utilities.formatDate(date, 'Asia/Tokyo', 'M月d日(E)');
  var dayData = getDataByDate(date);

  // 日付ヘッダー
  var dateRow = ['■ ' + dateStr];
  var dateBg = ['#073763'];
  for (var i = 1; i < numCols; i++) { dateRow.push(''); dateBg.push('#073763'); }
  allValues.push(dateRow);
  allBgs.push(dateBg);

  // 車両ヘッダー
  var vehRow = ['時間'];
  var vehBg = ['#4a86c8'];
  for (var v = 0; v < numVehicles; v++) { vehRow.push(VEHICLE_TYPES[v]); vehBg.push('#4a86c8'); }
  allValues.push(vehRow);
  allBgs.push(vehBg);

  // ドライバー行
  var drvRow = ['ドライバー'];
  var drvBg = ['#cfe2f3'];
  for (var v = 0; v < numVehicles; v++) { drvRow.push(''); drvBg.push('#ffffff'); }
  allValues.push(drvRow);
  allBgs.push(drvBg);

  // アサイン行
  var asnRow = ['アサイン'];
  var asnBg = ['#cfe2f3'];
  for (var v = 0; v < numVehicles; v++) { asnRow.push(''); asnBg.push('#f8f9fa'); }
  allValues.push(asnRow);
  allBgs.push(asnBg);

  // 車両データグループ化
  var vehicleData = {};
  for (var i = 0; i < dayData.length; i++) {
    var veh = dayData[i].vehicle;
    if (!vehicleData[veh]) vehicleData[veh] = [];
    vehicleData[veh].push(dayData[i]);
  }

  var drvIdx = allValues.length - 2;
  var asnIdx = allValues.length - 1;
  for (var v = 0; v < numVehicles; v++) {
    var entries = vehicleData[VEHICLE_TYPES[v]];
    if (!entries || entries.length === 0) continue;
    var drivers = [];
    var worstStatus = 'アサイン済み';
    for (var e = 0; e < entries.length; e++) {
      if (entries[e].driver && drivers.indexOf(entries[e].driver) === -1) drivers.push(entries[e].driver);
      var st = entries[e].assignStatus;
      if (st === '未手配') worstStatus = '未手配';
      else if (st === '手配中' && worstStatus !== '未手配') worstStatus = '手配中';
    }
    if (drivers.length > 0) allValues[drvIdx][v + 1] = drivers.join(', ');
    allValues[asnIdx][v + 1] = worstStatus;
    if (worstStatus === '未手配') allBgs[asnIdx][v + 1] = '#f4cccc';
    else if (worstStatus === '手配中') allBgs[asnIdx][v + 1] = '#fff2cc';
    else allBgs[asnIdx][v + 1] = '#d9ead3';
  }

  // 時間スロット
  var timeStartIdx = allValues.length;
  for (var h = 0; h < TIME_SLOTS; h++) {
    var hour = START_HOUR + h;
    var displayHour = hour < 24 ? hour : hour - 24;
    var timeLabel = ('0' + displayHour).slice(-2) + ':00';
    if (hour >= 24) timeLabel += '(翌)';
    var tRow = [timeLabel];
    var tBg = ['#e8f0fe'];
    for (var v = 0; v < numVehicles; v++) { tRow.push(''); tBg.push((h % 2 === 0) ? '#ffffff' : '#f8f9fa'); }
    allValues.push(tRow);
    allBgs.push(tBg);
  }

  // データ反映
  for (var v = 0; v < numVehicles; v++) {
    var entries = vehicleData[VEHICLE_TYPES[v]];
    if (!entries || entries.length === 0) continue;
    for (var e = 0; e < entries.length; e++) {
      var entry = entries[e];
      var depHour = parseTimeValue_(entry.departureTime);
      var arrHour = parseTimeValue_(entry.arrivalTime);
      if (depHour === null || arrHour === null) continue;
      var startSlot = Math.max(Math.floor(depHour) - START_HOUR, 0);
      var endSlot = Math.min(Math.ceil(arrHour) - START_HOUR, TIME_SLOTS - 1);
      if (arrHour !== Math.floor(arrHour)) endSlot = Math.min(Math.floor(arrHour) - START_HOUR, TIME_SLOTS - 1);

      for (var slot = startSlot; slot <= endSlot; slot++) {
        var rowIdx = timeStartIdx + slot;
        var colIdx = v + 1;
        var existing = allValues[rowIdx][colIdx];
        var color = USED_COLOR;
        var cellText;
        if (slot === startSlot) {
          cellText = entry.projectName;
          if (entry.departure && entry.destination) cellText += '\n' + entry.departure + '→' + entry.destination;
        } else {
          cellText = '↓';
        }
        if (existing && existing !== '' && existing !== '↓') { cellText = existing + '\n' + entry.projectName; color = CONFLICT_COLOR; }
        else if (existing === '↓') { cellText = '↓ / ' + entry.projectName; color = CONFLICT_COLOR; }
        allValues[rowIdx][colIdx] = cellText;
        allBgs[rowIdx][colIdx] = color;
      }
    }
  }

  if (addSeparator) {
    allValues.push(emptyRow.slice());
    allBgs.push(emptyBg.slice());
  }
}
