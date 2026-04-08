/**
 * onEdit トリガー
 *
 * 概要シートの日付列に値が入力された際、
 * 該当日付の詳細スケジュールシートを自動生成する。
 */

/**
 * シンプルトリガー: セル編集時に発火
 */
function onEdit(e) {
  if (!e) return;

  var sheet = e.source.getActiveSheet();
  var range = e.range;

  // 概要シートへの編集のみ処理
  if (sheet.getName() !== OVERVIEW_SHEET_NAME) return;
  if (range.getRow() < 2) return;

  // A列（日付列）への編集：個別スケジュールシート自動生成
  if (range.getColumn() === 1) {
    var value = range.getValue();
    if (!(value instanceof Date)) return;

    var dateStr = Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd');
    var sheetName = SCHEDULE_PREFIX + dateStr;
    var ss = e.source;

    if (!ss.getSheetByName(sheetName)) {
      createDailyScheduleSheet(value);
    }
  }
}

/**
 * インストーラブルトリガー用の onChange ハンドラ
 * （シンプルトリガーで権限が足りない場合に使用）
 */
function onChangeHandler(e) {
  if (!e || e.changeType !== 'EDIT') return;
  // onEdit と同じ処理を実行
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();

  if (sheet.getName() !== OVERVIEW_SHEET_NAME) return;

  var cell = ss.getActiveCell();
  if (cell.getColumn() !== 1 || cell.getRow() < 2) return;

  var value = cell.getValue();
  if (!(value instanceof Date)) return;

  var dateStr = Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd');
  var sheetName = SCHEDULE_PREFIX + dateStr;

  if (!ss.getSheetByName(sheetName)) {
    createDailyScheduleSheet(value);
  }
}

/**
 * インストーラブルトリガーを設定する
 * （初回のみ手動で実行する）
 */
function setupTriggers() {
  // 既存トリガーを削除
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    var handler = triggers[i].getHandlerFunction();
    if (handler === 'onChangeHandler' ||
        handler === 'syncScheduleOnEdit' ||
        handler === 'syncConsolidatedOnEdit') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // onChange トリガーを設定
  ScriptApp.newTrigger('onChangeHandler')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onChange()
    .create();

  // onEdit トリガーを設定（インストーラブル版）
  // 個別スケジュールシートの同期
  ScriptApp.newTrigger('syncScheduleOnEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  // onEdit トリガー（全体運送計画の同期）
  ScriptApp.newTrigger('syncConsolidatedOnEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  SpreadsheetApp.getUi().alert(
    'トリガーを設定しました。\n\n' +
    '概要シートを編集すると以下が自動更新されます:\n' +
    '・個別スケジュールシート（運送計画_日付）\n' +
    '・全体運送計画シート'
  );
}

/**
 * インストーラブル onEdit トリガー
 * 概要シートの内容変更時にスケジュールシートを更新
 */
function syncScheduleOnEdit(e) {
  if (!e) return;

  var sheet = e.source.getActiveSheet();
  if (sheet.getName() !== OVERVIEW_SHEET_NAME) return;
  if (e.range.getRow() < 2) return;

  // 日付列を取得して該当日のスケジュールを再生成
  var row = e.range.getRow();
  var dateValue = sheet.getRange(row, 1).getValue();

  if (!(dateValue instanceof Date)) return;

  var dateStr = Utilities.formatDate(dateValue, 'Asia/Tokyo', 'yyyy-MM-dd');
  var sheetName = SCHEDULE_PREFIX + dateStr;

  // スケジュールシートが存在する場合のみ更新
  if (e.source.getSheetByName(sheetName)) {
    createDailyScheduleSheet(dateValue);
  }
}

/**
 * インストーラブル onEdit トリガー
 * 概要シートの変更時に全体運送計画シートを自動更新
 */
function syncConsolidatedOnEdit(e) {
  if (!e) return;

  var sheet = e.source.getActiveSheet();
  if (sheet.getName() !== OVERVIEW_SHEET_NAME) return;
  if (e.range.getRow() < 2) return;

  // 全体運送計画シートが存在する場合のみ更新
  if (e.source.getSheetByName(CONSOLIDATED_SHEET_NAME)) {
    refreshConsolidatedSchedule();
  }
}
