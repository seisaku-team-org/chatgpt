/**
 * サンプルデータ投入
 */
function insertSampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(OVERVIEW_SHEET_NAME);

  if (!sheet) {
    SpreadsheetApp.getUi().alert('先に概要シートを初期化してください。');
    return;
  }

  var sampleData = [
    [new Date(2026, 3, 13), 'タイ人様 搬入', 'デュトロ（自社トラック）',
     '倉庫', 'ビッグサイト', '06:00', '08:00', '', '未手配',
     'W2様の荷物も積載。搬入後コインパーキングへ移動'],
    [new Date(2026, 3, 13), 'W2様 搬入（コインパーキング）', 'デュトロ（自社トラック）',
     'ビッグサイト', 'コインパーキング', '10:00', '10:30', '', '未手配',
     'タイ人様搬入後にW2様の荷物をコインパーキングに駐車'],
    [new Date(2026, 3, 13), 'モノai 搬入', 'デュトロ（自社トラック）',
     '倉庫', 'ビッグサイト', '11:00', '13:00', '', '未手配',
     'タイ人様搬入後、倉庫に戻りモノai資材を積込み'],
    [new Date(2026, 3, 13), 'クラフトフィックス搬入', 'レンタルトラック1',
     '倉庫', '現場', '08:00', '10:00', '', '未手配',
     'レンタルトラック使用'],
    [new Date(2026, 3, 13), 'アトラス トラス引取り', 'キャラバン',
     'アトラス', '倉庫', '14:00', '16:00', '', '未手配',
     'ビッグサイトから近い。搬入後にトラス引取り'],
    [new Date(2026, 3, 14), 'タイ人様 設営2日目', 'デュトロ（自社トラック）',
     '倉庫', 'ビッグサイト', '06:00', '08:00', '', '未手配',
     '13時頃お客様確認予定。職人1人残す'],
    [new Date(2026, 3, 14), 'PDR搬入', 'デュトロ（自社トラック）',
     '倉庫', 'ビッグサイト', '09:00', '11:00', '', '未手配', ''],
    [new Date(2026, 3, 17), 'タイ人様 撤去', 'デュトロ（自社トラック）',
     'ビッグサイト', '倉庫', '17:00', '21:30', '', '未手配',
     '17時開始、21時半撤去完了予定'],
    [new Date(2026, 3, 17), '梱包資材回収・PDR脚立回収', 'デュトロ（自社トラック）',
     'ビッグサイト', '倉庫', '17:00', '19:00', '', '未手配',
     '3案件分の梱包資材とPDR脚立を回収'],
  ];

  var startRow = sheet.getLastRow() + 1;
  if (startRow < 2) startRow = 2;

  // 一括書き込み
  sheet.getRange(startRow, 1, sampleData.length, sampleData[0].length).setValues(sampleData);
  sheet.getRange(startRow, 1, sampleData.length, 1).setNumberFormat('yyyy/MM/dd');
  sheet.getRange(startRow, 6, sampleData.length, 2).setNumberFormat('HH:mm');

  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert(
    'サンプルデータを投入しました。\n' +
    '・4/13: 搬入日（タイ人様・モノai・クラフトフィックス・アトラス）\n' +
    '・4/14: 設営2日目（タイ人様・PDR）\n' +
    '・4/17: 撤去日（タイ人様・梱包資材回収）'
  );
}
