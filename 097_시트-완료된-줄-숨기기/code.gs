/** 097. 완료 줄 숨기기 (C열이 '완료') */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('내 도구')
    .addItem('완료 줄 숨기기', 'hideDone')
    .addItem('모두 보이기', 'showAll')
    .addToUi();
}

function hideDone() {
  const sheet = getActiveSheetSafe_();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][2] === '완료') sheet.hideRows(i + 1);
  }
}

function showAll() {
  const sheet = getActiveSheetSafe_();
  sheet.showRows(1, sheet.getMaxRows());
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
