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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
