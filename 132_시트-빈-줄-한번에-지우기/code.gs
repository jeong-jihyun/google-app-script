/** 132. 빈 줄 모두 지우기 */
function deleteEmptyRows() {
  const sheet = getActiveSheetSafe_();
  const values = sheet.getDataRange().getValues();
  let deleted = 0;
  for (let i = values.length - 1; i >= 0; i--) {
    const empty = values[i].every(v => v === '');
    if (empty) { sheet.deleteRow(i + 1); deleted++; }
  }
  SpreadsheetApp.getActive().toast(deleted + '개의 빈 줄을 지웠어요.');
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
