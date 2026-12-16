/** 092. 빈 줄 지우기 */
function deleteBlankRows() {
  const sheet = getActiveSheetSafe_();
  const values = sheet.getDataRange().getValues();
  // 아래에서 위로 지워야 줄 번호가 밀리지 않습니다.
  for (let i = values.length - 1; i >= 0; i--) {
    const isBlank = values[i].every(function (cell) { return cell === ''; });
    if (isBlank) sheet.deleteRow(i + 1);
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
