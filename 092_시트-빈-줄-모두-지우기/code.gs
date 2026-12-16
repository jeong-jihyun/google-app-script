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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
