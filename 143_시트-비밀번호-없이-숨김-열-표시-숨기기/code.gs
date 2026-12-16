/** 143. 열 숨기기 / 보이기 */
const COLUMN = 2; // 숨길 열 번호 (A=1, B=2, C=3 ...)

function hideColumn() {
  getActiveSheetSafe_().hideColumns(COLUMN);
}
function showColumn() {
  getActiveSheetSafe_().showColumns(COLUMN);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
