/** 101. 표를 가나다순으로 정렬 */
const COLUMN = 1; // 기준 열 번호 (1 = A열)

function sortByName() {
  const sheet = getActiveSheetSafe_();
  const rows = sheet.getLastRow() - 1; // 제목줄 제외
  if (rows < 1) return;
  const range = sheet.getRange(2, 1, rows, sheet.getLastColumn());
  range.sort({ column: COLUMN, ascending: true });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
