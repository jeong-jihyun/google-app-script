/** 142. 맨 아래에 날짜+메모 추가 */
function addLogRow() {
  const sheet = getActiveSheetSafe_();
  const memo = '메모를 여기에 쓰세요'; // 원하는 문구로 바꾸세요
  sheet.appendRow([new Date(), memo]);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
