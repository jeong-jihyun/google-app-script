/** 146. 폴더 만들고 주소 기록 */
function createFolderAndLog() {
  const name = '새 프로젝트 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const folder = DriveApp.createFolder(name);
  getActiveSheetSafe_().appendRow([name, folder.getUrl()]);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
