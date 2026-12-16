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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
