/** 085. 오래된 파일 목록 만들기 (지우지 않아요) */
const FOLDER_ID = '여기에_폴더_ID';   // 폴더 주소의 folders/ 뒤쪽 글자
const DAYS = 90;

function listOldFiles() {
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['파일 이름', '마지막 수정일', '주소']);
  const limit = new Date(Date.now() - DAYS * 86400000);
  const files = DriveApp.getFolderById(FOLDER_ID).getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getLastUpdated() < limit) {
      sheet.appendRow([f.getName(), f.getLastUpdated(), f.getUrl()]);
    }
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
