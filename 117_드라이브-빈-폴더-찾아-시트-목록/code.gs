/** 117. 빈 폴더 찾아 시트에 적기 */
function listEmptyFolders() {
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['폴더 이름', '주소']);
  const folders = DriveApp.getFolders();
  let n = 0;
  while (folders.hasNext() && n < 200) {
    const f = folders.next();
    n++;
    if (!f.getFiles().hasNext() && !f.getFolders().hasNext()) {
      sheet.appendRow([f.getName(), f.getUrl()]);
    }
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
