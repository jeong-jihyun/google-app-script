/** 096. 시트 A열의 이름으로 폴더 만들기 */
function makeFolders() {
  const sheet = getActiveSheetSafe_();
  const names = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().flat();
  names.forEach(function (name) {
    if (!name) return;
    const exists = DriveApp.getFoldersByName(name).hasNext();
    if (!exists) DriveApp.createFolder(name);
  });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
