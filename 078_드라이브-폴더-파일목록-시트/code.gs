/** 078. 드라이브 폴더의 파일 목록을 시트에 쓰기 */
const FOLDER_ID = '여기에_폴더_ID'; // 폴더 주소의 folders/ 뒤 글자

function listFiles() {
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['이름', '종류', '수정일', '주소']);
  const files = DriveApp.getFolderById(FOLDER_ID).getFiles();
  const out = [];
  while (files.hasNext()) {
    const f = files.next();
    out.push([f.getName(), f.getMimeType(), f.getLastUpdated(), f.getUrl()]);
  }
  if (out.length) sheet.getRange(2, 1, out.length, 4).setValues(out);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
