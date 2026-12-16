/** 137. 폴더 파일 목록 */
function listFolderFiles() {
  const FOLDER_NAME = '내폴더'; // 바꾸세요: 폴더 이름
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  if (!folders.hasNext()) { alertSafe_('폴더를 못 찾았어요.'); return; }
  const files = folders.next().getFiles();
  const rows = [['이름', '수정일', '링크']];
  while (files.hasNext()) {
    const f = files.next();
    rows.push([f.getName(), f.getLastUpdated(), f.getUrl()]);
  }
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}

// [수정 2026-12-16] 화면이 없을 때(실행 URL·예약 실행)는 알림창 대신 실행 기록(로그)에 남깁니다.
function alertSafe_() {
  try {
    const ui = SpreadsheetApp.getUi();
    return ui.alert.apply(ui, arguments);
  } catch (e) {
    Logger.log(Array.prototype.slice.call(arguments).join(' '));
  }
}
