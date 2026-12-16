/** 074. 오늘 날짜의 할 일을 모아 내 메일로 보내기 */
function sendTodayTasks() {
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const rows = getActiveSheetSafe_().getDataRange().getValues();
  const tasks = [];
  for (let i = 1; i < rows.length; i++) {
    const d = rows[i][0] instanceof Date ? Utilities.formatDate(rows[i][0], tz, 'yyyy-MM-dd') : String(rows[i][0]);
    if (d === today && rows[i][1]) tasks.push('- ' + rows[i][1]);
  }
  if (tasks.length === 0) return; // 할 일이 없으면 메일을 보내지 않음
  const me = Session.getActiveUser().getEmail();
  MailApp.sendEmail(me, '[오늘 할 일] ' + today, tasks.join('\n'));
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
