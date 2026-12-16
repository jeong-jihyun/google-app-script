/** 134. 오늘 받은 메일 목록 */
function todayMailToSheet() {
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['받은 시간', '보낸 사람', '제목']);
  const threads = GmailApp.search('in:inbox newer_than:1d', 0, 100);
  const rows = [];
  threads.forEach(t => t.getMessages().forEach(m => {
    rows.push([m.getDate(), m.getFrom(), m.getSubject()]);
  }));
  if (rows.length) sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  SpreadsheetApp.getActive().toast(rows.length + '통을 적었어요.');
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
