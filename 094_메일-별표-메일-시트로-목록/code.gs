/** 094. 별표 메일 목록 */
function starredToSheet() {
  const threads = GmailApp.search('is:starred', 0, 50);
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['날짜', '보낸 사람', '제목']);
  threads.forEach(function (t) {
    const m = t.getMessages()[0];
    sheet.appendRow([
      Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'yyyy-MM-dd'),
      m.getFrom(), m.getSubject()]);
  });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
