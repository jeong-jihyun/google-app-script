/** 120. 검색어로 찾은 메일을 시트에 적기 */
function mailsToSheet() {
  const keyword = '청구서'; // 찾고 싶은 단어로 바꾸세요
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['날짜', '보낸 사람', '제목']);
  const threads = GmailApp.search(keyword + ' newer_than:30d', 0, 50);
  threads.forEach(t => {
    const m = t.getMessages()[0];
    sheet.appendRow([m.getDate(), m.getFrom(), m.getSubject()]);
  });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
