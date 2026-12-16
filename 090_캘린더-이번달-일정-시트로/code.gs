/** 090. 이번 달 일정 목록을 시트에 쓰기 */
function monthEventsToSheet() {
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth(), 1);
  const end = new Date(now.getFullYear(), now.getMonth() + 1, 1);
  const events = CalendarApp.getDefaultCalendar().getEvents(start, end);
  const sheet = getActiveSheetSafe_();
  sheet.clear();
  sheet.appendRow(['날짜', '시작 시간', '제목', '장소']);
  events.forEach(function (e) {
    sheet.appendRow([
      Utilities.formatDate(e.getStartTime(), 'Asia/Seoul', 'yyyy-MM-dd'),
      e.isAllDayEvent() ? '종일' : Utilities.formatDate(e.getStartTime(), 'Asia/Seoul', 'HH:mm'),
      e.getTitle(), e.getLocation()]);
  });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
