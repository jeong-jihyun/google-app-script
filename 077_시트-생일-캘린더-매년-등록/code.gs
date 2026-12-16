/** 077. 시트의 생일을 캘린더에 매년 반복 종일 일정으로 등록 */
function addBirthdays() {
  const rows = getActiveSheetSafe_().getDataRange().getValues();
  const cal = CalendarApp.getDefaultCalendar();
  for (let i = 1; i < rows.length; i++) {
    const name = rows[i][0];
    const birthday = new Date(rows[i][1]);
    if (!name || isNaN(birthday)) continue;
    const recurrence = CalendarApp.newRecurrence().addYearlyRule();
    cal.createAllDayEventSeries(name + ' 생일', birthday, recurrence);
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
