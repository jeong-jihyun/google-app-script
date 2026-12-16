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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
