/** 104. 시트 목록을 캘린더 종일 일정으로 등록 (A=날짜, B=제목, C=상태) */
function addEventsToCalendar() {
  const sheet = getActiveSheetSafe_();
  const rows = sheet.getLastRow() - 1;
  if (rows < 1) return;
  const range = sheet.getRange(2, 1, rows, 3);
  const values = range.getValues();
  const cal = CalendarApp.getDefaultCalendar();
  values.forEach(row => {
    if (row[0] && row[1] && row[2] !== '등록완료') {
      cal.createAllDayEvent(String(row[1]), new Date(row[0]));
      row[2] = '등록완료';
    }
  });
  range.setValues(values);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
