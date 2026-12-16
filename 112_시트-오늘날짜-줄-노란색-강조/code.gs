/** 112. 오늘 날짜 줄 노란색으로 칠하기 (A열이 날짜인 표) */
function highlightToday() {
  const sheet = getActiveSheetSafe_();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const lastCol = sheet.getLastColumn();
  sheet.getRange(2, 1, last - 1, lastCol).setBackground(null);
  const dates = sheet.getRange(2, 1, last - 1, 1).getValues();
  dates.forEach((row, i) => {
    const d = row[0];
    if (d instanceof Date && Utilities.formatDate(d, tz, 'yyyy-MM-dd') === today) {
      sheet.getRange(i + 2, 1, 1, lastCol).setBackground('#fff2a8');
    }
  });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
