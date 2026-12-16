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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
