/** 139. 점수 순위 매기기 */
function rankScores() {
  const sheet = getActiveSheetSafe_();
  const last = sheet.getLastRow();
  if (last < 1) return;
  const scores = sheet.getRange(1, 1, last, 1).getValues().map(r => r[0]);
  const ranks = scores.map(s => [typeof s === 'number' ? scores.filter(x => typeof x === 'number' && x > s).length + 1 : '']);
  sheet.getRange(1, 2, last, 1).setValues(ranks);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
