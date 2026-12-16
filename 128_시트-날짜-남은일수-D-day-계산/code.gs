/** 128. D-day 계산 */
function fillDday() {
  const sheet = getActiveSheetSafe_();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const dates = sheet.getRange(2, 1, last - 1, 1).getValues();
  const out = dates.map(([d]) => {
    if (!(d instanceof Date)) return [''];
    const day = new Date(d); day.setHours(0, 0, 0, 0);
    const diff = Math.round((day - today) / 86400000);
    return [diff === 0 ? 'D-day' : diff > 0 ? 'D-' + diff : 'D+' + (-diff)];
  });
  sheet.getRange(2, 2, out.length, 1).setValues(out);
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
