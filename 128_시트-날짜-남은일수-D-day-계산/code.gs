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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
