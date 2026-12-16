/** 098. 항목별 개수 세기 */
function countByItem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getActiveSheetSafe_().getRange('A2:A').getValues().flat();
  const counts = {};
  data.forEach(function (v) {
    if (v === '') return;
    counts[v] = (counts[v] || 0) + 1;
  });
  const summary = ss.getSheetByName('요약') || ss.insertSheet('요약');
  summary.clear();
  summary.appendRow(['항목', '개수']);
  Object.keys(counts).forEach(function (k) {
    summary.appendRow([k, counts[k]]);
  });
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
