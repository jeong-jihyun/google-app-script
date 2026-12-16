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
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
